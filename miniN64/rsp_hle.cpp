#include "n64.h"
#include <math.h>

static uint32_t s_last_gfx_ucode_data = 0xFFFFFFFFu;
static uint32_t s_last_aud_ucode_data = 0xFFFFFFFFu;

static bool  s_jpeg_ready = false;
static float s_idct[8][8];

static const uint8_t s_zz_to_nat[64] = {
     0,  1,  8, 16,  9,  2,  3, 10,
    17, 24, 32, 25, 18, 11,  4,  5,
    12, 19, 26, 33, 40, 48, 41, 34,
    27, 20, 13,  6,  7, 14, 21, 28,
    35, 42, 49, 56, 57, 50, 43, 36,
    29, 22, 15, 23, 30, 37, 44, 51,
    58, 59, 52, 45, 38, 31, 39, 46,
    53, 60, 61, 54, 47, 55, 62, 63
};

static void init_jpeg_tables(void) {
    if (s_jpeg_ready) return;
    const double pi = 3.14159265358979323846;
    for (int x = 0; x < 8; x++) {
        for (int u = 0; u < 8; u++) {
            double cu = (u == 0) ? 0.70710678118654752440 : 1.0;
            s_idct[x][u] = (float)(0.5 * cu * cos(((2 * x + 1) * u * pi) / 16.0));
        }
    }
    s_jpeg_ready = true;
}

void rsp_reset(void) {
    init_jpeg_tables();
    g_n64.rsp_gfx_count   = 0;
    g_n64.rsp_aud_count   = 0;
    g_n64.rsp_other_count = 0;
    s_last_gfx_ucode_data = 0xFFFFFFFFu;
    s_last_aud_ucode_data = 0xFFFFFFFFu;

    const char *id = g_n64.rom_info.game_id;
    if (strncmp(id, "CZL", 3) == 0 || strncmp(id, "NZL", 3) == 0 || strncmp(id, "NZS", 3) == 0) {
        g_n64.gfx_ucode = UCODE_F3DEX2;
        g_n64.aud_abi   = AUD_ABI_2;
    } else {
        g_n64.gfx_ucode = UCODE_F3D;
        g_n64.aud_abi   = AUD_ABI_1;
    }
}

static void detect_gfx_ucode(uint32_t ucode_data_addr, uint32_t ucode_data_size) {
    if (ucode_data_addr == s_last_gfx_ucode_data) return;
    s_last_gfx_ucode_data = ucode_data_addr;

    uint32_t phys = virt_to_phys(ucode_data_addr);
    uint32_t scan = (ucode_data_size == 0 || ucode_data_size > 2048u) ? 2048u : ucode_data_size;
    if (phys + scan > RDRAM_ALLOC_SIZE) return;

    char s[2049];
    for (uint32_t i = 0; i < scan; i++) {
        uint8_t b = g_n64.rdram[phys + i];
        s[i] = (b >= 32 && b <= 126) ? (char)b : ' ';
    }
    s[scan] = '\0';

    const char *id = g_n64.rom_info.game_id;
    if (strstr(s, "F3DZEX") || strstr(s, "F3DEX2") || strstr(s, "F3DLX2") ||
        strstr(s, "L3DEX2") || strstr(s, "S2DEX2") ||
        strstr(s, "fifo 2.") || strstr(s, "xbus 2.")) {
        g_n64.gfx_ucode = UCODE_F3DEX2;
    } else if (strstr(s, "F3DEX") || strstr(s, "F3DLX") || strstr(s, "L3DEX")) {
        g_n64.gfx_ucode = UCODE_F3DEX;
    } else if (strstr(s, "RSP SW Version")) {
        if (strncmp(id, "NWR", 3) == 0 || strncmp(id, "NSW", 3) == 0) {
            g_n64.gfx_ucode = UCODE_F3DWRUS;
        } else {
            g_n64.gfx_ucode = UCODE_F3D;
        }
    } else {
        if (strncmp(id, "CZL", 3) == 0 || strncmp(id, "NZL", 3) == 0 ||
            strncmp(id, "NZS", 3) == 0 || strncmp(id, "NRZ", 3) == 0) {
            g_n64.gfx_ucode = UCODE_F3DEX2;
        } else {
            g_n64.gfx_ucode = UCODE_F3D;
        }
    }
}

static void detect_aud_abi(uint32_t ucode_data_addr, uint32_t data_ptr, uint32_t data_size) {
    if (ucode_data_addr == s_last_aud_ucode_data) return;
    s_last_aud_ucode_data = ucode_data_addr;

    const char* id = g_n64.rom_info.game_id;
    if (strncmp(id, "CZL", 3) == 0 || strncmp(id, "NZL", 3) == 0 ||
        strncmp(id, "NZS", 3) == 0 || strncmp(id, "NKT", 3) == 0 ||
        strncmp(id, "NFX", 3) == 0 || strncmp(id, "NYS", 3) == 0 ||
        strncmp(id, "CFZ", 3) == 0 || strncmp(id, "N10", 3) == 0) {
        g_n64.aud_abi = AUD_ABI_2;
        return;
    }

    /* 범용 자동 스캔: 오디오 리스트에 Nead 명령(0x11~0x17)이 있으면 ABI2 */
    uint32_t pc = virt_to_phys(data_ptr);
    uint32_t n = data_size >> 3;
    if (n > 256u) n = 256u;
    bool has_nead = false;
    for (uint32_t i = 0; i < n; i++) {
        if (pc + 7u >= RDRAM_ALLOC_SIZE) break;
        uint32_t cmd = read_be32(g_n64.rdram, pc) >> 24;
        pc += 8u;
        if (cmd >= 0x11u && cmd <= 0x17u) {
            has_nead = true;
            break;
        }
    }
    g_n64.aud_abi = has_nead ? AUD_ABI_2 : AUD_ABI_1;
}

/* --- M_JPGTASK HLE 디코더 (젤다 OoT njpgdsp / Mode 0=4:2:2, Mode 2=4:2:0) --- */
static void decode_jpeg_subblock(uint32_t dram_off, const uint16_t qtbl[64], float out_pix[64]) {
    float nat[64], tmp[64];

    for (int i = 0; i < 64; i++) {
        int16_t s16 = (int16_t)read_be16(g_n64.rdram, dram_off + (uint32_t)(i * 2));
        nat[s_zz_to_nat[i]] = (float)s16 * (float)qtbl[i];
    }

    /* 1D IDCT (행) */
    for (int y = 0; y < 8; y++) {
        int row = y * 8;
        for (int x = 0; x < 8; x++) {
            float acc = 0.0f;
            for (int u = 0; u < 8; u++) acc += nat[row + u] * s_idct[x][u];
            tmp[row + x] = acc;
        }
    }

    /* 1D IDCT (열) */
    for (int x = 0; x < 8; x++) {
        for (int y = 0; y < 8; y++) {
            float acc = 0.0f;
            for (int v = 0; v < 8; v++) acc += tmp[v * 8 + x] * s_idct[y][v];
            out_pix[y * 8 + x] = acc;
        }
    }
}

static void write_rgba5551_pixel(uint32_t dst_off, float yv, float cbv, float crv) {
    yv += 128.0f;
    float r = yv + 1.402f * crv;
    float g = yv - 0.344136f * cbv - 0.714136f * crv;
    float b = yv + 1.772f * cbv;

    if (r < 0.0f) r = 0.0f; else if (r > 255.0f) r = 255.0f;
    if (g < 0.0f) g = 0.0f; else if (g > 255.0f) g = 255.0f;
    if (b < 0.0f) b = 0.0f; else if (b > 255.0f) b = 255.0f;

    uint16_t p16 = (uint16_t)((((uint32_t)r >> 3) << 11) |
                              (((uint32_t)g >> 3) <<  6) |
                              (((uint32_t)b >> 3) <<  1) | 1u);
    write_be16(g_n64.rdram, dst_off, p16);
}

static void execute_jpeg_task(uint32_t task_data_ptr) {
    init_jpeg_tables();
    uint32_t td_phys = virt_to_phys(task_data_ptr);
    if (td_phys + 23u >= RDRAM_ALLOC_SIZE) return;

    uint32_t buf_phys = virt_to_phys(read_be32(g_n64.rdram, td_phys));
    uint32_t mb_count = read_be32(g_n64.rdram, td_phys + 4u);
    uint32_t mode     = read_be32(g_n64.rdram, td_phys + 8u);
    uint32_t qty_phys = virt_to_phys(read_be32(g_n64.rdram, td_phys + 12u));
    uint32_t qtu_phys = virt_to_phys(read_be32(g_n64.rdram, td_phys + 16u));
    uint32_t qtv_phys = virt_to_phys(read_be32(g_n64.rdram, td_phys + 20u));

    if (mb_count == 0 || mb_count > 1024u) return;
    if (qty_phys + 127u >= RDRAM_ALLOC_SIZE ||
        qtu_phys + 127u >= RDRAM_ALLOC_SIZE ||
        qtv_phys + 127u >= RDRAM_ALLOC_SIZE) return;

    uint16_t qty[64], qtu[64], qtv[64];
    for (int i = 0; i < 64; i++) {
        qty[i] = read_be16(g_n64.rdram, qty_phys + (uint32_t)(i * 2));
        qtu[i] = read_be16(g_n64.rdram, qtu_phys + (uint32_t)(i * 2));
        qtv[i] = read_be16(g_n64.rdram, qtv_phys + (uint32_t)(i * 2));
    }

    float y0[64], y1[64], y2[64], y3[64], cb[64], cr[64];

    if (mode == 0u) {
        /* Mode 0: 4:2:2 (16x8, 512바이트 간격) */
        if (buf_phys + mb_count * 512u > RDRAM_ALLOC_SIZE) return;
        for (uint32_t mb = 0; mb < mb_count; mb++) {
            uint32_t off = buf_phys + mb * 512u;
            decode_jpeg_subblock(off,        qty, y0);
            decode_jpeg_subblock(off + 128u, qty, y1);
            decode_jpeg_subblock(off + 256u, qtu, cb);
            decode_jpeg_subblock(off + 384u, qtv, cr);

            for (int py = 0; py < 8; py++) {
                for (int px = 0; px < 16; px++) {
                    int uv = py * 8 + (px >> 1);
                    float ypix = (px < 8) ? y0[py * 8 + px] : y1[py * 8 + (px - 8)];
                    write_rgba5551_pixel(off + (uint32_t)((py * 16 + px) * 2), ypix, cb[uv], cr[uv]);
                }
            }
        }
    } else {
        /* Mode 2: 4:2:0 (16x16, 768바이트 간격) */
        if (buf_phys + mb_count * 768u > RDRAM_ALLOC_SIZE) return;
        for (uint32_t mb = 0; mb < mb_count; mb++) {
            uint32_t off = buf_phys + mb * 768u;
            decode_jpeg_subblock(off,        qty, y0);
            decode_jpeg_subblock(off + 128u, qty, y1);
            decode_jpeg_subblock(off + 256u, qty, y2);
            decode_jpeg_subblock(off + 384u, qty, y3);
            decode_jpeg_subblock(off + 512u, qtu, cb);
            decode_jpeg_subblock(off + 640u, qtv, cr);

            for (int py = 0; py < 16; py++) {
                for (int px = 0; px < 16; px++) {
                    int uv = (py >> 1) * 8 + (px >> 1);
                    float ypix;
                    if (py < 8) ypix = (px < 8) ? y0[py * 8 + px] : y1[py * 8 + (px - 8)];
                    else        ypix = (px < 8) ? y2[(py - 8) * 8 + px] : y3[(py - 8) * 8 + (px - 8)];
                    write_rgba5551_pixel(off + (uint32_t)((py * 16 + px) * 2), ypix, cb[uv], cr[uv]);
                }
            }
        }
    }
}

void rsp_execute_task(void) {
    N64OSTask *t = &g_n64.last_task;
    t->task_type        = read_be32(g_n64.sp_dmem, 0xFC0u);
    t->flags            = read_be32(g_n64.sp_dmem, 0xFC4u);
    t->ucode_boot       = read_be32(g_n64.sp_dmem, 0xFC8u);
    t->ucode_boot_size  = read_be32(g_n64.sp_dmem, 0xFCCu);
    t->ucode            = read_be32(g_n64.sp_dmem, 0xFD0u);
    t->ucode_size       = read_be32(g_n64.sp_dmem, 0xFD4u);
    t->ucode_data       = read_be32(g_n64.sp_dmem, 0xFD8u);
    t->ucode_data_size  = read_be32(g_n64.sp_dmem, 0xFDCu);
    t->dram_stack       = read_be32(g_n64.sp_dmem, 0xFE0u);
    t->dram_stack_size  = read_be32(g_n64.sp_dmem, 0xFE4u);
    t->output_buff      = read_be32(g_n64.sp_dmem, 0xFE8u);
    t->output_buff_size = read_be32(g_n64.sp_dmem, 0xFECu);
    t->data_ptr         = read_be32(g_n64.sp_dmem, 0xFF0u);
    t->data_size        = read_be32(g_n64.sp_dmem, 0xFF4u);
    t->yield_data_ptr   = read_be32(g_n64.sp_dmem, 0xFF8u);
    t->yield_data_size  = read_be32(g_n64.sp_dmem, 0xFFCu);

    switch (t->task_type) {
        case M_GFXTASK:
            g_n64.rsp_gfx_count++;
            detect_gfx_ucode(t->ucode_data, t->ucode_data_size);

            dbg_log_ostask(t->task_type, t->ucode, t->ucode_size,
                t->ucode_data, t->ucode_data_size, t->data_ptr, t->data_size);
            f3d_process_display_list(t->data_ptr);

            g_n64.sp_status = (g_n64.sp_status & ~0x180u) | 0x203u;
            if (g_n64.sp_status & 0x40u) mi_set_interrupt(MI_INTR_SP);
            mi_set_interrupt(MI_INTR_DP);
            break;

        case M_AUDTASK:
            g_n64.rsp_aud_count++;
            //detect_aud_abi(t->ucode_data);
            detect_aud_abi(t->ucode_data, t->data_ptr, t->data_size);
            dbg_log_ostask(t->task_type, t->ucode, t->ucode_size,
                t->ucode_data, t->ucode_data_size, t->data_ptr, t->data_size);
            audio_hle_process_list(t->data_ptr, t->data_size);
            
            g_n64.sp_status = (g_n64.sp_status & ~0x180u) | 0x203u;
            if (g_n64.sp_status & 0x40u) mi_set_interrupt(MI_INTR_SP);
            break;

        case M_JPGTASK:
            g_n64.rsp_other_count++;
            execute_jpeg_task(t->data_ptr);

            g_n64.sp_status = (g_n64.sp_status & ~0x180u) | 0x203u;
            if (g_n64.sp_status & 0x40u) mi_set_interrupt(MI_INTR_SP);
            break;

        default:
            g_n64.rsp_other_count++;
            dbg_log_ostask(t->task_type, t->ucode, t->ucode_size,
                t->ucode_data, t->ucode_data_size, t->data_ptr, t->data_size);
            dbg_trap_once(DBG_CAT_RSP_TASK, t->task_type, t->ucode, t->data_ptr, "Unhandled OSTask");
            g_n64.sp_status = (g_n64.sp_status & ~0x180u) | 0x203u;
            if (g_n64.sp_status & 0x40u) mi_set_interrupt(MI_INTR_SP);
            mi_set_interrupt(MI_INTR_DP);
            break;
    }
}

void rsp_on_state_loaded(void) {
    s_last_gfx_ucode_data = 0xFFFFFFFFu;
    s_last_aud_ucode_data = 0xFFFFFFFFu;
}