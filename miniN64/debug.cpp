#include "n64.h"
#include <stdarg.h>

uint32_t g_dbg_pc_ring[64];
uint32_t g_dbg_pc_idx = 0;
bool     g_dbg_trace_active = false;
bool     g_dbg_audio_telemetry = false;

/* --- CRC32 --- */
static uint32_t s_crc_tbl[256];
static bool     s_crc_ready = false;

uint32_t dbg_crc32(const uint8_t *buf, uint32_t len) {
    if (!s_crc_ready) {
        for (uint32_t i = 0; i < 256u; i++) {
            uint32_t c = i;
            for (int j = 0; j < 8; j++) c = (c & 1u) ? ((c >> 1) ^ 0xEDB88320u) : (c >> 1);
            s_crc_tbl[i] = c;
        }
        s_crc_ready = true;
    }
    uint32_t crc = 0xFFFFFFFFu;
    for (uint32_t i = 0; i < len; i++) {
        crc = (crc >> 8) ^ s_crc_tbl[(crc ^ buf[i]) & 0xFFu];
    }
    return ~crc;
}

/* --- 중복 제거 트랩 테이블 --- */
#define MAX_TRAPS 512u
typedef struct {
    DbgCat   cat;
    uint32_t key;
    uint32_t v0;
    uint32_t v1;
    uint32_t hits;
    char     note[48];
} TrapEntry;

static TrapEntry s_traps[MAX_TRAPS];
static uint32_t  s_trap_count = 0;

/* --- OSTask 지문 캐시 --- */
#define MAX_SEEN_TASKS 64u
typedef struct {
    uint32_t type;
    uint32_t uc_crc;
    uint32_t ucd_crc;
} SeenTask;

static SeenTask s_seen_tasks[MAX_SEEN_TASKS];
static uint32_t s_seen_task_count = 0;

/* --- 트레이스 파일 (F7) --- */
static FILE    *s_trace_fp = NULL;
static uint32_t s_trace_left = 0;

/* --- 오디오 텔레메트리 & WAV 덤프 (F6, F8) --- */
static FILE    *s_wav_fp = NULL;
static uint32_t s_wav_data_bytes = 0;
static int      s_wav_rate = 32000;

static uint32_t s_aud_frames = 0;
static uint32_t s_aud_pushes = 0;
static uint32_t s_aud_bytes_pushed = 0;
static uint32_t s_aud_drops = 0;
static uint32_t s_aud_clears = 0;
static uint32_t s_aud_underruns = 0;
static uint32_t s_aud_qmin = 0xFFFFFFFFu;
static uint32_t s_aud_qmax = 0;
static uint32_t s_aud_dac_reg = 0;
static int      s_aud_calc_hz = 0;

static const char *cat_name(DbgCat c) {
    switch (c) {
        case DBG_CAT_CPU:      return "CPU";
        case DBG_CAT_COP0:     return "COP0";
        case DBG_CAT_FPU:      return "FPU";
        case DBG_CAT_TLB_MISS: return "TLB_MISS";
        case DBG_CAT_MMIO_R:   return "MMIO_R";
        case DBG_CAT_MMIO_W:   return "MMIO_W";
        case DBG_CAT_PIF:      return "PIF";
        case DBG_CAT_F3D:      return "F3D";
        case DBG_CAT_AUD:      return "AUD";
        case DBG_CAT_RSP_TASK: return "RSP_TASK";
        default:               return "UNK";
    }
}

static void wav_close_locked(void) {
    if (!s_wav_fp) return;
    uint32_t riff_sz = 36u + s_wav_data_bytes;
    fseek(s_wav_fp, 4, SEEK_SET);
    fwrite(&riff_sz, 4, 1, s_wav_fp);
    fseek(s_wav_fp, 40, SEEK_SET);
    fwrite(&s_wav_data_bytes, 4, 1, s_wav_fp);
    fclose(s_wav_fp);
    s_wav_fp = NULL;
    printf("[DBG-WAV] Saved audio_dump.wav (%u bytes, %d Hz)\n", s_wav_data_bytes, s_wav_rate);
    s_wav_data_bytes = 0;
}

void dbg_reset(void) {
    wav_close_locked();
    if (s_trace_fp) { fclose(s_trace_fp); s_trace_fp = NULL; }
    g_dbg_trace_active = false;
    s_trace_left = 0;

    memset(g_dbg_pc_ring, 0, sizeof(g_dbg_pc_ring));
    g_dbg_pc_idx = 0;
    s_trap_count = 0;
    s_seen_task_count = 0;

    s_aud_frames = s_aud_pushes = s_aud_bytes_pushed = 0;
    s_aud_drops = s_aud_clears = s_aud_underruns = 0;
    s_aud_qmin = 0xFFFFFFFFu;
    s_aud_qmax = 0;
}

void dbg_shutdown(void) {
    wav_close_locked();
    if (s_trace_fp) { fclose(s_trace_fp); s_trace_fp = NULL; }
    g_dbg_trace_active = false;
}

void dbg_trap_once(DbgCat cat, uint32_t key, uint32_t v0, uint32_t v1, const char *note) {
    for (uint32_t i = 0; i < s_trap_count; i++) {
        if (s_traps[i].cat == cat && s_traps[i].key == key) {
            s_traps[i].hits++;
            return;
        }
    }
    if (s_trap_count < MAX_TRAPS) {
        TrapEntry *e = &s_traps[s_trap_count++];
        e->cat  = cat;
        e->key  = key;
        e->v0   = v0;
        e->v1   = v1;
        e->hits = 1u;
        snprintf(e->note, sizeof(e->note), "%s", note ? note : "");
    }
    printf("[TRAP:%s] key=0x%08X v0=0x%08X v1=0x%08X PC=0x%08X %s\n",
           cat_name(cat), key, v0, v1, g_n64.pc, note ? note : "");
    if (g_dbg_trace_active) {
        dbg_trace_line("[TRAP:%s] key=0x%08X v0=0x%08X v1=0x%08X %s",
                       cat_name(cat), key, v0, v1, note ? note : "");
    }
}

void dbg_log_ostask(uint32_t task_type,
                    uint32_t ucode_addr, uint32_t ucode_size,
                    uint32_t ucode_data_addr, uint32_t ucode_data_size,
                    uint32_t data_ptr, uint32_t data_size) {
    uint32_t uc_phys  = virt_to_phys(ucode_addr);
    uint32_t ucd_phys = virt_to_phys(ucode_data_addr);
    uint32_t uc_len   = (ucode_size == 0 || ucode_size > 0x1000u) ? 0x1000u : ucode_size;
    uint32_t ucd_len  = (ucode_data_size == 0 || ucode_data_size > 0x800u) ? 0x800u : ucode_data_size;

    uint32_t uc_crc  = (uc_phys  + uc_len  <= RDRAM_ALLOC_SIZE) ? dbg_crc32(g_n64.rdram + uc_phys,  uc_len)  : 0u;
    uint32_t ucd_crc = (ucd_phys + ucd_len <= RDRAM_ALLOC_SIZE) ? dbg_crc32(g_n64.rdram + ucd_phys, ucd_len) : 0u;

    for (uint32_t i = 0; i < s_seen_task_count; i++) {
        if (s_seen_tasks[i].type == task_type &&
            s_seen_tasks[i].uc_crc == uc_crc &&
            s_seen_tasks[i].ucd_crc == ucd_crc) {
            return;
        }
    }
    if (s_seen_task_count < MAX_SEEN_TASKS) {
        s_seen_tasks[s_seen_task_count].type    = task_type;
        s_seen_tasks[s_seen_task_count].uc_crc  = uc_crc;
        s_seen_tasks[s_seen_task_count].ucd_crc = ucd_crc;
        s_seen_task_count++;
    }

    /* ucode_data 내부의 RSP 버전 문자열 추출 (최대 96자) */
    char ver[97];
    ver[0] = '\0';
    if (ucd_phys + ucd_len <= RDRAM_ALLOC_SIZE) {
        const uint8_t *p = g_n64.rdram + ucd_phys;
        uint32_t best_off = 0, best_run = 0, cur_run = 0;
        for (uint32_t i = 0; i < ucd_len; i++) {
            if (p[i] >= 32 && p[i] <= 126) {
                cur_run++;
                if (cur_run > best_run) {
                    best_run = cur_run;
                    best_off = i + 1u - cur_run;
                }
            } else {
                cur_run = 0;
            }
        }
        if (best_run >= 4u) {
            uint32_t n = (best_run > 96u) ? 96u : best_run;
            memcpy(ver, p + best_off, n);
            ver[n] = '\0';
        }
    }

    printf("[RSP-FP] Type=%u | ucode=0x%08X(sz=0x%X,crc=0x%08X) | data=0x%08X(sz=0x%X,crc=0x%08X) | list=0x%08X(sz=0x%X)\n",
           task_type, ucode_addr, ucode_size, uc_crc, ucode_data_addr, ucode_data_size, ucd_crc, data_ptr, data_size);
    printf("         GFX=%u AUD_ABI=%u | VerStr=\"%s\"\n",
           g_n64.gfx_ucode, g_n64.aud_abi, ver[0] ? ver : "(none)");
}

/* --- 트레이스 (F7) --- */
void dbg_toggle_trace(uint32_t max_lines) {
    if (g_dbg_trace_active) {
        if (s_trace_fp) { fclose(s_trace_fp); s_trace_fp = NULL; }
        g_dbg_trace_active = false;
        printf("[DBG-TRACE] Stopped manually.\n");
        return;
    }
    s_trace_fp = fopen("trace_dump.txt", "w");
    if (!s_trace_fp) return;
    s_trace_left = max_lines ? max_lines : 2000u;
    g_dbg_trace_active = true;
    fprintf(s_trace_fp, "=== N64 Trace Start | ROM=%s (%s) | VI=%u ===\n",
            g_n64.rom_info.title, g_n64.rom_info.game_id, g_n64.vi_frame_count);
    printf("[DBG-TRACE] Recording %u events to trace_dump.txt...\n", s_trace_left);
}

void dbg_trace_line(const char *fmt, ...) {
    if (!g_dbg_trace_active || !s_trace_fp) return;
    va_list ap;
    va_start(ap, fmt);
    fprintf(s_trace_fp, "[VI=%u PC=%08X] ", g_n64.vi_frame_count, g_n64.pc);
    vfprintf(s_trace_fp, fmt, ap);
    fputc('\n', s_trace_fp);
    va_end(ap);

    if (--s_trace_left == 0u) {
        fclose(s_trace_fp);
        s_trace_fp = NULL;
        g_dbg_trace_active = false;
        printf("[DBG-TRACE] Finished writing trace_dump.txt\n");
    }
}

/* --- 오디오 텔레메트리 & WAV 덤프 (F6, F8) --- */
void dbg_audio_on_dacrate(uint32_t dac_reg, int calc_hz, int actual_hz) {
    s_aud_dac_reg = dac_reg;
    s_aud_calc_hz = calc_hz;
    printf("[DBG-AUD] AI_DACRATE=0x%X -> calc=%d Hz | SDL_dev=%d Hz\n",
           dac_reg, calc_hz, actual_hz);
}

void dbg_audio_toggle_wav(int sample_rate) {
    if (s_wav_fp) {
        wav_close_locked();
        return;
    }
    s_wav_fp = fopen("audio_dump.wav", "wb");
    if (!s_wav_fp) return;

    s_wav_rate = (sample_rate >= 8000 && sample_rate <= 48000) ? sample_rate : 32000;
    s_wav_data_bytes = 0;

    uint8_t hdr[44];
    uint32_t byte_rate = (uint32_t)s_wav_rate * 4u;
    memcpy(hdr +  0, "RIFF", 4);
    memset(hdr +  4, 0, 4);
    memcpy(hdr +  8, "WAVE", 4);
    memcpy(hdr + 12, "fmt ", 4);
    uint32_t fmt_sz = 16u; uint16_t pcm_fmt = 1u, ch = 2u, blk = 4u, bps = 16u;
    uint32_t sr = (uint32_t)s_wav_rate;
    memcpy(hdr + 16, &fmt_sz, 4);
    memcpy(hdr + 20, &pcm_fmt, 2);
    memcpy(hdr + 22, &ch, 2);
    memcpy(hdr + 24, &sr, 4);
    memcpy(hdr + 28, &byte_rate, 4);
    memcpy(hdr + 32, &blk, 2);
    memcpy(hdr + 34, &bps, 2);
    memcpy(hdr + 36, "data", 4);
    memset(hdr + 40, 0, 4);
    fwrite(hdr, 1, 44, s_wav_fp);

    printf("[DBG-WAV] Recording Raw DSP PCM to audio_dump.wav (%d Hz)... Press F6 to stop.\n", s_wav_rate);
}

void dbg_audio_on_push(const int16_t *pcm, uint32_t byte_len,
                       uint32_t queued_before, bool dropped, bool cleared) {
    s_aud_pushes++;
    s_aud_bytes_pushed += byte_len;
    if (dropped) s_aud_drops++;
    if (cleared) s_aud_clears++;
    if (queued_before < s_aud_qmin) s_aud_qmin = queued_before;
    if (queued_before > s_aud_qmax) s_aud_qmax = queued_before;

    /* 드롭 여부와 무관하게 순수 DSP 출력 PCM을 WAV에 기록 */
    if (s_wav_fp && pcm && byte_len > 0u) {
        fwrite(pcm, 1, byte_len, s_wav_fp);
        s_wav_data_bytes += byte_len;
    }
}

void dbg_audio_on_frame_tick(uint32_t queued_now) {
    s_aud_frames++;
    if (queued_now == 0u) s_aud_underruns++;
    if (queued_now < s_aud_qmin) s_aud_qmin = queued_now;
    if (queued_now > s_aud_qmax) s_aud_qmax = queued_now;

    if (s_aud_frames >= 60u) {
        if (g_dbg_audio_telemetry || s_wav_fp) {
            uint32_t expected_bps = (uint32_t)g_n64.audio_sample_rate * 4u;
            printf("[AUD-1S] DAC=%dHz(SDL=%dHz) | Push=%u(%u B, exp=%u B) | Drop=%u Clr=%u Underrun=%u | Q=%u..%u B\n",
                   s_aud_calc_hz, g_n64.audio_sample_rate,
                   s_aud_pushes, s_aud_bytes_pushed, expected_bps,
                   s_aud_drops, s_aud_clears, s_aud_underruns,
                   (s_aud_qmin == 0xFFFFFFFFu) ? 0u : s_aud_qmin, s_aud_qmax);
        }
        s_aud_frames = s_aud_pushes = s_aud_bytes_pushed = 0;
        s_aud_drops = s_aud_clears = s_aud_underruns = 0;
        s_aud_qmin = 0xFFFFFFFFu;
        s_aud_qmax = 0;
    }
}

/* --- 행(Hang)/예외 스냅샷 덤프 (F4) --- */
void dbg_dump_snapshot(const char *reason) {
    FILE *fp = fopen("diag_dump.txt", "w");
    if (!fp) return;

    fprintf(fp, "=== N64 Diagnostic Snapshot (%s) ===\n", reason ? reason : "Manual F4");
    fprintf(fp, "ROM: %s | ID=%s | CIC-%u | RAM=%uMB | SRAM=%d | EEP16K=%d\n",
            g_n64.rom_info.title, g_n64.rom_info.game_id, g_n64.rom_info.cic_type,
            g_n64.reported_ram_size / (1024u * 1024u),
            g_n64.rom_info.use_sram ? 1 : 0, g_n64.rom_info.use_eeprom_16k ? 1 : 0);
    fprintf(fp, "VI_Frames=%u | TotalInsts=%llu | Exceptions=%u | UnkOps=%u\n",
            g_n64.vi_frame_count, (unsigned long long)g_n64.total_insts,
            g_n64.exception_count, g_n64.unknown_op_count);
    fprintf(fp, "RSP: GFX=%u (ucode=%u) | AUD=%u (abi=%u) | OTHER=%u | Tri=%u | PIF_Pkts=%u\n\n",
            g_n64.rsp_gfx_count, g_n64.gfx_ucode,
            g_n64.rsp_aud_count, g_n64.aud_abi,
            g_n64.rsp_other_count, g_n64.f3d_tri_count, g_n64.pif_packet_count);

    fprintf(fp, "[CPU / COP0]\n");
    fprintf(fp, "PC=0x%08X NextPC=0x%08X Delay=%d | RA=0x%08X SP=0x%08X GP=0x%08X\n",
            g_n64.pc, g_n64.next_pc, g_n64.next_delay_slot ? 1 : 0,
            (uint32_t)g_n64.gpr[31], (uint32_t)g_n64.gpr[29], (uint32_t)g_n64.gpr[28]);
    fprintf(fp, "Status=0x%08X Cause=0x%08X EPC=0x%08X BadVAddr=0x%08X\n",
            g_n64.cp0[12], g_n64.cp0[13], g_n64.cp0[14], g_n64.cp0[8]);
    fprintf(fp, "Count=0x%08X Compare=0x%08X EntryHi=0x%08X\n\n",
            g_n64.cp0[9], g_n64.cp0[11], g_n64.cp0[10]);

    static const char *gpr_names[32] = {
        "r0","at","v0","v1","a0","a1","a2","a3","t0","t1","t2","t3","t4","t5","t6","t7",
        "s0","s1","s2","s3","s4","s5","s6","s7","t8","t9","k0","k1","gp","sp","fp","ra"
    };
    fprintf(fp, "[GPR]\n");
    for (int i = 0; i < 32; i += 4) {
        fprintf(fp, "  %-2s=%016llX  %-2s=%016llX  %-2s=%016llX  %-2s=%016llX\n",
                gpr_names[i],   (unsigned long long)g_n64.gpr[i],
                gpr_names[i+1], (unsigned long long)g_n64.gpr[i+1],
                gpr_names[i+2], (unsigned long long)g_n64.gpr[i+2],
                gpr_names[i+3], (unsigned long long)g_n64.gpr[i+3]);
    }

    fprintf(fp, "\n[Recent 64 PCs (oldest -> newest)]\n");
    for (uint32_t i = 0; i < 64u; i++) {
        uint32_t p = g_dbg_pc_ring[(g_dbg_pc_idx + i) & 63u];
        fprintf(fp, "%08X%s", p, ((i & 7u) == 7u) ? "\n" : " ");
    }

    fprintf(fp, "\n[MMIO]\n");
    fprintf(fp, "MI: intr=0x%02X mask=0x%02X pending=%d\n",
            g_n64.mi_intr, g_n64.mi_intr_mask, g_n64.mi_pending ? 1 : 0);
    fprintf(fp, "SP: status=0x%08X pc=0x%03X starts=%u\n",
            g_n64.sp_status, g_n64.sp_pc, g_n64.sp_start_count);
    fprintf(fp, "VI: status=0x%08X origin=0x%08X width=%u intr=%u cur=%u vsync=%u\n",
            g_n64.vi_status, g_n64.vi_origin, g_n64.vi_width,
            g_n64.vi_intr, g_n64.vi_current, g_n64.vi_vsync);
    fprintf(fp, "AI: dram=0x%08X len=0x%X ctrl=%u dac=0x%X(calc=%dHz,SDL=%dHz) Q=%uB\n",
            g_n64.ai_dram_addr, g_n64.ai_len, g_n64.ai_control,
            g_n64.ai_dac_rate, s_aud_calc_hz, g_n64.audio_sample_rate,
            sdl_get_queued_audio_bytes());
    fprintf(fp, "PI: dram=0x%08X cart=0x%08X status=0x%X | SI: dram=0x%08X status=0x%X\n",
            g_n64.pi_dram_addr, g_n64.pi_cart_addr, g_n64.pi_status,
            g_n64.si_dram_addr, g_n64.si_status);

    fprintf(fp, "\n[Active TLB Entries (tlb_has_entries=%d)]\n", g_n64.tlb_has_entries ? 1 : 0);
    for (int i = 0; i < 32; i++) {
        const TLBEntry *e = &g_n64.tlb[i];
        if ((e->entry_lo0 & 2u) || (e->entry_lo1 & 2u)) {
            fprintf(fp, "  TLB[%02d] Mask=%08X Hi=%08X Lo0=%08X Lo1=%08X\n",
                    i, e->page_mask, e->entry_hi, e->entry_lo0, e->entry_lo1);
        }
    }

    fprintf(fp, "\n[Recorded Traps (%u unique)]\n", s_trap_count);
    for (uint32_t i = 0; i < s_trap_count; i++) {
        const TrapEntry *t = &s_traps[i];
        fprintf(fp, "  %-8s key=0x%08X v0=0x%08X v1=0x%08X hits=%u %s\n",
                cat_name(t->cat), t->key, t->v0, t->v1, t->hits, t->note);
    }

    fclose(fp);
    printf("[DBG] Snapshot saved to diag_dump.txt (PC=0x%08X, Traps=%u)\n", g_n64.pc, s_trap_count);
}