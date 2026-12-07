#include "n64.h"
#include <math.h>

enum {
    A_INIT       = 0x01u,
    A_LOOP       = 0x02u,
    A_LEFT       = 0x02u,
    A_VOL        = 0x04u,
    A_ADPCM_2BIT = 0x04u,
    A_AUX        = 0x08u
};

static uint8_t  s_aud_buf[0x2000];
static uint32_t s_aud_seg[16];
static int16_t  s_adpcm_table[256];

static uint8_t  s_move_tmp[0x2000];
static uint8_t  s_adpcm_in[4096];
static int32_t  s_resamp_in[8200];
static int16_t  s_int_l[2048];
static int16_t  s_int_r[2048];

static int32_t  s_resample_lut[256];
static bool     s_lut_ready = false;

static uint32_t s_in_buf, s_out_buf, s_count;
static uint32_t s_aux_a, s_aux_c, s_aux_e;
static uint32_t s_loop_val;

/* ABI1 엔벨로프 상태 */
static int32_t  s_vol[2], s_target[2];
static uint32_t s_rate[2];
static int32_t  s_dry, s_wet;
static uint32_t s_vol_dirty_mask;

/* ABI2 (Nead) 상태 */
static int32_t  s_nead_vol_l, s_nead_vol_r, s_nead_vol_wet;
static int32_t  s_nead_ramp_l, s_nead_ramp_r, s_nead_ramp_wet;
static uint32_t s_filter_count;
static int16_t  s_filter_lut[8];
static bool     s_filter_ready;

static inline int16_t clamp_s16(int32_t v) {
    if (v > 32767) return 32767;
    if (v < -32768) return -32768;
    return (int16_t)v;
}

static inline int16_t read_aud_s16(uint32_t off) {
    off &= 0x1FFEu;
    return (int16_t)(((uint16_t)s_aud_buf[off] << 8) | (uint16_t)s_aud_buf[off + 1u]);
}

static inline void write_aud_s16(uint32_t off, int16_t v) {
    off &= 0x1FFEu;
    s_aud_buf[off]      = (uint8_t)((uint16_t)v >> 8);
    s_aud_buf[off + 1u] = (uint8_t)((uint16_t)v & 0xFFu);
}

static inline int16_t read_dram_s16(uint32_t phys) {
    if (phys + 1u >= RDRAM_ALLOC_SIZE) return 0;
    return (int16_t)read_be16(g_n64.rdram, phys);
}

static inline void write_dram_s16(uint32_t phys, int16_t v) {
    if (phys + 1u >= RDRAM_ALLOC_SIZE) return;
    write_be16(g_n64.rdram, phys, (uint16_t)v);
}

static inline uint32_t aud_seg_to_phys(uint32_t seg_addr) {
    if (seg_addr & 0x80000000u) return seg_addr & 0x7FFFFFu;
    uint32_t seg = (seg_addr >> 24) & 0xFu;
    return (s_aud_seg[seg] + (seg_addr & 0xFFFFFFu)) & 0x7FFFFFu;
}

static inline uint32_t nead_addr_to_phys(uint32_t addr) {
    return virt_to_phys(addr) & 0x7FFFFFu;
}

static void init_resample_lut(void) {
    if (s_lut_ready) return;
    const double pi = 3.14159265358979323846;
    for (int p = 0; p < 64; p++) {
        double frac = (double)p / 64.0;
        double w[4], sum = 0.0;
        for (int k = 0; k < 4; k++) {
            double x = (double)(k - 1) - frac;
            double sinc = (fabs(x) < 1e-9) ? 1.0 : (sin(pi * x) / (pi * x));
            double u = (x + 2.0) / 4.0;
            double win = 0.42 - 0.5 * cos(2.0 * pi * u) + 0.08 * cos(4.0 * pi * u);
            w[k] = sinc * win;
            sum += w[k];
        }
        int32_t c0 = (int32_t)llround((w[0] / sum) * 32768.0);
        int32_t c1 = (int32_t)llround((w[1] / sum) * 32768.0);
        int32_t c2 = (int32_t)llround((w[2] / sum) * 32768.0);
        int32_t c3 = 32768 - c0 - c1 - c2;
        s_resample_lut[p * 4 + 0] = c0;
        s_resample_lut[p * 4 + 1] = c1;
        s_resample_lut[p * 4 + 2] = c2;
        s_resample_lut[p * 4 + 3] = c3;
    }
    s_lut_ready = true;
}
void audio_hle_reset(void) {
    init_resample_lut();
    memset(s_aud_buf, 0, sizeof(s_aud_buf));
    memset(s_aud_seg, 0, sizeof(s_aud_seg));
    memset(s_adpcm_table, 0, sizeof(s_adpcm_table));
    memset(s_filter_lut, 0, sizeof(s_filter_lut));

    s_in_buf = s_out_buf = s_count = 0;
    s_aux_a = s_aux_c = s_aux_e = 0;
    s_loop_val = 0;

    s_vol[0] = s_vol[1] = 0;
    s_target[0] = s_target[1] = 0;
    s_rate[0] = s_rate[1] = 0;
    s_dry = 0x7FFF;
    s_wet = 0;
    s_vol_dirty_mask = 0;

    s_nead_vol_l = s_nead_vol_r = s_nead_vol_wet = 0;
    s_nead_ramp_l = s_nead_ramp_r = s_nead_ramp_wet = 0;
    s_filter_count = 0;
    s_filter_ready = false;
}

/* --- 공통 버퍼/메모리 명령 --- */
static void cmd_clear_buff(uint32_t w0, uint32_t w1) {
    uint32_t dmem = w0 & 0x1FFFu;
    uint32_t cnt  = w1 & 0xFFFFu;
    if (cnt == 0) return;
    if (cnt > 8192u) cnt = 8192u;
    if (dmem + cnt <= 8192u) {
        memset(s_aud_buf + dmem, 0, cnt);
    } else {
        for (uint32_t i = 0; i < cnt; i++) s_aud_buf[(dmem + i) & 0x1FFFu] = 0;
    }
}

static void load_dmem_from_dram(uint32_t dmem, uint32_t src, uint32_t cnt) {
    if (cnt == 0) return;
    if (cnt > 8192u) cnt = 8192u;
    dmem &= 0x1FFFu;
    if (dmem + cnt <= 8192u && src + cnt <= RDRAM_ALLOC_SIZE) {
        memcpy(s_aud_buf + dmem, g_n64.rdram + src, cnt);
    } else {
        for (uint32_t i = 0; i < cnt; i++) {
            s_aud_buf[(dmem + i) & 0x1FFFu] = (src + i < RDRAM_ALLOC_SIZE) ? g_n64.rdram[src + i] : 0;
        }
    }
}

static void save_dmem_to_dram(uint32_t dmem, uint32_t dst, uint32_t cnt) {
    if (cnt == 0) return;
    if (cnt > 8192u) cnt = 8192u;
    dmem &= 0x1FFFu;
    if (dmem + cnt <= 8192u && dst + cnt <= RDRAM_ALLOC_SIZE) {
        memcpy(g_n64.rdram + dst, s_aud_buf + dmem, cnt);
    } else {
        for (uint32_t i = 0; i < cnt; i++) {
            if (dst + i < RDRAM_ALLOC_SIZE) g_n64.rdram[dst + i] = s_aud_buf[(dmem + i) & 0x1FFFu];
        }
    }
}

static void cmd_dmem_move(uint32_t w0, uint32_t w1) {
    uint32_t src = w0 & 0x1FFFu;
    uint32_t dst = (w1 >> 16) & 0x1FFFu;
    uint32_t cnt = w1 & 0xFFFFu;
    if (cnt == 0) return;
    if (cnt > 8192u) cnt = 8192u;
    if (src + cnt <= 8192u && dst + cnt <= 8192u) {
        memmove(s_aud_buf + dst, s_aud_buf + src, cnt);
    } else {
        for (uint32_t i = 0; i < cnt; i++) s_move_tmp[i] = s_aud_buf[(src + i) & 0x1FFFu];
        for (uint32_t i = 0; i < cnt; i++) s_aud_buf[(dst + i) & 0x1FFFu] = s_move_tmp[i];
    }
}

static void cmd_load_adpcm(uint32_t w0, uint32_t w1, bool is_abi2) {
    uint32_t num = (w0 & 0xFFFFu) >> 1;
    if (num > 256u) num = 256u;
    uint32_t src = is_abi2 ? nead_addr_to_phys(w1) : aud_seg_to_phys(w1);
    for (uint32_t i = 0; i < num; i++) s_adpcm_table[i] = read_dram_s16(src + i * 2u);
}

/* --- 4비트 / 2비트 VADPCM 디코더 --- */
static void cmd_adpcm(uint32_t w0, uint32_t w1, bool is_abi2) {
    if (s_count == 0) return;
    uint32_t flags = (w0 >> 16) & 0xFFu;
    uint32_t state_addr = is_abi2 ? nead_addr_to_phys(w1) : aud_seg_to_phys(w1);
    bool is_2bit = is_abi2 && ((flags & A_ADPCM_2BIT) != 0);

    uint32_t num_blocks = (s_count + 31u) >> 5;
    if (num_blocks == 0) return;
    uint32_t blk_bytes = is_2bit ? 5u : 9u;
    uint32_t total_in  = num_blocks * blk_bytes;
    if (total_in > 4096u) return;

    for (uint32_t i = 0; i < total_in; i++) {
        s_adpcm_in[i] = s_aud_buf[(s_in_buf + i) & 0x1FFFu];
    }

    int32_t out_samp[16], in_samp[16];
    if (flags & A_INIT) {
        memset(out_samp, 0, sizeof(out_samp));
    } else if (flags & A_LOOP) {
        for (int i = 0; i < 16; i++) out_samp[i] = read_dram_s16(s_loop_val + (uint32_t)(i * 2));
    } else {
        for (int i = 0; i < 16; i++) out_samp[i] = read_dram_s16(state_addr + (uint32_t)(i * 2));
    }

    uint32_t in_pos  = 0;
    uint32_t out_ptr = s_out_buf & 0x1FFEu;

    for (uint32_t blk = 0; blk < num_blocks; blk++) {
        /*
        uint8_t code  = s_adpcm_in[in_pos++];
        uint32_t shift = (code >> 4) & 0x0Fu;
        if (shift > 12u) shift = 12u;
        int32_t scale1 = 1 << shift;
        uint32_t book_base = ((uint32_t)(code & 0x0Fu) << 4) & 0xF0u;
        */
        uint8_t  code = s_adpcm_in[in_pos++];
        uint32_t shift = (code >> 4) & 0x0Fu;
        int32_t  scale1 = (shift <= 12u) ? (1 << shift) : 0;
        uint32_t book_base = ((uint32_t)(code & 0x0Fu) << 4) & 0xF0u;

        if (is_2bit) {
            for (int k = 0; k < 4; k++) {
                uint8_t b = s_adpcm_in[in_pos++];
                for (int n = 0; n < 4; n++) {
                    int32_t v2 = (b >> (6 - n * 2)) & 3;
                    if (v2 >= 2) v2 -= 4;
                    in_samp[k * 4 + n] = v2 * 4 * scale1;
                }
            }
        } else {
            for (int k = 0; k < 8; k++) {
                uint8_t b = s_adpcm_in[in_pos++];
                int32_t hi = (b >> 4) & 0x0F; if (hi >= 8) hi -= 16;
                int32_t lo = b & 0x0F;        if (lo >= 8) lo -= 16;
                in_samp[k * 2]     = hi * scale1;
                in_samp[k * 2 + 1] = lo * scale1;
            }
        }

        for (int sub = 0; sub < 2; sub++) {
            int32_t l1 = (sub == 0) ? out_samp[14] : out_samp[6];
            int32_t l2 = (sub == 0) ? out_samp[15] : out_samp[7];
            for (int i = 0; i < 8; i++) {
                int64_t acc = (int64_t)l1 * s_adpcm_table[book_base + i] +
                              (int64_t)l2 * s_adpcm_table[book_base + 8 + i] +
                              ((int64_t)in_samp[sub * 8 + i] << 11);
                for (int j = 0; j < i; j++) {
                    acc += (int64_t)in_samp[sub * 8 + j] * s_adpcm_table[book_base + 8 + (i - 1 - j)];
                }
                int32_t val = (int32_t)(acc >> 11);
                out_samp[sub * 8 + i] = clamp_s16(val);
            }
        }

        for (int i = 0; i < 16; i++) {
            write_aud_s16(out_ptr, (int16_t)out_samp[i]);
            out_ptr = (out_ptr + 2u) & 0x1FFEu;
        }
    }

    for (int i = 0; i < 16; i++) {
        write_dram_s16(state_addr + (uint32_t)(i * 2), (int16_t)out_samp[i]);
    }
}

/* --- 4탭 큐빅 폴리페이즈 리샘플러 (16.16 고정소수점) --- */
static void cmd_resample(uint32_t w0, uint32_t w1, bool is_abi2) {
    uint32_t num_out = s_count >> 1;
    if (num_out == 0) return;
    if (num_out > 4096u) num_out = 4096u;

    uint32_t flags = (w0 >> 16) & 0xFFu;
    //uint32_t pitch = (w0 & 0xFFFFu) << 1;
    uint32_t pitch = (w0 & 0xFFFFu) << 1;
    if (flags & 0x02u) pitch += 0x10000u;
    uint32_t state_addr = is_abi2 ? nead_addr_to_phys(w1) : aud_seg_to_phys(w1);

   

    uint32_t accum = (flags & A_INIT) ? 0u : (uint32_t)read_be16(g_n64.rdram, state_addr + 8u);
    uint32_t max_src = ((accum + num_out * pitch) >> 16) + 4u;
    if (max_src < 8u) max_src = 8u;
    if (max_src > 8192u) max_src = 8192u;

    if (flags & A_INIT) {
        s_resamp_in[0] = s_resamp_in[1] = s_resamp_in[2] = s_resamp_in[3] = 0;
    } else {
        for (int i = 0; i < 4; i++) s_resamp_in[i] = read_dram_s16(state_addr + (uint32_t)(i * 2));
    }

    uint32_t off = s_in_buf & 0x1FFEu;
    for (uint32_t i = 0; i < max_src; i++) {
        s_resamp_in[4u + i] = read_aud_s16(off);
        off = (off + 2u) & 0x1FFEu;
    }

    uint32_t out_ptr = s_out_buf & 0x1FFEu;
    for (uint32_t i = 0; i < num_out; i++) {
        uint32_t idx = accum >> 16;
        if (idx > max_src) idx = max_src;
        uint32_t phase = (accum >> 10) & 63u;
        const int32_t *lut = &s_resample_lut[phase * 4u];

        int64_t acc = (int64_t)s_resamp_in[idx]     * lut[0] +
                      (int64_t)s_resamp_in[idx + 1] * lut[1] +
                      (int64_t)s_resamp_in[idx + 2] * lut[2] +
                      (int64_t)s_resamp_in[idx + 3] * lut[3];
       // write_aud_s16(out_ptr, clamp_s16((int32_t)(acc >> 15)));
        write_aud_s16(out_ptr, clamp_s16((int32_t)((acc+16384) >> 15)));
        out_ptr = (out_ptr + 2u) & 0x1FFEu;
        accum += pitch;
    }

    uint32_t final_idx = accum >> 16;
    if (final_idx > max_src) final_idx = max_src;
    for (int i = 0; i < 4; i++) {
        write_dram_s16(state_addr + (uint32_t)(i * 2), (int16_t)s_resamp_in[final_idx + (uint32_t)i]);
    }
    if (state_addr + 9u < RDRAM_ALLOC_SIZE) {
        write_be16(g_n64.rdram, state_addr + 8u, (uint16_t)(accum & 0xFFFFu));
    }
}

/* --- ABI1 전용 커맨드 --- */
static void cmd_set_vol_abi1(uint32_t w0, uint32_t w1) {
    uint32_t flags = (w0 >> 16) & 0xFFu;
    if (flags & A_AUX) {
        s_dry = (int16_t)(w0 & 0xFFFFu);
        s_wet = (int16_t)(w1 & 0xFFFFu);
        //s_wet = (int16_t)(w1 >> 16);
        s_vol_dirty_mask |= 4u;
    } else {
        int lr = (flags & A_LEFT) ? 0 : 1;
        if (flags & A_VOL) {
            s_vol[lr] = (int16_t)(w0 & 0xFFFFu);
            s_vol_dirty_mask |= (lr == 0) ? 8u : 16u;
        } else {
            s_target[lr] = (int16_t)(w0 & 0xFFFFu);
            s_rate[lr]   = w1;
            s_vol_dirty_mask |= (lr == 0) ? 1u : 2u;
        }
    }
}

static double step_exp_vol(double cur_v, double tgt_v, double factor) {
    if (factor <= 0.0) return tgt_v;
    if (factor > 1.0) {
        if (fabs(cur_v) < 1.0 && tgt_v != 0.0) cur_v = (tgt_v > 0.0) ? 1.0 : -1.0;
        cur_v *= factor;
        if (tgt_v >= 0.0) { if (cur_v > tgt_v) cur_v = tgt_v; }
        else              { if (cur_v < tgt_v) cur_v = tgt_v; }
    } else if (factor < 1.0) {
        cur_v *= factor;
        if (tgt_v >= 0.0) { if (cur_v < tgt_v) cur_v = tgt_v; }
        else              { if (cur_v > tgt_v) cur_v = tgt_v; }
    }
    if (cur_v > 32767.0) cur_v = 32767.0;
    if (cur_v < -32768.0) cur_v = -32768.0;
    return cur_v;
}

static int32_t clamp_i32_dbl(double d) {
    if (d > 2147483647.0)  return INT32_MAX;
    if (d < -2147483648.0) return INT32_MIN;
    return (int32_t)d;
}

static void cmd_env_mixer_abi1(uint32_t w0, uint32_t w1) {
    uint32_t num_samp = s_count >> 1;
    if (num_samp == 0) return;

    uint32_t flags = (w0 >> 16) & 0xFFu;
    bool use_aux = (flags & A_AUX) != 0;
    uint32_t state_addr = aud_seg_to_phys(w1);

    double cur_l, cur_r, tgt_l, tgt_r;
    uint32_t rate_l, rate_r;
    int32_t dry_int, wet_int;

    if (flags & A_INIT) {
        cur_l = (double)s_vol[0];    cur_r = (double)s_vol[1];
        tgt_l = (double)s_target[0]; tgt_r = (double)s_target[1];
        rate_l = s_rate[0];          rate_r = s_rate[1];
        dry_int = s_dry;             wet_int = s_wet;
    } else {
        cur_l = (s_vol_dirty_mask & 8u)  ? (double)s_vol[0] : (double)(int32_t)read_be32(g_n64.rdram, state_addr) / 65536.0;
        cur_r = (s_vol_dirty_mask & 16u) ? (double)s_vol[1] : (double)(int32_t)read_be32(g_n64.rdram, state_addr + 4u) / 65536.0;
        if (s_vol_dirty_mask & 1u) { tgt_l = (double)s_target[0]; rate_l = s_rate[0]; }
        else { tgt_l = (double)(int32_t)read_be32(g_n64.rdram, state_addr + 8u);  rate_l = read_be32(g_n64.rdram, state_addr + 16u); }
        if (s_vol_dirty_mask & 2u) { tgt_r = (double)s_target[1]; rate_r = s_rate[1]; }
        else { tgt_r = (double)(int32_t)read_be32(g_n64.rdram, state_addr + 12u); rate_r = read_be32(g_n64.rdram, state_addr + 20u); }
        if (s_vol_dirty_mask & 4u) { dry_int = s_dry; wet_int = s_wet; }
        else { dry_int = (int32_t)read_be32(g_n64.rdram, state_addr + 24u); wet_int = (int32_t)read_be32(g_n64.rdram, state_addr + 28u); }
    }

    s_vol_dirty_mask = 0;
    double fac_l = (double)rate_l / 65536.0;
    double fac_r = (double)rate_r / 65536.0;

    uint32_t in_off = s_in_buf & 0x1FFEu;
    uint32_t dl_off = s_out_buf & 0x1FFEu;
    uint32_t dr_off = s_aux_a & 0x1FFEu;
    uint32_t wl_off = s_aux_c & 0x1FFEu;
    uint32_t wr_off = s_aux_e & 0x1FFEu;

    int32_t vol_l = (int32_t)cur_l;
    int32_t vol_r = (int32_t)cur_r;

    double cur_l_next = cur_l, cur_r_next = cur_r;
    double step_l = 0.0, step_r = 0.0;

    for (uint32_t i = 0; i < num_samp; i++) {
        if ((i & 7u) == 0u) {
            cur_l_next = step_exp_vol(cur_l, tgt_l, fac_l);
            cur_r_next = step_exp_vol(cur_r, tgt_r, fac_r);
            step_l = (cur_l_next - cur_l) * 0.125;
            step_r = (cur_r_next - cur_r) * 0.125;
        }

        int32_t vol_l = (int32_t)(cur_l + step_l * (double)(i & 7u));
        int32_t vol_r = (int32_t)(cur_r + step_r * (double)(i & 7u));

        int32_t in_s = read_aud_s16(in_off);
        int32_t vl = (in_s * vol_l) >> 15;
        int32_t vr = (in_s * vol_r) >> 15;

        write_aud_s16(dl_off, clamp_s16(read_aud_s16(dl_off) + ((vl * dry_int) >> 15)));
        write_aud_s16(dr_off, clamp_s16(read_aud_s16(dr_off) + ((vr * dry_int) >> 15)));

        if (use_aux) {
            write_aud_s16(wl_off, clamp_s16(read_aud_s16(wl_off) + ((vl * wet_int) >> 15)));
            write_aud_s16(wr_off, clamp_s16(read_aud_s16(wr_off) + ((vr * wet_int) >> 15)));
            wl_off = (wl_off + 2u) & 0x1FFEu;
            wr_off = (wr_off + 2u) & 0x1FFEu;
        }

        in_off = (in_off + 2u) & 0x1FFEu;
        dl_off = (dl_off + 2u) & 0x1FFEu;
        dr_off = (dr_off + 2u) & 0x1FFEu;

        if ((i & 7u) == 7u) {
            cur_l = cur_l_next;
            cur_r = cur_r_next;
        }
    }

    /*
    for (uint32_t i = 0; i < num_samp; i++) {
        int32_t in_s = read_aud_s16(in_off);
        int32_t vl = (in_s * vol_l) >> 15;
        int32_t vr = (in_s * vol_r) >> 15;

        write_aud_s16(dl_off, clamp_s16(read_aud_s16(dl_off) + ((vl * dry_int) >> 15)));
        write_aud_s16(dr_off, clamp_s16(read_aud_s16(dr_off) + ((vr * dry_int) >> 15)));

        if (use_aux) {
            write_aud_s16(wl_off, clamp_s16(read_aud_s16(wl_off) + ((vl * wet_int) >> 15)));
            write_aud_s16(wr_off, clamp_s16(read_aud_s16(wr_off) + ((vr * wet_int) >> 15)));
            wl_off = (wl_off + 2u) & 0x1FFEu;
            wr_off = (wr_off + 2u) & 0x1FFEu;
        }

        in_off = (in_off + 2u) & 0x1FFEu;
        dl_off = (dl_off + 2u) & 0x1FFEu;
        dr_off = (dr_off + 2u) & 0x1FFEu;

        if ((i & 7u) == 7u) {
            cur_l = step_exp_vol(cur_l, tgt_l, fac_l);
            cur_r = step_exp_vol(cur_r, tgt_r, fac_r);
            vol_l = (int32_t)cur_l;
            vol_r = (int32_t)cur_r;
        }
    } */

    if (state_addr + 31u < RDRAM_ALLOC_SIZE) {
        write_be32(g_n64.rdram, state_addr +  0u, (uint32_t)clamp_i32_dbl(cur_l * 65536.0));
        write_be32(g_n64.rdram, state_addr +  4u, (uint32_t)clamp_i32_dbl(cur_r * 65536.0));
        write_be32(g_n64.rdram, state_addr +  8u, (uint32_t)(int32_t)tgt_l);
        write_be32(g_n64.rdram, state_addr + 12u, (uint32_t)(int32_t)tgt_r);
        write_be32(g_n64.rdram, state_addr + 16u, rate_l);
        write_be32(g_n64.rdram, state_addr + 20u, rate_r);
        write_be32(g_n64.rdram, state_addr + 24u, (uint32_t)dry_int);
        write_be32(g_n64.rdram, state_addr + 28u, (uint32_t)wet_int);
    }
}

static void mix_buffers_core(uint32_t in_off, uint32_t out_off, uint32_t num_samp, int32_t gain) {
    in_off &= 0x1FFEu;
    out_off &= 0x1FFEu;
    for (uint32_t i = 0; i < num_samp; i++) {
        int32_t acc = read_aud_s16(out_off) + ((read_aud_s16(in_off) * gain) >> 15);
        write_aud_s16(out_off, clamp_s16(acc));
        in_off  = (in_off + 2u) & 0x1FFEu;
        out_off = (out_off + 2u) & 0x1FFEu;
    }
}

static void interleave_core(uint32_t out_off, uint32_t left_off, uint32_t right_off, uint32_t frames) {
    if (frames == 0) return;
    if (frames > 2048u) frames = 2048u;
    uint32_t lo = left_off & 0x1FFEu, ro = right_off & 0x1FFEu;
    for (uint32_t i = 0; i < frames; i++) {
        s_int_l[i] = read_aud_s16(lo);
        s_int_r[i] = read_aud_s16(ro);
        lo = (lo + 2u) & 0x1FFEu;
        ro = (ro + 2u) & 0x1FFEu;
    }
    uint32_t op = out_off & 0x1FFEu;
    for (uint32_t i = 0; i < frames; i++) {
        write_aud_s16(op, s_int_l[i]);
        write_aud_s16((op + 2u) & 0x1FFEu, s_int_r[i]);
        op = (op + 4u) & 0x1FFEu;
    }
}

static void cmd_polef_abi1(uint32_t w0, uint32_t w1) {
    uint32_t num_samp = s_count >> 1;
    if (num_samp == 0u) return;

    uint32_t flags = (w0 >> 16) & 0xFFu;
    int32_t  gain = (int16_t)(w0 & 0xFFFFu);
    uint32_t state_addr = aud_seg_to_phys(w1);

    int32_t out_samp[8];
    if (flags & A_INIT) {
        memset(out_samp, 0, sizeof(out_samp));
    }
    else {
        for (int i = 0; i < 8; i++) {
            out_samp[i] = read_dram_s16(state_addr + (uint32_t)(i * 2));
        }
    }

    uint32_t in_off = s_in_buf & 0x1FFEu;
    uint32_t out_off = s_out_buf & 0x1FFEu;
    uint32_t blocks = (num_samp + 7u) >> 3;

    for (uint32_t b = 0; b < blocks; b++) {
        int32_t in_samp[8];
        for (int i = 0; i < 8; i++) {
            int32_t s = read_aud_s16(in_off);
            in_samp[i] = (s * gain) >> 15;
            in_off = (in_off + 2u) & 0x1FFEu;
        }

        int32_t l1 = out_samp[6];
        int32_t l2 = out_samp[7];

        for (int i = 0; i < 8; i++) {
            int64_t acc = (int64_t)l1 * s_adpcm_table[i] +
                (int64_t)l2 * s_adpcm_table[8 + i] +
                ((int64_t)in_samp[i] << 11);
            for (int j = 0; j < i; j++) {
                acc += (int64_t)in_samp[j] * s_adpcm_table[8 + (i - 1 - j)];
            }
            out_samp[i] = clamp_s16((int32_t)(acc >> 11));
        }

        for (int i = 0; i < 8; i++) {
            write_aud_s16(out_off, (int16_t)out_samp[i]);
            out_off = (out_off + 2u) & 0x1FFEu;
        }
    }

    for (int i = 0; i < 8; i++) {
        write_dram_s16(state_addr + (uint32_t)(i * 2), (int16_t)out_samp[i]);
    }
}

/* --- ABI2 / Nead 전용 커맨드 (젤다 OoT) --- */
static void cmd_add_mixer_abi2(uint32_t w0, uint32_t w1) {
    uint32_t num_samp = ((w0 >> 12) & 0xFF0u) >> 1;
    uint32_t in_off = (w1 >> 16) & 0x1FFEu, out_off = w1 & 0x1FFEu;
    for (uint32_t i = 0; i < num_samp; i++) {
        write_aud_s16(out_off, clamp_s16(read_aud_s16(out_off) + read_aud_s16(in_off)));
        in_off  = (in_off + 2u) & 0x1FFEu;
        out_off = (out_off + 2u) & 0x1FFEu;
    }
}

static void cmd_resample_zoh_abi2(uint32_t w0, uint32_t w1) {
    uint32_t num_out = s_count >> 1;
    if (num_out == 0) return;
    if (num_out > 4096u) num_out = 4096u;
    uint32_t pitch = (w0 & 0xFFFFu) << 1;
    uint32_t accum = (w1 >> 16) & 0xFFFFu;
    uint32_t max_src = ((accum + num_out * pitch) >> 16) + 4u;
    if (max_src < 4u) max_src = 4u;
    if (max_src > 8192u) max_src = 8192u;

    uint32_t off = s_in_buf & 0x1FFEu;
    for (uint32_t i = 0; i < max_src; i++) {
        s_resamp_in[i] = read_aud_s16(off);
        off = (off + 2u) & 0x1FFEu;
    }
    uint32_t out_ptr = s_out_buf & 0x1FFEu;
    for (uint32_t i = 0; i < num_out; i++) {
        uint32_t idx = accum >> 16;
        if (idx >= max_src) idx = max_src - 1u;
        write_aud_s16(out_ptr, (int16_t)s_resamp_in[idx]);
        out_ptr = (out_ptr + 2u) & 0x1FFEu;
        accum += pitch;
    }
}

static void cmd_filter_abi2(uint32_t w0, uint32_t w1) {
    uint32_t flags = (w0 >> 16) & 0xFFu;
    uint32_t addr  = nead_addr_to_phys(w1);
    if (flags == 2u) {
        s_filter_count = w0 & 0xFFFFu;
        bool nz = false;
        for (int i = 0; i < 8; i++) {
            s_filter_lut[i] = read_dram_s16(addr + (uint32_t)(i * 2));
            if (s_filter_lut[i] != 0) nz = true;
        }
        s_filter_ready = nz;
        return;
    }
    if (!s_filter_ready) return;
    uint32_t num_samp = s_filter_count >> 1;
    if (num_samp == 0) return;
    if (num_samp > 4080u) num_samp = 4080u;
    uint32_t dmem = w0 & 0x1FFEu;

    if (flags & A_INIT) {
        for (int i = 0; i < 8; i++) s_resamp_in[i] = 0;
    } else {
        for (int i = 0; i < 8; i++) s_resamp_in[i] = read_dram_s16(addr + (uint32_t)(i * 2));
    }

    uint32_t off = dmem;
    for (uint32_t i = 0; i < num_samp; i++) {
        s_resamp_in[8u + i] = read_aud_s16(off);
        off = (off + 2u) & 0x1FFEu;
    }

    off = dmem;
    for (uint32_t i = 0; i < num_samp; i++) {
        int64_t acc = 0;
        for (int k = 0; k < 8; k++) {
            acc += (int64_t)s_resamp_in[i + 1u + (uint32_t)k] * s_filter_lut[k];
        }
        write_aud_s16(off, clamp_s16((int32_t)((acc + 16384) >> 15)));
        off = (off + 2u) & 0x1FFEu;
    }
    /*
    for (uint32_t i = 0; i < num_samp; i++) {
        int64_t acc = 0;
        for (int k = 0; k < 8; k++) acc += (int64_t)s_resamp_in[8u + i - (uint32_t)k] * s_filter_lut[k];
        write_aud_s16(off, clamp_s16((int32_t)(acc >> 15)));
        off = (off + 2u) & 0x1FFEu;
    }*/

    for (int i = 0; i < 8; i++) {
        write_dram_s16(addr + (uint32_t)(i * 2), (int16_t)s_resamp_in[num_samp + (uint32_t)i]);
    }
}

static void cmd_duplicate_abi2(uint32_t w0, uint32_t w1) {
    uint32_t rep = (w0 >> 16) & 0xFFu;
    uint32_t src = w0 & 0x1FFFu;
    uint32_t dst = (w1 >> 16) & 0x1FFFu;
    uint32_t blk = w1 & 0xFFFFu;
    if (rep == 0 || blk == 0 || blk > 8192u) return;
    for (uint32_t i = 0; i < blk; i++) s_move_tmp[i] = s_aud_buf[(src + i) & 0x1FFFu];
    for (uint32_t r = 0; r < rep; r++) {
        for (uint32_t i = 0; i < blk; i++) s_aud_buf[(dst + i) & 0x1FFFu] = s_move_tmp[i];
        dst = (dst + blk) & 0x1FFFu;
    }
}

static void cmd_hilo_gain_abi2(uint32_t w0, uint32_t w1) {
    int32_t gain = (int8_t)((w0 >> 16) & 0xFFu);
    uint32_t num_samp = (w0 & 0xFFFFu) >> 1;
    uint32_t dmem = (w1 >> 16) & 0x1FFEu;
    for (uint32_t i = 0; i < num_samp; i++) {
        write_aud_s16(dmem, clamp_s16((read_aud_s16(dmem) * gain) >> 4));
        dmem = (dmem + 2u) & 0x1FFEu;
    }
}

static void cmd_interl_abi2(uint32_t w0, uint32_t w1) {
    uint32_t num_samp = (w0 & 0xFFFFu) >> 1;
    if (num_samp == 0 || num_samp > 2048u) return;
    uint32_t in_off = (w1 >> 16) & 0x1FFEu, out_off = w1 & 0x1FFEu;
    for (uint32_t i = 0; i < num_samp; i++) {
        s_int_l[i] = read_aud_s16(in_off);
        in_off = (in_off + 4u) & 0x1FFEu;
    }
    for (uint32_t i = 0; i < num_samp; i++) {
        write_aud_s16(out_off, s_int_l[i]);
        out_off = (out_off + 2u) & 0x1FFEu;
    }
}

static void cmd_env_mixer_abi2(uint32_t w0, uint32_t w1) {
    uint32_t in_off = ((w0 >> 12) & 0xFF0u) & 0x1FFEu;
    uint32_t n_samp = (w0 >> 8) & 0xFFu;
    if (n_samp == 0u) return;

    uint32_t flags = w0 & 0xFFu;
    bool swap_rev = (flags & 0x10u) != 0;
    bool neg_l = (flags & 0x08u) != 0;
    bool neg_r = (flags & 0x04u) != 0;

    uint32_t dl_off = ((w1 >> 24) * 16u) & 0x1FFEu;
    uint32_t dr_off = (((w1 >> 16) & 0xFFu) * 16u) & 0x1FFEu;
    uint32_t wl_off = (((w1 >> 8) & 0xFFu) * 16u) & 0x1FFEu;
    uint32_t wr_off = ((w1 & 0xFFu) * 16u) & 0x1FFEu;

    int32_t vl = s_nead_vol_l, vr = s_nead_vol_r, vw = s_nead_vol_wet;
    int32_t rl = s_nead_ramp_l, rr = s_nead_ramp_r, rw = s_nead_ramp_wet;
    bool has_wet = (vw != 0 || rw != 0);

    for (uint32_t i = 0; i < n_samp; i++) {
        int32_t in_s = read_aud_s16(in_off);
        int32_t sl = (in_s * vl) >> 16;
        int32_t sr = (in_s * vr) >> 16;
        if (neg_l) sl = -sl;
        if (neg_r) sr = -sr;

        write_aud_s16(dl_off, clamp_s16(read_aud_s16(dl_off) + sl));
        write_aud_s16(dr_off, clamp_s16(read_aud_s16(dr_off) + sr));

        if (has_wet) {
            int32_t wsl = swap_rev ? sr : sl;
            int32_t wsr = swap_rev ? sl : sr;
            write_aud_s16(wl_off, clamp_s16(read_aud_s16(wl_off) + ((wsl * vw) >> 16)));
            write_aud_s16(wr_off, clamp_s16(read_aud_s16(wr_off) + ((wsr * vw) >> 16)));
            wl_off = (wl_off + 2u) & 0x1FFEu;
            wr_off = (wr_off + 2u) & 0x1FFEu;
        }

        in_off = (in_off + 2u) & 0x1FFEu;
        dl_off = (dl_off + 2u) & 0x1FFEu;
        dr_off = (dr_off + 2u) & 0x1FFEu;

        if ((i & 7u) == 7u) {
            vl += rl; if (vl > 65535) vl = 65535; else if (vl < 0) vl = 0;
            vr += rr; if (vr > 65535) vr = 65535; else if (vr < 0) vr = 0;
            vw += rw; if (vw > 65535) vw = 65535; else if (vw < 0) vw = 0;
        }
    }

    s_nead_vol_l = vl; s_nead_vol_r = vr; s_nead_vol_wet = vw;
}

static void cmd_s8dec_abi2(void) {
    uint32_t num_samp = s_count >> 1;
    if (num_samp == 0 || num_samp > 4096u) return;
    uint32_t in_ptr = s_in_buf & 0x1FFFu;
    for (uint32_t i = 0; i < num_samp; i++) s_move_tmp[i] = s_aud_buf[(in_ptr + i) & 0x1FFFu];
    uint32_t out_ptr = s_out_buf & 0x1FFEu;
    for (uint32_t i = 0; i < num_samp; i++) {
        write_aud_s16(out_ptr, (int16_t)((int8_t)s_move_tmp[i] * 256));
        out_ptr = (out_ptr + 2u) & 0x1FFEu;
    }
}

void audio_hle_process_list(uint32_t data_ptr, uint32_t data_size) {
    uint32_t pc = virt_to_phys(data_ptr);
    uint32_t num_cmds = data_size >> 3;
    if (num_cmds == 0 || num_cmds > 16384u) return;

    if (g_n64.aud_abi == AUD_ABI_2) {
        for (uint32_t i = 0; i < num_cmds; i++) {
            if (pc + 7u >= RDRAM_ALLOC_SIZE) break;
            uint32_t w0 = read_be32(g_n64.rdram, pc);
            uint32_t w1 = read_be32(g_n64.rdram, pc + 4u);
            pc += 8u;
            uint32_t cmd = w0 >> 24;

            switch (cmd) {
                case 0x01u: cmd_adpcm(w0, w1, true); break;
                case 0x02u: cmd_clear_buff(w0, w1); break;
                case 0x04u: cmd_add_mixer_abi2(w0, w1); break;
                case 0x05u: cmd_resample(w0, w1, true); break;
                case 0x06u: cmd_resample_zoh_abi2(w0, w1); break;
                case 0x07u: cmd_filter_abi2(w0, w1); break;
                case 0x08u: s_in_buf = w0 & 0xFFFFu; s_out_buf = w1 >> 16; s_count = w1 & 0xFFFFu; break;
                case 0x09u: cmd_duplicate_abi2(w0, w1); break;
                case 0x0Au: cmd_dmem_move(w0, w1); break;
                case 0x0Bu: cmd_load_adpcm(w0, w1, true); break;
                case 0x0Cu: {
                    uint32_t cnt = (w0 >> 12) & 0xFF0u;
                    if (cnt == 0) cnt = s_count;
                    if (cnt > 0) mix_buffers_core(w1 >> 16, w1 & 0xFFFFu, cnt >> 1, (int16_t)(w0 & 0xFFFFu));
                    break;
                }
                case 0x0Du: {
                    uint32_t cnt = (w0 >> 12) & 0xFF0u;
                    if (cnt == 0u) cnt = s_count;
                    interleave_core(w0 & 0xFFFu, (w1 >> 16) & 0xFFFu, w1 & 0xFFFu, cnt >> 1);
                    break;
                }
                case 0x0Eu: cmd_hilo_gain_abi2(w0, w1); break;
                case 0x0Fu: s_loop_val = nead_addr_to_phys(w1); break;
                case 0x11u: cmd_interl_abi2(w0, w1); break;
                case 0x12u:
                    s_nead_vol_wet  = (int32_t)((w0 >> 16) & 0xFFu) * 256;
                    s_nead_ramp_wet = (int16_t)(w0 & 0xFFFFu);
                    s_nead_ramp_l   = (int16_t)(w1 >> 16);
                    s_nead_ramp_r   = (int16_t)(w1 & 0xFFFFu);
                    break;
                case 0x13u: cmd_env_mixer_abi2(w0, w1); break;
                case 0x14u: load_dmem_from_dram(w0 & 0xFFFu, nead_addr_to_phys(w1), (w0 >> 12) & 0xFFFu); break;
                case 0x15u: save_dmem_to_dram(w0 & 0xFFFu, nead_addr_to_phys(w1), (w0 >> 12) & 0xFFFu); break;
                //case 0x16u: s_nead_vol_l = (int16_t)(w1 >> 16); s_nead_vol_r = (int16_t)(w1 & 0xFFFFu); break;

                case 0x16u:
                    s_nead_vol_l = (int32_t)((w1 >> 16) & 0xFFFFu);
                    s_nead_vol_r = (int32_t)(w1 & 0xFFFFu);
                    break;

                case 0x17u: cmd_s8dec_abi2(); break;
                default:
                    dbg_trap_once(DBG_CAT_AUD, (g_n64.aud_abi << 8) | cmd, w0, w1, "Unimpl Audio Cmd");
                    break;
            }
        }
    } else {
        for (uint32_t i = 0; i < num_cmds; i++) {
            if (pc + 7u >= RDRAM_ALLOC_SIZE) break;
            uint32_t w0 = read_be32(g_n64.rdram, pc);
            uint32_t w1 = read_be32(g_n64.rdram, pc + 4u);
            pc += 8u;
            uint32_t cmd = w0 >> 24;

            switch (cmd) {
                case 0x01u: cmd_adpcm(w0, w1, false); break;
                case 0x02u: cmd_clear_buff(w0, w1); break;
                case 0x03u: cmd_env_mixer_abi1(w0, w1); break;
                case 0x04u: load_dmem_from_dram(s_in_buf, aud_seg_to_phys(w1), s_count); break;
                case 0x05u: cmd_resample(w0, w1, false); break;
                case 0x06u: save_dmem_to_dram(s_out_buf, aud_seg_to_phys(w1), s_count); break;
                case 0x07u: s_aud_seg[(w1 >> 24) & 0xFu] = w1 & 0xFFFFFFu; break;
                case 0x08u:
                    if ((w0 >> 16) & A_AUX) { s_aux_a = w0 & 0xFFFFu; s_aux_c = w1 >> 16; s_aux_e = w1 & 0xFFFFu; }
                    else { s_in_buf = w0 & 0xFFFFu; s_out_buf = w1 >> 16; s_count = w1 & 0xFFFFu; }
                    break;
                case 0x09u: cmd_set_vol_abi1(w0, w1); break;
                case 0x0Au: cmd_dmem_move(w0, w1); break;
                case 0x0Bu: cmd_load_adpcm(w0, w1, false); break;
                case 0x0Cu:
                    if (s_count >= 2u) mix_buffers_core(w1 >> 16, w1 & 0xFFFFu, s_count >> 1, (int16_t)(w0 & 0xFFFFu));
                    break;
                case 0x0Du: interleave_core(s_out_buf, w1 >> 16, w1 & 0xFFFFu, s_count >> 1); break;
                case 0x0Eu: cmd_polef_abi1(w0, w1); break;
                case 0x0Fu: s_loop_val = aud_seg_to_phys(w1); break;
                default:
                    dbg_trap_once(DBG_CAT_AUD, (g_n64.aud_abi << 8) | cmd, w0, w1, "Unimpl Audio Cmd");
                    break;
            }
        }
    }
}

void audio_hle_save_state(FILE* fp) {
    fwrite(s_aud_buf, sizeof(s_aud_buf), 1, fp);
    fwrite(s_aud_seg, sizeof(s_aud_seg), 1, fp);
    fwrite(s_adpcm_table, sizeof(s_adpcm_table), 1, fp);
    fwrite(&s_in_buf, sizeof(s_in_buf), 1, fp);
    fwrite(&s_out_buf, sizeof(s_out_buf), 1, fp);
    fwrite(&s_count, sizeof(s_count), 1, fp);
    fwrite(&s_aux_a, sizeof(s_aux_a), 1, fp);
    fwrite(&s_aux_c, sizeof(s_aux_c), 1, fp);
    fwrite(&s_aux_e, sizeof(s_aux_e), 1, fp);
    fwrite(&s_loop_val, sizeof(s_loop_val), 1, fp);
    fwrite(s_vol, sizeof(s_vol), 1, fp);
    fwrite(s_target, sizeof(s_target), 1, fp);
    fwrite(s_rate, sizeof(s_rate), 1, fp);
    fwrite(&s_dry, sizeof(s_dry), 1, fp);
    fwrite(&s_wet, sizeof(s_wet), 1, fp);
    fwrite(&s_vol_dirty_mask, sizeof(s_vol_dirty_mask), 1, fp);
    fwrite(&s_nead_vol_l, sizeof(s_nead_vol_l), 1, fp);
    fwrite(&s_nead_vol_r, sizeof(s_nead_vol_r), 1, fp);
    fwrite(&s_nead_vol_wet, sizeof(s_nead_vol_wet), 1, fp);
    fwrite(&s_nead_ramp_l, sizeof(s_nead_ramp_l), 1, fp);
    fwrite(&s_nead_ramp_r, sizeof(s_nead_ramp_r), 1, fp);
    fwrite(&s_nead_ramp_wet, sizeof(s_nead_ramp_wet), 1, fp);
    fwrite(&s_filter_count, sizeof(s_filter_count), 1, fp);
    fwrite(s_filter_lut, sizeof(s_filter_lut), 1, fp);
    fwrite(&s_filter_ready, sizeof(s_filter_ready), 1, fp);
}

bool audio_hle_load_state(FILE* fp) {
    init_resample_lut();
    bool ok = true;
    ok = ok && fread(s_aud_buf, sizeof(s_aud_buf), 1, fp) == 1;
    ok = ok && fread(s_aud_seg, sizeof(s_aud_seg), 1, fp) == 1;
    ok = ok && fread(s_adpcm_table, sizeof(s_adpcm_table), 1, fp) == 1;
    ok = ok && fread(&s_in_buf, sizeof(s_in_buf), 1, fp) == 1;
    ok = ok && fread(&s_out_buf, sizeof(s_out_buf), 1, fp) == 1;
    ok = ok && fread(&s_count, sizeof(s_count), 1, fp) == 1;
    ok = ok && fread(&s_aux_a, sizeof(s_aux_a), 1, fp) == 1;
    ok = ok && fread(&s_aux_c, sizeof(s_aux_c), 1, fp) == 1;
    ok = ok && fread(&s_aux_e, sizeof(s_aux_e), 1, fp) == 1;
    ok = ok && fread(&s_loop_val, sizeof(s_loop_val), 1, fp) == 1;
    ok = ok && fread(s_vol, sizeof(s_vol), 1, fp) == 1;
    ok = ok && fread(s_target, sizeof(s_target), 1, fp) == 1;
    ok = ok && fread(s_rate, sizeof(s_rate), 1, fp) == 1;
    ok = ok && fread(&s_dry, sizeof(s_dry), 1, fp) == 1;
    ok = ok && fread(&s_wet, sizeof(s_wet), 1, fp) == 1;
    ok = ok && fread(&s_vol_dirty_mask, sizeof(s_vol_dirty_mask), 1, fp) == 1;
    ok = ok && fread(&s_nead_vol_l, sizeof(s_nead_vol_l), 1, fp) == 1;
    ok = ok && fread(&s_nead_vol_r, sizeof(s_nead_vol_r), 1, fp) == 1;
    ok = ok && fread(&s_nead_vol_wet, sizeof(s_nead_vol_wet), 1, fp) == 1;
    ok = ok && fread(&s_nead_ramp_l, sizeof(s_nead_ramp_l), 1, fp) == 1;
    ok = ok && fread(&s_nead_ramp_r, sizeof(s_nead_ramp_r), 1, fp) == 1;
    ok = ok && fread(&s_nead_ramp_wet, sizeof(s_nead_ramp_wet), 1, fp) == 1;
    ok = ok && fread(&s_filter_count, sizeof(s_filter_count), 1, fp) == 1;
    ok = ok && fread(s_filter_lut, sizeof(s_filter_lut), 1, fp) == 1;
    ok = ok && fread(&s_filter_ready, sizeof(s_filter_ready), 1, fp) == 1;
    return ok;
}