#include "n64.h"
#include <math.h>

/* --- Strict-Aliasing 안전 비트 변환 --- */
static inline float u32_to_f32(uint32_t u) {
    float f;
    memcpy(&f, &u, sizeof(f));
    return f;
}

static inline uint32_t f32_to_u32(float f) {
    uint32_t u;
    memcpy(&u, &f, sizeof(u));
    return u;
}

static inline double u64_to_f64(uint64_t u) {
    double d;
    memcpy(&d, &u, sizeof(d));
    return d;
}

static inline uint64_t f64_to_u64(double d) {
    uint64_t u;
    memcpy(&u, &d, sizeof(u));
    return u;
}

void fpu_reset(void) {
    memset(g_n64.fpr_hi, 0, sizeof(g_n64.fpr_hi));
    memset(g_n64.fpr_lo, 0, sizeof(g_n64.fpr_lo));
    g_n64.fcr0  = 0x00000B00u; /* VR4300 */
    g_n64.fcr31 = 0u;
}

/* --- FR=0 / FR=1 대응 64비트 FPR 접근자 --- */
static inline uint64_t fpu_read_l(uint32_t reg) {
    if (g_n64.cp0[12] & 0x04000000u) {
        return ((uint64_t)g_n64.fpr_hi[reg] << 32) | (uint64_t)g_n64.fpr_lo[reg];
    } else {
        reg &= 0x1Eu;
        return ((uint64_t)g_n64.fpr_lo[reg | 1u] << 32) | (uint64_t)g_n64.fpr_lo[reg];
    }
}

static inline void fpu_write_l(uint32_t reg, uint64_t val) {
    uint32_t hi = (uint32_t)(val >> 32);
    uint32_t lo = (uint32_t)(val & 0xFFFFFFFFu);
    if (g_n64.cp0[12] & 0x04000000u) {
        g_n64.fpr_hi[reg] = hi;
        g_n64.fpr_lo[reg] = lo;
    } else {
        reg &= 0x1Eu;
        g_n64.fpr_lo[reg]      = lo;
        g_n64.fpr_lo[reg | 1u] = hi;
    }
}

static inline float fpu_read_s(uint32_t reg) {
    return u32_to_f32(g_n64.fpr_lo[reg]);
}

static inline void fpu_write_s(uint32_t reg, float v) {
    g_n64.fpr_lo[reg] = f32_to_u32(v);
}

static inline double fpu_read_d(uint32_t reg) {
    return u64_to_f64(fpu_read_l(reg));
}

static inline void fpu_write_d(uint32_t reg, double v) {
    fpu_write_l(reg, f64_to_u64(v));
}

void fpu_ldc1(uint32_t ft, uint32_t addr) {
    fpu_write_l(ft, mem_read_u64(addr));
}

void fpu_sdc1(uint32_t ft, uint32_t addr) {
    mem_write_u64(addr, fpu_read_l(ft));
}

/* --- 오버플로/NaN 안전 실수 -> 32/64비트 정수 변환 --- */
static double apply_round_mode(double d, uint32_t mode) {
    switch (mode & 3u) {
        case 0: return nearbyint(d); /* RN: Round to Nearest */
        case 1: return trunc(d);     /* RZ: Truncate */
        case 2: return ceil(d);      /* RP: Ceil */
        case 3: return floor(d);     /* RM: Floor */
        default: return d;
    }
}

static int32_t safe_float_to_i32(double d, uint32_t mode) {
    if (isnan(d)) return INT32_MAX;
    if (d >= 2147483647.0)  return INT32_MAX;
    if (d <= -2147483648.0) return INT32_MIN;
    d = apply_round_mode(d, mode);
    if (d >= 2147483647.0)  return INT32_MAX;
    if (d <= -2147483648.0) return INT32_MIN;
    return (int32_t)d;
}

static int64_t safe_float_to_i64(double d, uint32_t mode) {
    if (isnan(d)) return INT64_MAX;
    if (d >= 9223372036854775808.0)  return INT64_MAX;
    if (d <= -9223372036854775808.0) return INT64_MIN;
    if (fabs(d) < 4503599627370496.0) {
        d = apply_round_mode(d, mode);
    }
    if (d >= 9223372036854775808.0)  return INT64_MAX;
    if (d <= -9223372036854775808.0) return INT64_MIN;
    return (int64_t)d;
}

/* --- Double (FMT = 17) 연산 --- */
static void exec_fpu_double(uint32_t fs, uint32_t ft, uint32_t fd, uint32_t fn) {
    uint64_t bits_a = fpu_read_l(fs);

    switch (fn) {
        case 5: fpu_write_l(fd, bits_a & 0x7FFFFFFFFFFFFFFFULL); return; /* ABS.D */
        case 6: fpu_write_l(fd, bits_a); return;                         /* MOV.D */
        case 7: fpu_write_l(fd, bits_a ^ 0x8000000000000000ULL); return; /* NEG.D */
    }

    double da = u64_to_f64(bits_a);

    if (fn >= 48u && fn <= 63u) { /* C.cond.D */
        double db = fpu_read_d(ft);
        bool res = false;
        if (isnan(da) || isnan(db)) {
            res = (fn & 1u) != 0;
        } else {
            if ((fn & 2u) && (da == db)) res = true;
            if ((fn & 4u) && (da <  db)) res = true;
        }
        if (res) g_n64.fcr31 |=  0x00800000u;
        else     g_n64.fcr31 &= ~0x00800000u;
        return;
    }

    switch (fn) {
        case 0:  fpu_write_d(fd, da + fpu_read_d(ft)); break; /* ADD.D */
        case 1:  fpu_write_d(fd, da - fpu_read_d(ft)); break; /* SUB.D */
        case 2:  fpu_write_d(fd, da * fpu_read_d(ft)); break; /* MUL.D */
        case 3:  fpu_write_d(fd, da / fpu_read_d(ft)); break; /* DIV.D */
        case 4:  fpu_write_d(fd, sqrt(da)); break;            /* SQRT.D */
        case 8:  fpu_write_l(fd, (uint64_t)safe_float_to_i64(da, 0u)); break; /* ROUND.L.D */
        case 9:  fpu_write_l(fd, (uint64_t)safe_float_to_i64(da, 1u)); break; /* TRUNC.L.D */
        case 10: fpu_write_l(fd, (uint64_t)safe_float_to_i64(da, 2u)); break; /* CEIL.L.D */
        case 11: fpu_write_l(fd, (uint64_t)safe_float_to_i64(da, 3u)); break; /* FLOOR.L.D */
        case 12: g_n64.fpr_lo[fd] = (uint32_t)safe_float_to_i32(da, 0u); break; /* ROUND.W.D */
        case 13: g_n64.fpr_lo[fd] = (uint32_t)safe_float_to_i32(da, 1u); break; /* TRUNC.W.D */
        case 14: g_n64.fpr_lo[fd] = (uint32_t)safe_float_to_i32(da, 2u); break; /* CEIL.W.D */
        case 15: g_n64.fpr_lo[fd] = (uint32_t)safe_float_to_i32(da, 3u); break; /* FLOOR.W.D */
        case 32: fpu_write_s(fd, (float)da); break;                             /* CVT.S.D */
        case 36: g_n64.fpr_lo[fd] = (uint32_t)safe_float_to_i32(da, g_n64.fcr31 & 3u); break; /* CVT.W.D */
        case 37: fpu_write_l(fd, (uint64_t)safe_float_to_i64(da, g_n64.fcr31 & 3u)); break;   /* CVT.L.D */
    }
}

/* --- COP1 메인 디코더 (opcode = 0x11) --- */
void cop1_execute(uint32_t inst) {
    uint32_t fmt = (inst >> 21) & 0x1Fu;
    uint32_t ft  = (inst >> 16) & 0x1Fu;
    uint32_t fs  = (inst >> 11) & 0x1Fu;
    uint32_t fd  = (inst >>  6) & 0x1Fu;
    uint32_t fn  = inst & 0x3Fu;

    switch (fmt) {
        case 16: { /* Single (S) */
            uint32_t ba = g_n64.fpr_lo[fs];
            switch (fn) {
                case 0: fpu_write_s(fd, u32_to_f32(ba) + fpu_read_s(ft)); break; /* ADD.S */
                case 1: fpu_write_s(fd, u32_to_f32(ba) - fpu_read_s(ft)); break; /* SUB.S */
                case 2: fpu_write_s(fd, u32_to_f32(ba) * fpu_read_s(ft)); break; /* MUL.S */
                case 3: fpu_write_s(fd, u32_to_f32(ba) / fpu_read_s(ft)); break; /* DIV.S */
                case 4: fpu_write_s(fd, sqrtf(u32_to_f32(ba))); break;           /* SQRT.S */
                case 5: g_n64.fpr_lo[fd] = ba & 0x7FFFFFFFu; break;              /* ABS.S */
                case 6: g_n64.fpr_lo[fd] = ba; break;                            /* MOV.S */
                case 7: g_n64.fpr_lo[fd] = ba ^ 0x80000000u; break;              /* NEG.S */

                case 8:  case 9:  case 10: case 11: case 37: { /* -> Int64 */
                    uint32_t rm = (fn == 37u) ? (g_n64.fcr31 & 3u) : (fn - 8u);
                    fpu_write_l(fd, (uint64_t)safe_float_to_i64((double)u32_to_f32(ba), rm));
                    break;
                }
                case 12: case 13: case 14: case 15: case 36: { /* -> Int32 */
                    uint32_t rm = (fn == 36u) ? (g_n64.fcr31 & 3u) : (fn - 12u);
                    g_n64.fpr_lo[fd] = (uint32_t)safe_float_to_i32((double)u32_to_f32(ba), rm);
                    break;
                }
                case 33: /* CVT.D.S */
                    fpu_write_d(fd, (double)u32_to_f32(ba));
                    break;
                default:
                    if (fn >= 48u && fn <= 63u) { /* C.cond.S */
                        float fa = u32_to_f32(ba);
                        float fb = fpu_read_s(ft);
                        bool res = false;
                        if (isnan(fa) || isnan(fb)) {
                            res = (fn & 1u) != 0;
                        } else {
                            if ((fn & 2u) && (fa == fb)) res = true;
                            if ((fn & 4u) && (fa <  fb)) res = true;
                        }
                        if (res) g_n64.fcr31 |=  0x00800000u;
                        else     g_n64.fcr31 &= ~0x00800000u;
                    }
                    break;
            }
            break;
        }

        case 8: { /* BC1 */
            bool tf        = (ft & 1u) != 0;
            bool is_likely = (ft & 2u) != 0;
            bool cond_true = (((g_n64.fcr31 & 0x00800000u) != 0) == tf);
            int32_t simm   = (int16_t)(inst & 0xFFFFu);
            cpu_do_branch(cond_true, is_likely, g_n64.pc + (uint32_t)(simm * 4));
            break;
        }

        case 0: cpu_set_gpr32(ft, g_n64.fpr_lo[fs]); break;                       /* MFC1 */
        case 1: cpu_set_gpr64(ft, fpu_read_l(fs)); break;                         /* DMFC1 */
        case 2:                                                                   /* CFC1 */
            if (fs == 0u)       cpu_set_gpr32(ft, g_n64.fcr0);
            else if (fs == 31u) cpu_set_gpr32(ft, g_n64.fcr31);
            break;
        case 4: g_n64.fpr_lo[fs] = (uint32_t)g_n64.gpr[ft]; break;                /* MTC1 */
        case 5: fpu_write_l(fs, g_n64.gpr[ft]); break;                            /* DMTC1 */
        case 6: if (fs == 31u) g_n64.fcr31 = (uint32_t)g_n64.gpr[ft] & 0x0183FFFFu; break; /* CTC1 */

        case 17: exec_fpu_double(fs, ft, fd, fn); break;                          /* Double (D) */

        case 20: /* Word (W) */
            if (fn == 32u)      fpu_write_s(fd, (float)(int32_t)g_n64.fpr_lo[fs]);  /* CVT.S.W */
            else if (fn == 33u) fpu_write_d(fd, (double)(int32_t)g_n64.fpr_lo[fs]); /* CVT.D.W */
            break;

        case 21: { /* Long (L) */
            int64_t lv = (int64_t)fpu_read_l(fs);
            if (fn == 32u)      fpu_write_s(fd, (float)lv);  /* CVT.S.L */
            else if (fn == 33u) fpu_write_d(fd, (double)lv); /* CVT.D.L */
            break;
        }
    }
}