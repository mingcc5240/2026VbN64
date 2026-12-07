#include "n64.h"

/* --- 이식성 64x64 -> 128비트 곱셈 (MSVC x86/x64 모두 C99 순수 호환) --- */
static void mul_u64_to_128(uint64_t a, uint64_t b, uint64_t *hi_out, uint64_t *lo_out) {
    uint64_t a_lo = (uint32_t)a, a_hi = a >> 32;
    uint64_t b_lo = (uint32_t)b, b_hi = b >> 32;

    uint64_t p0 = a_lo * b_lo;
    uint64_t p1 = a_lo * b_hi;
    uint64_t p2 = a_hi * b_lo;
    uint64_t p3 = a_hi * b_hi;

    uint64_t mid = (p0 >> 32) + (p1 & 0xFFFFFFFFULL) + (p2 & 0xFFFFFFFFULL);
    *lo_out = (p0 & 0xFFFFFFFFULL) | (mid << 32);
    *hi_out = p3 + (p1 >> 32) + (p2 >> 32) + (mid >> 32);
}

static void mul_s64_to_128(int64_t a, int64_t b, uint64_t *hi_out, uint64_t *lo_out) {
    bool neg = ((a < 0) != (b < 0));
    uint64_t ua = (a < 0) ? (uint64_t)(-(a + 1)) + 1ULL : (uint64_t)a;
    uint64_t ub = (b < 0) ? (uint64_t)(-(b + 1)) + 1ULL : (uint64_t)b;
    uint64_t hi, lo;
    mul_u64_to_128(ua, ub, &hi, &lo);
    if (neg) {
        lo = ~lo + 1ULL;
        hi = ~hi + (lo == 0 ? 1ULL : 0ULL);
    }
    *hi_out = hi;
    *lo_out = lo;
}

static void update_tlb_active_flag(void) {
    for (int i = 0; i < 32; i++) {
        if ((g_n64.tlb[i].entry_lo0 & 2u) || (g_n64.tlb[i].entry_lo1 & 2u)) {
            g_n64.tlb_has_entries = true;
            return;
        }
    }
    g_n64.tlb_has_entries = false;
}

void cpu_reset(void) {
    memcpy(g_n64.gpr, g_n64.boot_gpr, sizeof(g_n64.gpr));
    memcpy(g_n64.cp0, g_n64.boot_cp0, sizeof(g_n64.cp0));
    memset(g_n64.tlb, 0, sizeof(g_n64.tlb));

    g_n64.gpr[0] = 0;
    g_n64.hi = 0;
    g_n64.lo = 0;

    g_n64.pc              = g_n64.boot_pc;
    g_n64.next_pc         = g_n64.pc + 4u;
    g_n64.next_delay_slot = false;
    g_n64.ll_bit          = 0;
    g_n64.tlb_has_entries = false;
    g_n64.last_tlb        = 0;

    /* 웨이브레이스 64(NWR) = +3, 그 외 표준 = +2 */
    g_n64.cpu_count_step = (strncmp(g_n64.rom_info.game_id, "NWR", 3) == 0) ? 3u : 2u;

    g_n64.total_insts      = 0;
    g_n64.exception_count  = 0;
    g_n64.unknown_op_count = 0;
    g_n64.bp_hit           = false;
    g_n64.bp_skip_first    = false;
    g_n64.unk_log_count    = 0;
    memset(g_n64.unk_log_pc,   0, sizeof(g_n64.unk_log_pc));
    memset(g_n64.unk_log_inst, 0, sizeof(g_n64.unk_log_inst));

    fpu_reset();
}

void cpu_set_gpr32(uint32_t reg, uint32_t val) {
    if (reg != 0) g_n64.gpr[reg] = (uint64_t)(int64_t)(int32_t)val;
}

void cpu_set_gpr64(uint32_t reg, uint64_t val) {
    if (reg != 0) g_n64.gpr[reg] = val;
}

void cpu_do_branch(bool taken, bool is_likely, uint32_t target) {
    if (taken) {
        g_n64.next_pc = target;
        g_n64.next_delay_slot = true;
    } else if (is_likely) {
        g_n64.pc = g_n64.next_pc;
        g_n64.next_pc = g_n64.pc + 4u;
        g_n64.next_delay_slot = false;
    } else {
        g_n64.next_delay_slot = true;
    }
}

void cpu_raise_exception(uint32_t exc_code, uint32_t cur_pc, bool in_delay_slot, uint32_t cop_err) {
    if ((g_n64.cp0[12] & 0x2u) == 0) {
        if (in_delay_slot) {
            g_n64.cp0[14] = cur_pc - 4u;
            g_n64.cp0[13] |= 0x80000000u;
        } else {
            g_n64.cp0[14] = cur_pc;
            g_n64.cp0[13] &= 0x7FFFFFFFu;
        }
    }

    g_n64.cp0[13] = (g_n64.cp0[13] & 0xCF00FF83u) |
                    ((exc_code & 0x1Fu) << 2) |
                    ((cop_err & 3u) << 28);
    g_n64.cp0[12] |= 0x2u;

    uint32_t vec = (g_n64.cp0[12] & 0x00400000u) ? 0xBFC00380u : 0x80000180u;
    g_n64.pc = vec;
    g_n64.next_pc = vec + 4u;
    g_n64.next_delay_slot = false;
    g_n64.exception_count++;

    if (g_dbg_trace_active) dbg_trace_line("EXC code=%u epc=0x%08X cause=0x%08X", exc_code, cur_pc, g_n64.cp0[13]);
}

void cpu_check_interrupts(void) {
    if (mi_has_pending_interrupt()) g_n64.cp0[13] |=  0x0400u;
    else                            g_n64.cp0[13] &= ~0x0400u;

    if (g_n64.next_delay_slot) return;
    if ((g_n64.cp0[12] & 0x7u) != 1u) return;
    if (g_n64.cp0[12] & g_n64.cp0[13] & 0xFF00u) {
        cpu_raise_exception(0u, g_n64.pc, false, 0u);
    }
}

/* --- 비정렬 로드/스토어 (Big-Endian) --- */
static void exec_lwl(uint32_t rt, uint32_t addr) {
    uint32_t w = mem_read_u32(addr & ~3u);
    uint32_t cur = (uint32_t)g_n64.gpr[rt];
    uint32_t res = w;
    switch (addr & 3u) {
        case 0: res = w; break;
        case 1: res = (w <<  8) | (cur & 0x000000FFu); break;
        case 2: res = (w << 16) | (cur & 0x0000FFFFu); break;
        case 3: res = (w << 24) | (cur & 0x00FFFFFFu); break;
    }
    cpu_set_gpr32(rt, res);
}

static void exec_lwr(uint32_t rt, uint32_t addr) {
    uint32_t w = mem_read_u32(addr & ~3u);
    uint32_t cur = (uint32_t)g_n64.gpr[rt];
    uint32_t res = w;
    switch (addr & 3u) {
        case 0: res = (cur & 0xFFFFFF00u) | (w >> 24); break;
        case 1: res = (cur & 0xFFFF0000u) | (w >> 16); break;
        case 2: res = (cur & 0xFF000000u) | (w >>  8); break;
        case 3: res = w; break;
    }
    cpu_set_gpr32(rt, res);
}

static void exec_swl(uint32_t rt, uint32_t addr) {
    uint32_t aligned = addr & ~3u;
    uint32_t w = mem_read_u32(aligned);
    uint32_t v = (uint32_t)g_n64.gpr[rt];
    uint32_t res = v;
    switch (addr & 3u) {
        case 0: res = v; break;
        case 1: res = (w & 0xFF000000u) | (v >>  8); break;
        case 2: res = (w & 0xFFFF0000u) | (v >> 16); break;
        case 3: res = (w & 0xFFFFFF00u) | (v >> 24); break;
    }
    mem_write_u32(aligned, res);
}

static void exec_swr(uint32_t rt, uint32_t addr) {
    uint32_t aligned = addr & ~3u;
    uint32_t w = mem_read_u32(aligned);
    uint32_t v = (uint32_t)g_n64.gpr[rt];
    uint32_t res = v;
    switch (addr & 3u) {
        case 0: res = (v << 24) | (w & 0x00FFFFFFu); break;
        case 1: res = (v << 16) | (w & 0x0000FFFFu); break;
        case 2: res = (v <<  8) | (w & 0x000000FFu); break;
        case 3: res = v; break;
    }
    mem_write_u32(aligned, res);
}

static void exec_ldl(uint32_t rt, uint32_t addr) {
    uint32_t off   = addr & 7u;
    uint64_t mem   = mem_read_u64(addr & ~7u);
    uint32_t shift = off * 8u;
    uint64_t mask  = (shift == 0) ? 0ULL : ((1ULL << shift) - 1ULL);
    cpu_set_gpr64(rt, (g_n64.gpr[rt] & mask) | (mem << shift));
}

static void exec_ldr(uint32_t rt, uint32_t addr) {
    uint32_t off   = addr & 7u;
    uint64_t mem   = mem_read_u64(addr & ~7u);
    uint32_t shift = (7u - off) * 8u;
    uint64_t mask  = (shift == 0) ? 0ULL : (~0ULL << (64u - shift));
    cpu_set_gpr64(rt, (g_n64.gpr[rt] & mask) | (mem >> shift));
}

static void exec_sdl(uint32_t rt, uint32_t addr) {
    uint32_t aligned = addr & ~7u;
    uint32_t off     = addr & 7u;
    uint32_t shift   = off * 8u;
    uint64_t cur     = mem_read_u64(aligned);
    uint64_t mask    = (shift == 0) ? 0ULL : (~0ULL << (64u - shift));
    mem_write_u64(aligned, (cur & mask) | (g_n64.gpr[rt] >> shift));
}

static void exec_sdr(uint32_t rt, uint32_t addr) {
    uint32_t aligned = addr & ~7u;
    uint32_t off     = addr & 7u;
    uint32_t shift   = (7u - off) * 8u;
    uint64_t cur     = mem_read_u64(aligned);
    uint64_t mask    = (shift == 0) ? 0ULL : ((1ULL << shift) - 1ULL);
    mem_write_u64(aligned, (cur & mask) | (g_n64.gpr[rt] << shift));
}

/* --- COP0 명령어 --- */
static void exec_cop0(uint32_t inst, uint32_t rs, uint32_t rt) {
    uint32_t rd = (inst >> 11) & 0x1Fu;
    uint32_t fn = inst & 0x3Fu;

    switch (rs) {
        case 0: case 1: /* MFC0, DMFC0 */
            if (rd == 1u) {
                if (g_n64.cp0[1] <= (g_n64.cp0[6] & 31u)) g_n64.cp0[1] = 31u;
                else g_n64.cp0[1]--;
            }
            cpu_set_gpr32(rt, g_n64.cp0[rd]);
            break;

        case 4: case 5: /* MTC0, DMTC0 */
            switch (rd) {
                case 1: case 15: break; /* Random, PRId (읽기 전용) */
                case 6:  g_n64.cp0[6] = (uint32_t)g_n64.gpr[rt] & 31u; g_n64.cp0[1] = 31u; break;
                case 11: g_n64.cp0[11] = (uint32_t)g_n64.gpr[rt]; g_n64.cp0[13] &= ~0x8000u; break;
                case 13: g_n64.cp0[13] = (g_n64.cp0[13] & ~0x0300u) | ((uint32_t)g_n64.gpr[rt] & 0x0300u); break;
                default: g_n64.cp0[rd] = (uint32_t)g_n64.gpr[rt]; break;
            }
            break;

        case 16: /* CO (TLB / ERET) */
            switch (fn) {
                case 1: { /* TLBR */
                    uint32_t idx = g_n64.cp0[0] & 31u;
                    g_n64.cp0[5]  = g_n64.tlb[idx].page_mask;
                    g_n64.cp0[10] = g_n64.tlb[idx].entry_hi;
                    g_n64.cp0[2]  = g_n64.tlb[idx].entry_lo0;
                    g_n64.cp0[3]  = g_n64.tlb[idx].entry_lo1;
                    break;
                }
                case 2: { /* TLBWI */
                    uint32_t idx = g_n64.cp0[0] & 31u;
                    g_n64.tlb[idx].page_mask = g_n64.cp0[5];
                    g_n64.tlb[idx].entry_hi  = g_n64.cp0[10];
                    g_n64.tlb[idx].entry_lo0 = g_n64.cp0[2];
                    g_n64.tlb[idx].entry_lo1 = g_n64.cp0[3];
                    update_tlb_active_flag();
                    break;
                }
                case 6: { /* TLBWR */
                    uint32_t idx = g_n64.cp0[1] & 31u;
                    g_n64.tlb[idx].page_mask = g_n64.cp0[5];
                    g_n64.tlb[idx].entry_hi  = g_n64.cp0[10];
                    g_n64.tlb[idx].entry_lo0 = g_n64.cp0[2];
                    g_n64.tlb[idx].entry_lo1 = g_n64.cp0[3];
                    update_tlb_active_flag();
                    break;
                }
                case 8: { /* TLBP */
                    g_n64.cp0[0] = 0x80000000u;
                    uint32_t casid = g_n64.cp0[10] & 0xFFu;
                    for (uint32_t t = 0; t < 32u; t++) {
                        uint32_t pmask = (g_n64.tlb[t].page_mask & 0x01FFE000u) | 0x1FFFu;
                        uint32_t vmask = ~pmask;
                        if ((g_n64.cp0[10] & vmask) == (g_n64.tlb[t].entry_hi & vmask)) {
                            bool tglob = ((g_n64.tlb[t].entry_lo0 & 1u) != 0) &&
                                         ((g_n64.tlb[t].entry_lo1 & 1u) != 0);
                            if (tglob || ((g_n64.tlb[t].entry_hi & 0xFFu) == casid)) {
                                g_n64.cp0[0] = t;
                                break;
                            }
                        }
                    }
                    break;
                }
                case 24: /* ERET */
                    if (g_n64.cp0[12] & 0x4u) {
                        g_n64.pc = g_n64.cp0[30];
                        g_n64.cp0[12] &= ~0x4u;
                    } else {
                        g_n64.pc = g_n64.cp0[14];
                        g_n64.cp0[12] &= ~0x2u;
                    }
                    g_n64.next_pc = g_n64.pc + 4u;
                    g_n64.next_delay_slot = false;
                    g_n64.ll_bit = 0;
                    break;
            }
            break;
    }
}

/* =============================================================================
 * 고속 슬라이스 실행 루프 (VR4300 MIPS III 인터프리터)
 * ============================================================================= */
void cpu_run_slice(uint32_t inst_count) {
    const uint32_t step = g_n64.cpu_count_step;

    for (uint32_t k = 0; k < inst_count; k++) {
        /* -1. PC 브레이크포인트 */
        if (g_n64.bp_enabled) {
            if (g_n64.pc == g_n64.bp_addr) {
                if (g_n64.bp_skip_first) {
                    g_n64.bp_skip_first = false;
                } else {
                    g_n64.bp_hit = true;
                    return;
                }
            } else {
                g_n64.bp_skip_first = false;
            }
        }

        /* 0. 32명령어마다 유휴 루프(BEQ $0,$0,-1 / J self + NOP) 고속 스킵 */
        if (!g_n64.bp_enabled && ((k & 31u) == 0u) && !g_n64.next_delay_slot) {
            if ((g_n64.cp0[12] & g_n64.cp0[13] & 0xFF00u) == 0u &&
                (g_n64.pc & 0xC0000000u) == 0x80000000u) {
                uint32_t phys = g_n64.pc & 0x1FFFFFFFu;
                if (phys + 7u < RDRAM_ALLOC_SIZE && read_be32(g_n64.rdram, phys + 4u) == 0u) {
                    uint32_t w = read_be32(g_n64.rdram, phys);
                    bool idle = (w == 0x1000FFFFu) ||
                                (((w & 0xFC000000u) == 0x08000000u) &&
                                 (((g_n64.pc & 0xF0000000u) | ((w & 0x03FFFFFFu) << 2)) == g_n64.pc));
                    if (idle) {
                        uint32_t rem = inst_count - k;
                        uint32_t cdiff = g_n64.cp0[11] - g_n64.cp0[9];
                        uint64_t cdiff64 = (cdiff == 0u) ? 0x100000000ULL : (uint64_t)cdiff;
                        if ((uint64_t)rem * (uint64_t)step < cdiff64) {
                            g_n64.cp0[9] += rem * step;
                            g_n64.total_insts += rem;
                            return;
                        } else if (cdiff64 > (uint64_t)(step * 2u)) {
                            uint32_t skip = (uint32_t)((cdiff64 - step) / step);
                            if (skip > 0u && skip < rem) {
                                g_n64.cp0[9] += skip * step;
                                g_n64.total_insts += skip;
                                k += skip - 1u;
                                continue;
                            }
                        }
                    }
                }
            }
        }

        /* 1. 인터럽트 체크 */
        if ((g_n64.cp0[12] & 0x7u) == 1u && !g_n64.next_delay_slot) {
            if (g_n64.cp0[12] & g_n64.cp0[13] & 0xFF00u) {
                cpu_raise_exception(0u, g_n64.pc, false, 0u);
            }
        }

        /* 2. 명령어 인출 (KSEG0/1 RDRAM 인라인) */
        uint32_t cur_pc = g_n64.pc;
        dbg_record_pc(cur_pc);
        bool cur_delay  = g_n64.next_delay_slot;
        uint32_t inst;
        if ((cur_pc & 0xC0000000u) == 0x80000000u) {
            uint32_t phys = cur_pc & 0x1FFFFFFFu;
            inst = (phys + 3u < RDRAM_ALLOC_SIZE) ? read_be32(g_n64.rdram, phys) : mem_read_u32(cur_pc);
        } else {
            inst = mem_read_u32(cur_pc);
        }

        /* 3. PC / COP0 Count 갱신 및 Compare 정밀 판정 */
        g_n64.pc = g_n64.next_pc;
        g_n64.next_pc += 4u;
        g_n64.next_delay_slot = false;
        g_n64.total_insts++;

        uint32_t old_count = g_n64.cp0[9];
        g_n64.cp0[9] = old_count + step;
        uint32_t cmp_diff = g_n64.cp0[11] - old_count;
        if (cmp_diff >= 1u && cmp_diff <= step) {
            g_n64.cp0[13] |= 0x8000u;
        }

        /* 4. NOP 고속 스킵 */
        if (inst == 0u) continue;

        uint32_t op    = inst >> 26;
        uint32_t rs    = (inst >> 21) & 0x1Fu;
        uint32_t rt    = (inst >> 16) & 0x1Fu;
        uint32_t imm16 = inst & 0xFFFFu;
        int32_t  simm  = (int16_t)imm16;

        switch (op) {
            case 0: { /* SPECIAL */
                uint32_t rd = (inst >> 11) & 0x1Fu;
                uint32_t sa = (inst >>  6) & 0x1Fu;
                uint32_t fn = inst & 0x3Fu;
                switch (fn) {
                    case 0:  cpu_set_gpr32(rd, (uint32_t)g_n64.gpr[rt] << sa); break;                      /* SLL */
                    case 2:  cpu_set_gpr32(rd, (uint32_t)g_n64.gpr[rt] >> sa); break;                      /* SRL */
                    case 3:  cpu_set_gpr32(rd, (uint32_t)((int32_t)g_n64.gpr[rt] >> sa)); break;           /* SRA */
                    case 4:  cpu_set_gpr32(rd, (uint32_t)g_n64.gpr[rt] << (g_n64.gpr[rs] & 31u)); break;   /* SLLV */
                    case 6:  cpu_set_gpr32(rd, (uint32_t)g_n64.gpr[rt] >> (g_n64.gpr[rs] & 31u)); break;   /* SRLV */
                    case 7:  cpu_set_gpr32(rd, (uint32_t)((int32_t)g_n64.gpr[rt] >> (g_n64.gpr[rs] & 31u))); break; /* SRAV */
                    case 8:  g_n64.next_pc = (uint32_t)g_n64.gpr[rs]; g_n64.next_delay_slot = true; break; /* JR */
                    case 9: { /* JALR */
                        uint32_t target = (uint32_t)g_n64.gpr[rs];
                        cpu_set_gpr32(rd, g_n64.pc + 4u);
                        g_n64.next_pc = target;
                        g_n64.next_delay_slot = true;
                        break;
                    }
                    case 12: cpu_raise_exception(8u, cur_pc, cur_delay, 0u); break;                        /* SYSCALL */
                    case 13: cpu_raise_exception(9u, cur_pc, cur_delay, 0u); break;                        /* BREAK */
                    case 15: break;                                                                        /* SYNC */
                    case 16: cpu_set_gpr64(rd, g_n64.hi); break;                                           /* MFHI */
                    case 17: g_n64.hi = g_n64.gpr[rs]; break;                                              /* MTHI */
                    case 18: cpu_set_gpr64(rd, g_n64.lo); break;                                           /* MFLO */
                    case 19: g_n64.lo = g_n64.gpr[rs]; break;                                              /* MTLO */
                    case 20: cpu_set_gpr64(rd, g_n64.gpr[rt] << (g_n64.gpr[rs] & 63u)); break;             /* DSLLV */
                    case 22: cpu_set_gpr64(rd, g_n64.gpr[rt] >> (g_n64.gpr[rs] & 63u)); break;             /* DSRLV */
                    case 23: cpu_set_gpr64(rd, (uint64_t)((int64_t)g_n64.gpr[rt] >> (g_n64.gpr[rs] & 63u))); break; /* DSRAV */
                    case 24: { /* MULT */
                        int64_t p = (int64_t)(int32_t)g_n64.gpr[rs] * (int64_t)(int32_t)g_n64.gpr[rt];
                        g_n64.lo = (uint64_t)(int64_t)(int32_t)(p & 0xFFFFFFFFLL);
                        g_n64.hi = (uint64_t)(int64_t)(int32_t)(p >> 32);
                        break;
                    }
                    case 25: { /* MULTU */
                        uint64_t p = (uint64_t)(uint32_t)g_n64.gpr[rs] * (uint64_t)(uint32_t)g_n64.gpr[rt];
                        g_n64.lo = (uint64_t)(int64_t)(int32_t)(p & 0xFFFFFFFFULL);
                        g_n64.hi = (uint64_t)(int64_t)(int32_t)(p >> 32);
                        break;
                    }
                    case 26: { /* DIV */
                        int32_t a = (int32_t)g_n64.gpr[rs], b = (int32_t)g_n64.gpr[rt];
                        if (b != 0) {
                            if (a == INT32_MIN && b == -1) {
                                g_n64.lo = (uint64_t)(int64_t)INT32_MIN;
                                g_n64.hi = 0;
                            } else {
                                g_n64.lo = (uint64_t)(int64_t)(a / b);
                                g_n64.hi = (uint64_t)(int64_t)(a % b);
                            }
                        }
                        break;
                    }
                    case 27: { /* DIVU */
                        uint32_t a = (uint32_t)g_n64.gpr[rs], b = (uint32_t)g_n64.gpr[rt];
                        if (b != 0) {
                            g_n64.lo = (uint64_t)(int64_t)(int32_t)(a / b);
                            g_n64.hi = (uint64_t)(int64_t)(int32_t)(a % b);
                        }
                        break;
                    }
                    case 28: mul_s64_to_128((int64_t)g_n64.gpr[rs], (int64_t)g_n64.gpr[rt], &g_n64.hi, &g_n64.lo); break; /* DMULT */
                    case 29: mul_u64_to_128(g_n64.gpr[rs], g_n64.gpr[rt], &g_n64.hi, &g_n64.lo); break;                    /* DMULTU */
                    case 30: { /* DDIV */
                        int64_t a = (int64_t)g_n64.gpr[rs], b = (int64_t)g_n64.gpr[rt];
                        if (b != 0) {
                            if (a == INT64_MIN && b == -1) { g_n64.lo = (uint64_t)INT64_MIN; g_n64.hi = 0; }
                            else { g_n64.lo = (uint64_t)(a / b); g_n64.hi = (uint64_t)(a % b); }
                        }
                        break;
                    }
                    case 31: { /* DDIVU */
                        uint64_t a = g_n64.gpr[rs], b = g_n64.gpr[rt];
                        if (b != 0) { g_n64.lo = a / b; g_n64.hi = a % b; }
                        break;
                    }
                    case 32: case 33: cpu_set_gpr32(rd, (uint32_t)g_n64.gpr[rs] + (uint32_t)g_n64.gpr[rt]); break; /* ADD/ADDU */
                    case 34: case 35: cpu_set_gpr32(rd, (uint32_t)g_n64.gpr[rs] - (uint32_t)g_n64.gpr[rt]); break; /* SUB/SUBU */
                    case 36: cpu_set_gpr64(rd, g_n64.gpr[rs] & g_n64.gpr[rt]); break;                             /* AND */
                    case 37: cpu_set_gpr64(rd, g_n64.gpr[rs] | g_n64.gpr[rt]); break;                             /* OR */
                    case 38: cpu_set_gpr64(rd, g_n64.gpr[rs] ^ g_n64.gpr[rt]); break;                             /* XOR */
                    case 39: cpu_set_gpr64(rd, ~(g_n64.gpr[rs] | g_n64.gpr[rt])); break;                          /* NOR */
                    case 42: cpu_set_gpr64(rd, ((int64_t)g_n64.gpr[rs] < (int64_t)g_n64.gpr[rt]) ? 1ULL : 0ULL); break; /* SLT */
                    case 43: cpu_set_gpr64(rd, (g_n64.gpr[rs] < g_n64.gpr[rt]) ? 1ULL : 0ULL); break;             /* SLTU */
                    case 44: case 45: cpu_set_gpr64(rd, g_n64.gpr[rs] + g_n64.gpr[rt]); break;                    /* DADD/DADDU */
                    case 46: case 47: cpu_set_gpr64(rd, g_n64.gpr[rs] - g_n64.gpr[rt]); break;                    /* DSUB/DSUBU */
                    case 56: cpu_set_gpr64(rd, g_n64.gpr[rt] << sa); break;                                       /* DSLL */
                    case 58: cpu_set_gpr64(rd, g_n64.gpr[rt] >> sa); break;                                       /* DSRL */
                    case 59: cpu_set_gpr64(rd, (uint64_t)((int64_t)g_n64.gpr[rt] >> sa)); break;                  /* DSRA */
                    case 60: cpu_set_gpr64(rd, g_n64.gpr[rt] << (sa + 32u)); break;                               /* DSLL32 */
                    case 62: cpu_set_gpr64(rd, g_n64.gpr[rt] >> (sa + 32u)); break;                               /* DSRL32 */
                    case 63: cpu_set_gpr64(rd, (uint64_t)((int64_t)g_n64.gpr[rt] >> (sa + 32u))); break;          /* DSRA32 */
                    default: dbg_trap_once(DBG_CAT_CPU, (op << 26) | fn, cur_pc, inst, "Unimpl SPECIAL"); break;
                }
                break;
            }

            case 1: { /* REGIMM */
                uint32_t target = g_n64.pc + (uint32_t)(simm * 4);
                bool is_neg = ((int64_t)g_n64.gpr[rs] < 0);
                switch (rt) {
                    case 0:  cpu_do_branch(is_neg,  false, target); break; /* BLTZ */
                    case 1:  cpu_do_branch(!is_neg, false, target); break; /* BGEZ */
                    case 2:  cpu_do_branch(is_neg,  true,  target); break; /* BLTZL */
                    case 3:  cpu_do_branch(!is_neg, true,  target); break; /* BGEZL */
                    case 16: cpu_set_gpr32(31u, g_n64.pc + 4u); cpu_do_branch(is_neg,  false, target); break; /* BLTZAL */
                    case 17: cpu_set_gpr32(31u, g_n64.pc + 4u); cpu_do_branch(!is_neg, false, target); break; /* BGEZAL */
                    case 18: cpu_set_gpr32(31u, g_n64.pc + 4u); cpu_do_branch(is_neg,  true,  target); break; /* BLTZALL */
                    case 19: cpu_set_gpr32(31u, g_n64.pc + 4u); cpu_do_branch(!is_neg, true,  target); break; /* BGEZALL */
                    //default: dbg_trap_once(DBG_CAT_CPU, (op << 26) | fn, cur_pc, inst, "Unimpl SPECIAL"); break;
                }
                break;
            }

            case 2: /* J */
                g_n64.next_pc = (g_n64.pc & 0xF0000000u) | ((inst & 0x03FFFFFFu) << 2);
                g_n64.next_delay_slot = true;
                break;

            case 3: { /* JAL */
                uint32_t target = (g_n64.pc & 0xF0000000u) | ((inst & 0x03FFFFFFu) << 2);
                cpu_set_gpr32(31u, g_n64.pc + 4u);
                g_n64.next_pc = target;
                g_n64.next_delay_slot = true;
                break;
            }

            case 4:  cpu_do_branch(g_n64.gpr[rs] == g_n64.gpr[rt], false, g_n64.pc + (uint32_t)(simm * 4)); break; /* BEQ */
            case 5:  cpu_do_branch(g_n64.gpr[rs] != g_n64.gpr[rt], false, g_n64.pc + (uint32_t)(simm * 4)); break; /* BNE */
            case 6:  cpu_do_branch((int64_t)g_n64.gpr[rs] <= 0,    false, g_n64.pc + (uint32_t)(simm * 4)); break; /* BLEZ */
            case 7:  cpu_do_branch((int64_t)g_n64.gpr[rs] >  0,    false, g_n64.pc + (uint32_t)(simm * 4)); break; /* BGTZ */

            case 8: case 9: cpu_set_gpr32(rt, (uint32_t)g_n64.gpr[rs] + (uint32_t)simm); break;                    /* ADDI/ADDIU */
            case 10: cpu_set_gpr64(rt, ((int64_t)g_n64.gpr[rs] < (int64_t)simm) ? 1ULL : 0ULL); break;             /* SLTI */
            case 11: cpu_set_gpr64(rt, (g_n64.gpr[rs] < (uint64_t)(int64_t)simm) ? 1ULL : 0ULL); break;            /* SLTIU */
            case 12: cpu_set_gpr64(rt, g_n64.gpr[rs] & (uint64_t)imm16); break;                                    /* ANDI */
            case 13: cpu_set_gpr64(rt, g_n64.gpr[rs] | (uint64_t)imm16); break;                                    /* ORI */
            case 14: cpu_set_gpr64(rt, g_n64.gpr[rs] ^ (uint64_t)imm16); break;                                    /* XORI */
            case 15: cpu_set_gpr32(rt, imm16 << 16); break;                                                        /* LUI */

            case 16: exec_cop0(inst, rs, rt); break;                                                               /* COP0 */
            case 17:                                                                                               /* COP1 */
                if ((g_n64.cp0[12] & 0x20000000u) == 0u) cpu_raise_exception(11u, cur_pc, cur_delay, 1u);
                else cop1_execute(inst);
                break;

            case 20: cpu_do_branch(g_n64.gpr[rs] == g_n64.gpr[rt], true, g_n64.pc + (uint32_t)(simm * 4)); break;  /* BEQL */
            case 21: cpu_do_branch(g_n64.gpr[rs] != g_n64.gpr[rt], true, g_n64.pc + (uint32_t)(simm * 4)); break;  /* BNEL */
            case 22: cpu_do_branch((int64_t)g_n64.gpr[rs] <= 0,    true, g_n64.pc + (uint32_t)(simm * 4)); break;  /* BLEZL */
            case 23: cpu_do_branch((int64_t)g_n64.gpr[rs] >  0,    true, g_n64.pc + (uint32_t)(simm * 4)); break;  /* BGTZL */

            case 24: case 25: cpu_set_gpr64(rt, g_n64.gpr[rs] + (uint64_t)(int64_t)simm); break;                   /* DADDI/DADDIU */
            case 26: exec_ldl(rt, (uint32_t)g_n64.gpr[rs] + (uint32_t)simm); break;                                /* LDL */
            case 27: exec_ldr(rt, (uint32_t)g_n64.gpr[rs] + (uint32_t)simm); break;                                /* LDR */

            case 32: { /* LB */
                uint32_t addr = (uint32_t)g_n64.gpr[rs] + (uint32_t)simm;
                uint8_t v = ((addr & 0xC0000000u) == 0x80000000u && (addr & 0x1FFFFFFFu) < RDRAM_ALLOC_SIZE)
                                ? g_n64.rdram[addr & 0x1FFFFFFFu] : mem_read_u8(addr);
                cpu_set_gpr32(rt, (uint32_t)(int32_t)(int8_t)v);
                break;
            }
            case 33: { /* LH */
                uint32_t addr = (uint32_t)g_n64.gpr[rs] + (uint32_t)simm;
                uint16_t v = ((addr & 0xC0000000u) == 0x80000000u && ((addr & 0x1FFFFFFEu) + 1u) < RDRAM_ALLOC_SIZE)
                                 ? read_be16(g_n64.rdram, addr & 0x1FFFFFFEu) : mem_read_u16(addr);
                cpu_set_gpr32(rt, (uint32_t)(int32_t)(int16_t)v);
                break;
            }
            case 34: exec_lwl(rt, (uint32_t)g_n64.gpr[rs] + (uint32_t)simm); break;                                /* LWL */
            case 35: { /* LW */
                uint32_t addr = (uint32_t)g_n64.gpr[rs] + (uint32_t)simm;
                uint32_t v = ((addr & 0xC0000000u) == 0x80000000u && ((addr & 0x1FFFFFFCu) + 3u) < RDRAM_ALLOC_SIZE)
                                 ? read_be32(g_n64.rdram, addr & 0x1FFFFFFCu) : mem_read_u32(addr);
                cpu_set_gpr32(rt, v);
                break;
            }
            case 36: { /* LBU */
                uint32_t addr = (uint32_t)g_n64.gpr[rs] + (uint32_t)simm;
                uint8_t v = ((addr & 0xC0000000u) == 0x80000000u && (addr & 0x1FFFFFFFu) < RDRAM_ALLOC_SIZE)
                                ? g_n64.rdram[addr & 0x1FFFFFFFu] : mem_read_u8(addr);
                cpu_set_gpr64(rt, (uint64_t)v);
                break;
            }
            case 37: { /* LHU */
                uint32_t addr = (uint32_t)g_n64.gpr[rs] + (uint32_t)simm;
                uint16_t v = ((addr & 0xC0000000u) == 0x80000000u && ((addr & 0x1FFFFFFEu) + 1u) < RDRAM_ALLOC_SIZE)
                                 ? read_be16(g_n64.rdram, addr & 0x1FFFFFFEu) : mem_read_u16(addr);
                cpu_set_gpr64(rt, (uint64_t)v);
                break;
            }
            case 38: exec_lwr(rt, (uint32_t)g_n64.gpr[rs] + (uint32_t)simm); break;                                /* LWR */
            case 39: cpu_set_gpr64(rt, (uint64_t)mem_read_u32((uint32_t)g_n64.gpr[rs] + (uint32_t)simm)); break;   /* LWU */

            case 40: { /* SB */
                uint32_t addr = (uint32_t)g_n64.gpr[rs] + (uint32_t)simm;
                uint8_t v = (uint8_t)g_n64.gpr[rt];
                if ((addr & 0xC0000000u) == 0x80000000u && (addr & 0x1FFFFFFFu) < RDRAM_ALLOC_SIZE)
                    g_n64.rdram[addr & 0x1FFFFFFFu] = v;
                else mem_write_u8(addr, v);
                break;
            }
            case 41: { /* SH */
                uint32_t addr = (uint32_t)g_n64.gpr[rs] + (uint32_t)simm;
                uint16_t v = (uint16_t)g_n64.gpr[rt];
                if ((addr & 0xC0000000u) == 0x80000000u && ((addr & 0x1FFFFFFEu) + 1u) < RDRAM_ALLOC_SIZE)
                    write_be16(g_n64.rdram, addr & 0x1FFFFFFEu, v);
                else mem_write_u16(addr, v);
                break;
            }
            case 42: exec_swl(rt, (uint32_t)g_n64.gpr[rs] + (uint32_t)simm); break;                                /* SWL */
            case 43: { /* SW */
                uint32_t addr = (uint32_t)g_n64.gpr[rs] + (uint32_t)simm;
                uint32_t v = (uint32_t)g_n64.gpr[rt];
                if ((addr & 0xC0000000u) == 0x80000000u && ((addr & 0x1FFFFFFCu) + 3u) < RDRAM_ALLOC_SIZE)
                    write_be32(g_n64.rdram, addr & 0x1FFFFFFCu, v);
                else mem_write_u32(addr, v);
                break;
            }
            case 44: exec_sdl(rt, (uint32_t)g_n64.gpr[rs] + (uint32_t)simm); break;                                /* SDL */
            case 45: exec_sdr(rt, (uint32_t)g_n64.gpr[rs] + (uint32_t)simm); break;                                /* SDR */
            case 46: exec_swr(rt, (uint32_t)g_n64.gpr[rs] + (uint32_t)simm); break;                                /* SWR */
            case 47: break;                                                                                        /* CACHE */

            case 48: { /* LL */
                uint32_t addr = (uint32_t)g_n64.gpr[rs] + (uint32_t)simm;
                cpu_set_gpr32(rt, mem_read_u32(addr));
                g_n64.cp0[17] = virt_to_phys(addr) >> 4;
                g_n64.ll_bit = 1u;
                break;
            }
            case 49: { /* LWC1 */
                if ((g_n64.cp0[12] & 0x20000000u) == 0u) {
                    cpu_raise_exception(11u, cur_pc, cur_delay, 1u);
                } else {
                    uint32_t addr = (uint32_t)g_n64.gpr[rs] + (uint32_t)simm;
                    g_n64.fpr_lo[rt] = ((addr & 0xC0000000u) == 0x80000000u && ((addr & 0x1FFFFFFCu) + 3u) < RDRAM_ALLOC_SIZE)
                                           ? read_be32(g_n64.rdram, addr & 0x1FFFFFFCu) : mem_read_u32(addr);
                }
                break;
            }
            case 52: { /* LLD */
                uint32_t addr = (uint32_t)g_n64.gpr[rs] + (uint32_t)simm;
                cpu_set_gpr64(rt, mem_read_u64(addr));
                g_n64.cp0[17] = virt_to_phys(addr) >> 4;
                g_n64.ll_bit = 1u;
                break;
            }
            case 53: /* LDC1 */
                if ((g_n64.cp0[12] & 0x20000000u) == 0u) cpu_raise_exception(11u, cur_pc, cur_delay, 1u);
                else fpu_ldc1(rt, (uint32_t)g_n64.gpr[rs] + (uint32_t)simm);
                break;

            case 55: cpu_set_gpr64(rt, mem_read_u64((uint32_t)g_n64.gpr[rs] + (uint32_t)simm)); break;             /* LD */
            case 56: { /* SC */
                uint32_t addr = (uint32_t)g_n64.gpr[rs] + (uint32_t)simm;
                if (g_n64.ll_bit) { mem_write_u32(addr, (uint32_t)g_n64.gpr[rt]); cpu_set_gpr32(rt, 1u); }
                else { cpu_set_gpr32(rt, 0u); }
                g_n64.ll_bit = 0u;
                break;
            }
            case 57: { /* SWC1 */
                if ((g_n64.cp0[12] & 0x20000000u) == 0u) {
                    cpu_raise_exception(11u, cur_pc, cur_delay, 1u);
                } else {
                    uint32_t addr = (uint32_t)g_n64.gpr[rs] + (uint32_t)simm;
                    uint32_t v = g_n64.fpr_lo[rt];
                    if ((addr & 0xC0000000u) == 0x80000000u && ((addr & 0x1FFFFFFCu) + 3u) < RDRAM_ALLOC_SIZE)
                        write_be32(g_n64.rdram, addr & 0x1FFFFFFCu, v);
                    else mem_write_u32(addr, v);
                }
                break;
            }
            case 60: { /* SCD */
                uint32_t addr = (uint32_t)g_n64.gpr[rs] + (uint32_t)simm;
                if (g_n64.ll_bit) { mem_write_u64(addr, g_n64.gpr[rt]); cpu_set_gpr32(rt, 1u); }
                else { cpu_set_gpr32(rt, 0u); }
                g_n64.ll_bit = 0u;
                break;
            }
            case 61: /* SDC1 */
                if ((g_n64.cp0[12] & 0x20000000u) == 0u) cpu_raise_exception(11u, cur_pc, cur_delay, 1u);
                else fpu_sdc1(rt, (uint32_t)g_n64.gpr[rs] + (uint32_t)simm);
                break;

            case 63: mem_write_u64((uint32_t)g_n64.gpr[rs] + (uint32_t)simm, g_n64.gpr[rt]); break;                /* SD */

            default:
                g_n64.unknown_op_count++;
                if (g_n64.unk_log_count < 32u) {
                    g_n64.unk_log_pc[g_n64.unk_log_count]   = cur_pc;
                    g_n64.unk_log_inst[g_n64.unk_log_count] = inst;
                    g_n64.unk_log_count++;
                }
                if (g_n64.unknown_op_count <= 10u) {
                    printf("[CPU] Unknown Op at 0x%08X : 0x%08X\n", cur_pc, inst);
                }
                if (g_n64.break_on_unk) {
                    g_n64.bp_hit = true;
                    return;
                }
                break;
        }
    }
}