#include "n64.h"

N64State g_n64;

/* --- 32KB SRAM 세이브 --- */
void sram_reset(void) {
    memset(g_n64.sram, 0, SRAM_SIZE);
    g_n64.sram_dirty = false;
}

void sram_load(const char *file_path) {
    strncpy(g_n64.sram_path, file_path, sizeof(g_n64.sram_path) - 1);
    g_n64.sram_path[sizeof(g_n64.sram_path) - 1] = '\0';
    FILE *fp = fopen(file_path, "rb");
    if (!fp) return;
    fread(g_n64.sram, 1, SRAM_SIZE, fp);
    fclose(fp);
}

void sram_save(void) {
    if (!g_n64.sram_dirty || g_n64.sram_path[0] == '\0') return;
    FILE *fp = fopen(g_n64.sram_path, "wb");
    if (!fp) return;
    fwrite(g_n64.sram, 1, SRAM_SIZE, fp);
    fclose(fp);
    g_n64.sram_dirty = false;
}

/* --- 메모리 및 MMIO 초기화 --- */
void mem_reset(void) {
    memset(g_n64.rdram,   0, RDRAM_ALLOC_SIZE);
    memset(g_n64.sp_dmem, 0, SP_DMEM_SIZE);
    memset(g_n64.sp_imem, 0, SP_IMEM_SIZE);
    memset(g_n64.pif_rom, 0, PIF_ROM_SIZE);
    memset(g_n64.pif_ram, 0, PIF_RAM_SIZE);

    g_n64.reported_ram_size = RDRAM_REPORTED_SIZE;
    g_n64.tlb_has_entries   = false;
    g_n64.last_tlb          = 0;

    g_n64.mi_mode      = 0;
    g_n64.mi_version   = 0x02020102u;
    g_n64.mi_intr      = 0;
    g_n64.mi_intr_mask = 0;
    g_n64.mi_pending   = false;

    g_n64.sp_mem_addr = g_n64.sp_dram_addr = g_n64.sp_rd_len = g_n64.sp_wr_len = 0;
    g_n64.sp_status   = 0x1u;
    g_n64.sp_semaphore = 0;
    g_n64.sp_pc        = 0;
    g_n64.sp_start_count = 0;

    g_n64.dpc_start = g_n64.dpc_end = g_n64.dpc_current = g_n64.dpc_status = 0;
    g_n64.dpc_clock = g_n64.dpc_buf_busy = g_n64.dpc_pipe_busy = g_n64.dpc_tmem = 0;

    g_n64.vi_status = g_n64.vi_origin = g_n64.vi_width = 0;
    g_n64.vi_intr   = 0x3FFu;
    g_n64.vi_current = g_n64.vi_burst = g_n64.vi_vsync = g_n64.vi_hsync = 0;
    g_n64.vi_leap = g_n64.vi_hstart = g_n64.vi_vstart = g_n64.vi_vburst = 0;
    g_n64.vi_xscale = g_n64.vi_yscale = 0;

    g_n64.ai_dram_addr = g_n64.ai_len = g_n64.ai_control = 0;
    g_n64.ai_status = g_n64.ai_dac_rate = g_n64.ai_bit_rate = 0;

    g_n64.pi_dram_addr = g_n64.pi_cart_addr = g_n64.pi_rd_len = g_n64.pi_wr_len = g_n64.pi_status = 0;

    memset(g_n64.ri_regs, 0, sizeof(g_n64.ri_regs));
    g_n64.ri_regs[0] = 0x0Eu;
    g_n64.ri_regs[1] = 0x40u;
    g_n64.ri_regs[3] = 0x14u;

    g_n64.si_dram_addr = 0;
    g_n64.si_status    = 0;
}

/* --- HLE 부트 (modBoot.bas 이식) --- */
bool boot_n64_hle(void) {
    if (!g_n64.rom || g_n64.rom_info.rom_size < 0x1004u) return false;

    mem_reset();
    g_n64.reported_ram_size = g_n64.rom_info.needs_expansion_pak
                                  ? RDRAM_ALLOC_SIZE
                                  : RDRAM_REPORTED_SIZE;

    /* PI Domain 1 타이밍 */
    g_n64.pi_bsd_dom1_lat = g_n64.rom[3];
    g_n64.pi_bsd_dom1_pwd = g_n64.rom[2];
    g_n64.pi_bsd_dom1_pgs = g_n64.rom[1] & 0x0Fu;
    g_n64.pi_bsd_dom1_rls = g_n64.rom[0] & 0x03u;

    /* IPL3 (ROM 0x0000..0x0FFF) -> SP DMEM */
    memcpy(g_n64.sp_dmem, g_n64.rom, 0x1000u);

    /* TV 규격 (PAL=0, NTSC=1) */
    uint32_t tv_type = 1u;
    switch (g_n64.rom_info.country_code) {
        case 'P': case 'D': case 'F': case 'I':
        case 'S': case 'U': case 'X': case 'Y':
            tv_type = 0u;
            break;
        default:
            tv_type = 1u;
            break;
    }

    uint32_t cic_seed = g_n64.rom_info.cic_seed ? g_n64.rom_info.cic_seed : 0x3Fu;
    g_n64.boot_pc = g_n64.rom_info.entry_point;
    if (g_n64.rom_info.cic_type == 6103) {
        g_n64.boot_pc -= 0x100000u;
    } else if (g_n64.rom_info.cic_type == 6106) {
        g_n64.boot_pc -= 0x200000u;
    }

    /* ROM 0x1000 ~ 최대 1MB를 RDRAM EntryPoint로 복사 */
    uint32_t entry_phys = virt_to_phys(g_n64.boot_pc);
    uint32_t copy_len   = 0x100000u;
    if (0x1000u + copy_len > g_n64.rom_info.rom_size) {
        copy_len = g_n64.rom_info.rom_size - 0x1000u;
    }
    if (entry_phys < RDRAM_ALLOC_SIZE) {
        if (entry_phys + copy_len > RDRAM_ALLOC_SIZE) {
            copy_len = RDRAM_ALLOC_SIZE - entry_phys;
        }
        memcpy(g_n64.rdram + entry_phys, g_n64.rom + 0x1000u, copy_len);
    }

    /* 저주소 RDRAM N64 OS 부트 파라미터 (0x80000300 ~ 0x80000318) */
    mem_write_u32(0x80000300u, tv_type);
    mem_write_u32(0x80000304u, 0u);
    mem_write_u32(0x80000308u, 0xB0000000u);
    mem_write_u32(0x8000030Cu, 0u);
    mem_write_u32(0x80000310u, cic_seed);
    mem_write_u32(0x80000314u, 0u);
    mem_write_u32(0x80000318u, g_n64.reported_ram_size);

    /* CIC-6105 전용 IMEM 상수 */
    if (g_n64.rom_info.cic_type == 6105) {
        write_be32(g_n64.sp_imem, 0x00u, 0x3C0DBFC0u);
        write_be32(g_n64.sp_imem, 0x04u, 0x8DA807FCu);
        write_be32(g_n64.sp_imem, 0x08u, 0x25AD07C0u);
        write_be32(g_n64.sp_imem, 0x0Cu, 0x31080080u);
        write_be32(g_n64.sp_imem, 0x10u, 0x5500FFFCu);
        write_be32(g_n64.sp_imem, 0x14u, 0x3C0DBFC0u);
        write_be32(g_n64.sp_imem, 0x18u, 0x8DA80024u);
        write_be32(g_n64.sp_imem, 0x1Cu, 0x3C0BB000u);
    }

    /* PIF RAM 부트 완료 바이트 */
    g_n64.pif_ram[0x24] = 0x00u;
    g_n64.pif_ram[0x25] = 0x04u;
    g_n64.pif_ram[0x26] = (uint8_t)(cic_seed & 0xFFu);
    g_n64.pif_ram[0x27] = (uint8_t)(cic_seed & 0xFFu);

    /* VR4300 GPR / COP0 초기값 */
    memset(g_n64.boot_gpr, 0, sizeof(g_n64.boot_gpr));
    memset(g_n64.boot_cp0, 0, sizeof(g_n64.boot_cp0));

    g_n64.boot_gpr[11] = 0xFFFFFFFFA4000040ULL; /* $t3 */
    g_n64.boot_gpr[20] = (uint64_t)tv_type;     /* $s4 */
    g_n64.boot_gpr[22] = (uint64_t)cic_seed;    /* $s6 */
    g_n64.boot_gpr[29] = 0xFFFFFFFFA4001FF0ULL; /* $sp */
    g_n64.boot_gpr[31] = 0xFFFFFFFFA4001550ULL; /* $ra */

    g_n64.boot_cp0[1]  = 31u;          /* Random */
    g_n64.boot_cp0[9]  = 0x00005000u;  /* Count */
    g_n64.boot_cp0[12] = 0x34000000u;  /* Status (CU1 | CU0 | FR) */
    g_n64.boot_cp0[15] = 0x00000B00u;  /* PRId (VR4300) */
    g_n64.boot_cp0[16] = 0x0006E463u;  /* Config */

    return true;
}

/* --- 가상 주소 -> 물리 주소 변환 (KSEG0/1 빠른 경로 + 32엔트리 TLB 캐시) --- */
uint32_t virt_to_phys(uint32_t vaddr) {
    if ((vaddr & 0xC0000000u) == 0x80000000u) {
        return vaddr & 0x1FFFFFFFu;
    }

    if (g_n64.tlb_has_entries) {
        uint32_t cur_asid = g_n64.cp0[10] & 0xFFu;
        uint32_t last = g_n64.last_tlb;

        for (uint32_t order = 0; order < 32u; order++) {
            uint32_t i = (order == 0) ? last : ((order <= last) ? (order - 1u) : order);
            const TLBEntry *e = &g_n64.tlb[i];
            uint32_t pair_mask = (e->page_mask & 0x01FFE000u) | 0x1FFFu;
            uint32_t vpn_mask  = ~pair_mask;

            if ((vaddr & vpn_mask) == (e->entry_hi & vpn_mask)) {
                bool is_global = ((e->entry_lo0 & 1u) != 0) && ((e->entry_lo1 & 1u) != 0);
                if (is_global || ((e->entry_hi & 0xFFu) == cur_asid)) {
                    uint32_t offset_mask = pair_mask >> 1;
                    uint32_t odd_bit     = offset_mask + 1u;
                    uint32_t entry_lo    = (vaddr & odd_bit) ? e->entry_lo1 : e->entry_lo0;
                    if (entry_lo & 2u) {
                        g_n64.last_tlb = i;
                        return (((entry_lo & 0x3FFFFFC0u) << 6) & ~offset_mask) | (vaddr & offset_mask);
                    }
                }
            }
        }
    }

    if ((vaddr & 0xC0000000u) != 0x80000000u) {
        dbg_trap_once(DBG_CAT_TLB_MISS, vaddr & 0xFFFFF000u, vaddr, g_n64.cp0[10], "Unmapped VirtAddr");
    }
    
    return vaddr & 0x1FFFFFFFu;
}

/* --- MI 인터럽트 제어 --- */
void mi_update_pending(void) {
    g_n64.mi_pending = ((g_n64.mi_intr & g_n64.mi_intr_mask) != 0);
    if (g_n64.mi_pending) {
        g_n64.cp0[13] |= 0x0400u;
    } else {
        g_n64.cp0[13] &= ~0x0400u;
    }
}

void mi_set_interrupt(uint32_t mask) {
    g_n64.mi_intr |= mask;
    mi_update_pending();
}

void mi_clear_interrupt(uint32_t mask) {
    g_n64.mi_intr &= ~mask;
    mi_update_pending();
}

bool mi_has_pending_interrupt(void) {
    return g_n64.mi_pending;
}

/* =============================================================================
 * MMIO 레지스터 핸들러
 * ============================================================================= */
static uint32_t mi_read32(uint32_t phys) {
    switch (phys & 0xFFu) {
        case 0x00u: return g_n64.mi_mode;
        case 0x04u: return g_n64.mi_version;
        case 0x08u: return g_n64.mi_intr;
        case 0x0Cu: return g_n64.mi_intr_mask;
        default:    return 0;
    }
}

static void mi_write32(uint32_t phys, uint32_t val) {
    switch (phys & 0xFFu) {
        case 0x00u:
            g_n64.mi_mode = (g_n64.mi_mode & ~0x7Fu) | (val & 0x7Fu);
            if (val & 0x0080u) g_n64.mi_mode &= ~0x0080u;
            if (val & 0x0100u) g_n64.mi_mode |=  0x0080u;
            if (val & 0x0200u) g_n64.mi_mode &= ~0x0100u;
            if (val & 0x0400u) g_n64.mi_mode |=  0x0100u;
            if (val & 0x0800u) mi_clear_interrupt(MI_INTR_DP);
            if (val & 0x1000u) g_n64.mi_mode &= ~0x0200u;
            if (val & 0x2000u) g_n64.mi_mode |=  0x0200u;
            break;
        case 0x0Cu:
            if (val & 0x001u) g_n64.mi_intr_mask &= ~MI_INTR_SP;
            if (val & 0x002u) g_n64.mi_intr_mask |=  MI_INTR_SP;
            if (val & 0x004u) g_n64.mi_intr_mask &= ~MI_INTR_SI;
            if (val & 0x008u) g_n64.mi_intr_mask |=  MI_INTR_SI;
            if (val & 0x010u) g_n64.mi_intr_mask &= ~MI_INTR_AI;
            if (val & 0x020u) g_n64.mi_intr_mask |=  MI_INTR_AI;
            if (val & 0x040u) g_n64.mi_intr_mask &= ~MI_INTR_VI;
            if (val & 0x080u) g_n64.mi_intr_mask |=  MI_INTR_VI;
            if (val & 0x100u) g_n64.mi_intr_mask &= ~MI_INTR_PI;
            if (val & 0x200u) g_n64.mi_intr_mask |=  MI_INTR_PI;
            if (val & 0x400u) g_n64.mi_intr_mask &= ~MI_INTR_DP;
            if (val & 0x800u) g_n64.mi_intr_mask |=  MI_INTR_DP;
            mi_update_pending();
            break;
    }
}

static void execute_sp_dma(bool dram_to_sp, uint32_t reg_val) {
    uint32_t row_len   = ((reg_val & 0xFFFu) | 7u) + 1u;
    uint32_t row_count = ((reg_val >> 12) & 0xFFu) + 1u;
    uint32_t skip      = (reg_val >> 20) & 0xFFFu;
    bool     is_imem   = (g_n64.sp_mem_addr & 0x1000u) != 0;
    uint8_t *sp_buf    = is_imem ? g_n64.sp_imem : g_n64.sp_dmem;
    uint32_t sp_off    = g_n64.sp_mem_addr & 0xFF8u;
    uint32_t dram_off  = g_n64.sp_dram_addr & 0x7FFFF8u;

    for (uint32_t r = 0; r < row_count; r++) {
        if (dram_off + row_len <= RDRAM_ALLOC_SIZE && sp_off + row_len <= 4096u) {
            if (dram_to_sp) memcpy(sp_buf + sp_off, g_n64.rdram + dram_off, row_len);
            else            memcpy(g_n64.rdram + dram_off, sp_buf + sp_off, row_len);
        } else {
            uint32_t clen = row_len;
            if (dram_off + clen > RDRAM_ALLOC_SIZE) clen = RDRAM_ALLOC_SIZE - dram_off;
            for (uint32_t i = 0; i < clen; i++) {
                if (dram_to_sp) sp_buf[(sp_off + i) & 0xFFFu] = g_n64.rdram[dram_off + i];
                else            g_n64.rdram[dram_off + i] = sp_buf[(sp_off + i) & 0xFFFu];
            }
        }
        sp_off   = (sp_off + row_len) & 0xFFFu;
        dram_off = (dram_off + row_len + skip) & 0x7FFFF8u;
    }

    g_n64.sp_mem_addr  = is_imem ? (sp_off | 0x1000u) : sp_off;
    g_n64.sp_dram_addr = dram_off;
    g_n64.sp_rd_len    = 0xFF8u;
    g_n64.sp_wr_len    = 0xFF8u;
}

static uint32_t sp_read32(uint32_t phys) {
    if (phys == 0x04080000u) return g_n64.sp_pc & 0xFFFu;
    switch (phys & 0xFFu) {
        case 0x00u: return g_n64.sp_mem_addr;
        case 0x04u: return g_n64.sp_dram_addr;
        case 0x08u: return g_n64.sp_rd_len;
        case 0x0Cu: return g_n64.sp_wr_len;
        case 0x10u: return g_n64.sp_status;
        case 0x1Cu: {
            uint32_t prev = g_n64.sp_semaphore;
            g_n64.sp_semaphore = 1u;
            return prev;
        }
        default: return 0;
    }
}

static void sp_write32(uint32_t phys, uint32_t val) {
    if (phys == 0x04080000u) {
        g_n64.sp_pc = val & 0xFFFu;
        return;
    }
    switch (phys & 0xFFu) {
        case 0x00u: g_n64.sp_mem_addr  = val & 0x1FFFu;   break;
        case 0x04u: g_n64.sp_dram_addr = val & 0xFFFFFFu; break;
        case 0x08u: g_n64.sp_rd_len = val; execute_sp_dma(true,  val); break;
        case 0x0Cu: g_n64.sp_wr_len = val; execute_sp_dma(false, val); break;
        case 0x10u:
            if (val & 0x0000001u) g_n64.sp_status &= ~0x0001u;
            if (val & 0x0000002u) g_n64.sp_status |=  0x0001u;
            if (val & 0x0000004u) g_n64.sp_status &= ~0x0002u;
            if (val & 0x0000008u) mi_clear_interrupt(MI_INTR_SP);
            if (val & 0x0000010u) mi_set_interrupt(MI_INTR_SP);
            if (val & 0x0000020u) g_n64.sp_status &= ~0x0020u;
            if (val & 0x0000040u) g_n64.sp_status |=  0x0020u;
            if (val & 0x0000080u) g_n64.sp_status &= ~0x0040u;
            if (val & 0x0000100u) g_n64.sp_status |=  0x0040u;
            if (val & 0x0000200u) g_n64.sp_status &= ~0x0080u;
            if (val & 0x0000400u) g_n64.sp_status |=  0x0080u;
            if (val & 0x0000800u) g_n64.sp_status &= ~0x0100u;
            if (val & 0x0001000u) g_n64.sp_status |=  0x0100u;
            if (val & 0x0002000u) g_n64.sp_status &= ~0x0200u;
            if (val & 0x0004000u) g_n64.sp_status |=  0x0200u;
            if (val & 0x0008000u) g_n64.sp_status &= ~0x0400u;
            if (val & 0x0010000u) g_n64.sp_status |=  0x0400u;
            if (val & 0x0020000u) g_n64.sp_status &= ~0x0800u;
            if (val & 0x0040000u) g_n64.sp_status |=  0x0800u;
            if (val & 0x0080000u) g_n64.sp_status &= ~0x1000u;
            if (val & 0x0100000u) g_n64.sp_status |=  0x1000u;
            if (val & 0x0200000u) g_n64.sp_status &= ~0x2000u;
            if (val & 0x0400000u) g_n64.sp_status |=  0x2000u;
            if (val & 0x0800000u) g_n64.sp_status &= ~0x4000u;
            if (val & 0x1000000u) g_n64.sp_status |=  0x4000u;

            if ((val & 0x1u) && ((g_n64.sp_status & 0x1u) == 0)) {
                g_n64.sp_start_count++;
                rsp_execute_task();
            }
            break;
        case 0x1Cu: g_n64.sp_semaphore = 0; break;
    }
}

static uint32_t dpc_read32(uint32_t phys) {
    switch (phys & 0xFFu) {
        case 0x00u: return g_n64.dpc_start;
        case 0x04u: return g_n64.dpc_end;
        case 0x08u: return g_n64.dpc_current;
        case 0x0Cu: return g_n64.dpc_status;
        case 0x10u: return g_n64.dpc_clock;
        case 0x14u: return g_n64.dpc_buf_busy;
        case 0x18u: return g_n64.dpc_pipe_busy;
        case 0x1Cu: return g_n64.dpc_tmem;
        default:    return 0;
    }
}

static void dpc_write32(uint32_t phys, uint32_t val) {
    switch (phys & 0xFFu) {
        case 0x00u:
            g_n64.dpc_start   = val & 0xFFFFFFu;
            g_n64.dpc_current = g_n64.dpc_start;
            break;
        case 0x04u:
            g_n64.dpc_end     = val & 0xFFFFFFu;
            g_n64.dpc_current = g_n64.dpc_end;
            mi_set_interrupt(MI_INTR_DP);
            break;
        case 0x0Cu:
            if (val & 0x01u) g_n64.dpc_status &= ~0x01u;
            if (val & 0x02u) g_n64.dpc_status |=  0x01u;
            if (val & 0x04u) g_n64.dpc_status &= ~0x02u;
            if (val & 0x08u) g_n64.dpc_status |=  0x02u;
            if (val & 0x10u) g_n64.dpc_status &= ~0x04u;
            if (val & 0x20u) g_n64.dpc_status |=  0x04u;
            break;
    }
}

static uint32_t vi_read32(uint32_t phys) {
    switch (phys & 0xFFu) {
        case 0x00u: return g_n64.vi_status;
        case 0x04u: return g_n64.vi_origin;
        case 0x08u: return g_n64.vi_width;
        case 0x0Cu: return g_n64.vi_intr;
        case 0x10u: return g_n64.vi_current;
        case 0x14u: return g_n64.vi_burst;
        case 0x18u: return g_n64.vi_vsync;
        case 0x1Cu: return g_n64.vi_hsync;
        case 0x20u: return g_n64.vi_leap;
        case 0x24u: return g_n64.vi_hstart;
        case 0x28u: return g_n64.vi_vstart;
        case 0x2Cu: return g_n64.vi_vburst;
        case 0x30u: return g_n64.vi_xscale;
        case 0x34u: return g_n64.vi_yscale;
        default:    return 0;
    }
}

static void vi_write32(uint32_t phys, uint32_t val) {
    switch (phys & 0xFFu) {
        case 0x00u: g_n64.vi_status = val; break;
        case 0x04u: g_n64.vi_origin = val & 0xFFFFFFu; break;
        case 0x08u: g_n64.vi_width  = val & 0xFFFu; break;
        case 0x0Cu: g_n64.vi_intr   = val & 0x3FFu; break;
        case 0x10u: mi_clear_interrupt(MI_INTR_VI); break;
        case 0x14u: g_n64.vi_burst  = val; break;
        case 0x18u: g_n64.vi_vsync  = val; break;
        case 0x1Cu: g_n64.vi_hsync  = val; break;
        case 0x20u: g_n64.vi_leap   = val; break;
        case 0x24u: g_n64.vi_hstart = val; break;
        case 0x28u: g_n64.vi_vstart = val; break;
        case 0x2Cu: g_n64.vi_vburst = val; break;
        case 0x30u: g_n64.vi_xscale = val; break;
        case 0x34u: g_n64.vi_yscale = val; break;
    }
}

static void ai_push_buffer_to_sdl2(uint32_t dram_addr, uint32_t byte_len) {
    static int16_t* s_pcm = NULL;
    static uint32_t s_pcm_cap = 0;
    static int16_t* s_drc = NULL;
    static uint32_t s_drc_cap = 0;

    uint32_t num_samples = byte_len >> 1;
    uint32_t num_frames = byte_len >> 2; /* 스테레오 프레임 수 */
    if (num_frames == 0u || dram_addr + byte_len > RDRAM_ALLOC_SIZE) return;

    if (num_samples > s_pcm_cap) {
        int16_t* nb = (int16_t*)realloc(s_pcm, (size_t)num_samples * sizeof(int16_t));
        if (!nb) return;
        s_pcm = nb;
        s_pcm_cap = num_samples;
    }

    const uint8_t* src = g_n64.rdram + dram_addr;
    for (uint32_t i = 0; i < num_samples; i++) {
        s_pcm[i] = (int16_t)(((uint16_t)src[0] << 8) | (uint16_t)src[1]);
        src += 2;
    }

    uint32_t queued = sdl_get_queued_audio_bytes();
    bool cleared = false, dropped = false;

    if (!g_n64.audio_muted) {
        /* 목표 버퍼: 약 85ms (32kHz 기준 ~10.8KB) */
        uint32_t bps = (uint32_t)((g_n64.audio_sample_rate > 0 ? g_n64.audio_sample_rate : 32000) * 4);
        uint32_t target_q = (bps * 85u) / 1000u;
        uint32_t max_q = (bps * 260u) / 1000u; /* 260ms 초과(F1 고속 등)만 드롭 */

        if (queued > max_q * 2u) {
            sdl_clear_queued_audio();
            cleared = true;
            sdl_queue_audio_pcm(s_pcm, byte_len);
        }
        else if (queued > max_q) {
            dropped = true;
        }
        else {
            /* Dynamic Rate Control: 목표 수위와 차이에 따라 ±0.8% 이내 미세 리샘플 */
            double err = ((double)queued - (double)target_q) / (double)(target_q > 1u ? target_q : 1u);
            if (err > 1.0) err = 1.0;
            if (err < -1.0) err = -1.0;
            double ratio = 1.0 - err * 0.008; /* 큐가 많으면 출력 길이를 살짝 줄임 */

            uint32_t out_frames = (uint32_t)((double)num_frames * ratio + 0.5);
            if (out_frames < 1u) out_frames = 1u;

            if (out_frames == num_frames) {
                sdl_queue_audio_pcm(s_pcm, byte_len);
            }
            else {
                uint32_t out_samples = out_frames * 2u;
                if (out_samples > s_drc_cap) {
                    int16_t* nb = (int16_t*)realloc(s_drc, (size_t)out_samples * sizeof(int16_t));
                    if (!nb) {
                        sdl_queue_audio_pcm(s_pcm, byte_len);
                        dbg_audio_on_push(s_pcm, byte_len, queued, false, false);
                        return;
                    }
                    s_drc = nb;
                    s_drc_cap = out_samples;
                }
                double step = (double)(num_frames - 1u) / (double)(out_frames > 1u ? (out_frames - 1u) : 1u);
                for (uint32_t f = 0; f < out_frames; f++) {
                    double pos = (double)f * step;
                    uint32_t i0 = (uint32_t)pos;
                    uint32_t i1 = (i0 + 1u < num_frames) ? (i0 + 1u) : i0;
                    double frac = pos - (double)i0;
                    double l = (double)s_pcm[i0 * 2u] * (1.0 - frac) + (double)s_pcm[i1 * 2u] * frac;
                    double r = (double)s_pcm[i0 * 2u + 1u] * (1.0 - frac) + (double)s_pcm[i1 * 2u + 1u] * frac;
                    s_drc[f * 2u] = (int16_t)l;
                    s_drc[f * 2u + 1u] = (int16_t)r;
                }
                sdl_queue_audio_pcm(s_drc, out_frames * 4u);
            }
        }
    }

    dbg_audio_on_push(s_pcm, byte_len, queued, dropped, cleared);
}

static uint32_t ai_read32(uint32_t phys) {
    switch (phys & 0xFFu) {
    case 0x04u: return (g_n64.ai_fifo_count > 0) ? (g_n64.ai_fifo_len[0] & 0x3FFF8u) : 0u;
    case 0x0Cu:
        if (g_n64.ai_fifo_count >= 2) return 0xC0000001u; /* FULL | BUSY */
        if (g_n64.ai_fifo_count == 1) return 0x40000000u; /* BUSY */
        return 0u;
    default: return 0u;
    }
}

static void ai_write32(uint32_t phys, uint32_t val) {
    switch (phys & 0xFFu) {
    case 0x00u: g_n64.ai_dram_addr = val & 0x7FFFF8u; break;
    case 0x04u: {
        uint32_t len = val & 0x3FFF8u;
        g_n64.ai_len = len;
        if (len == 0u) break;
        if (g_n64.ai_fifo_count < 2) {
            int idx = g_n64.ai_fifo_count++;
            g_n64.ai_fifo_addr[idx] = g_n64.ai_dram_addr;
            g_n64.ai_fifo_len[idx] = len;
            if (g_n64.ai_control & 1u) {
                ai_push_buffer_to_sdl2(g_n64.ai_dram_addr, len);
            }
            if (idx == 0) mi_set_interrupt(MI_INTR_AI);
        }
        break;
    }
    case 0x08u: g_n64.ai_control = val & 1u; break;
    case 0x0Cu: mi_clear_interrupt(MI_INTR_AI); break;
    case 0x10u:
        g_n64.ai_dac_rate = val & 0x3FFFu;
        if (g_n64.ai_dac_rate > 0u) {
            int rate = (int)(48681812.0 / (double)(g_n64.ai_dac_rate + 1u));
            sdl_reopen_audio(rate);
            dbg_audio_on_dacrate(g_n64.ai_dac_rate, rate, g_n64.audio_sample_rate);
        }
        break;
    case 0x14u: g_n64.ai_bit_rate = val & 0xFu; break;
    }
}

void ai_step_slice(uint32_t slices_per_frame) {
    if (g_n64.ai_fifo_count <= 0) return;
    double hz = (g_n64.ai_dac_rate > 0u)
        ? (48681812.0 / (double)(g_n64.ai_dac_rate + 1u))
        : (double)g_n64.audio_sample_rate;
    double fps = (g_n64.vi_vsync > 600u) ? 50.0 : 60.0;
    g_n64.ai_byte_accum += (hz * 4.0) / (fps * (double)slices_per_frame);

    uint32_t consume = ((uint32_t)g_n64.ai_byte_accum) & ~7u;
    if (consume == 0u) return;
    g_n64.ai_byte_accum -= (double)consume;

    while (consume > 0u && g_n64.ai_fifo_count > 0) {
        if (consume < g_n64.ai_fifo_len[0]) {
            g_n64.ai_fifo_len[0] -= consume;
            consume = 0u;
        }
        else {
            consume -= g_n64.ai_fifo_len[0];
            if (g_n64.ai_fifo_count == 2) {
                g_n64.ai_fifo_addr[0] = g_n64.ai_fifo_addr[1];
                g_n64.ai_fifo_len[0] = g_n64.ai_fifo_len[1];
                g_n64.ai_fifo_count = 1;
                mi_set_interrupt(MI_INTR_AI);
            }
            else {
                g_n64.ai_fifo_len[0] = 0u;
                g_n64.ai_fifo_count = 0;
                g_n64.ai_byte_accum = 0.0;
            }
        }
    }
}

static uint32_t pi_read32(uint32_t phys) {
    switch (phys & 0xFFu) {
        case 0x00u: return g_n64.pi_dram_addr;
        case 0x04u: return g_n64.pi_cart_addr;
        case 0x08u: return g_n64.pi_rd_len;
        case 0x0Cu: return g_n64.pi_wr_len;
        case 0x10u: return g_n64.pi_status;
        case 0x14u: return g_n64.pi_bsd_dom1_lat;
        case 0x18u: return g_n64.pi_bsd_dom1_pwd;
        case 0x1Cu: return g_n64.pi_bsd_dom1_pgs;
        case 0x20u: return g_n64.pi_bsd_dom1_rls;
        default:    return 0;
    }
}

static void pi_write32(uint32_t phys, uint32_t val) {
    switch (phys & 0xFFu) {
        case 0x00u: g_n64.pi_dram_addr = val & 0x7FFFFEu;   break;
        case 0x04u: g_n64.pi_cart_addr = val & 0xFFFFFFFEu; break;
        case 0x08u: { /* PI_RD_LEN: RDRAM -> Cart (32KB SRAM) */
            g_n64.pi_rd_len = val & 0xFFFFFFu;
            uint32_t dma_len   = g_n64.pi_rd_len + 1u;
            uint32_t dram_addr = g_n64.pi_dram_addr & 0x7FFFFEu;
            uint32_t cart_addr = g_n64.pi_cart_addr & 0x1FFFFFFEu;

            if (cart_addr >= 0x08000000u && cart_addr < 0x10000000u) {
                uint32_t sram_off = (cart_addr - 0x08000000u) & 0x7FFFu;
                uint32_t clen = dma_len;
                if (dram_addr + clen > RDRAM_ALLOC_SIZE) clen = RDRAM_ALLOC_SIZE - dram_addr;
                if (sram_off + clen <= SRAM_SIZE) {
                    memcpy(g_n64.sram + sram_off, g_n64.rdram + dram_addr, clen);
                } else {
                    for (uint32_t i = 0; i < clen; i++) {
                        g_n64.sram[(sram_off + i) & 0x7FFFu] = g_n64.rdram[dram_addr + i];
                    }
                }
                g_n64.sram_dirty = true;
            }
            g_n64.pi_dram_addr = (dram_addr + dma_len) & 0x7FFFFEu;
            g_n64.pi_cart_addr = cart_addr + dma_len;
            mi_set_interrupt(MI_INTR_PI);
            break;
        }
        case 0x0Cu: { /* PI_WR_LEN: Cart -> RDRAM (ROM / SRAM) */
            g_n64.pi_wr_len = val & 0xFFFFFFu;
            uint32_t dma_len   = g_n64.pi_wr_len + 1u;
            uint32_t dram_addr = g_n64.pi_dram_addr & 0x7FFFFEu;
            uint32_t cart_addr = g_n64.pi_cart_addr & 0x1FFFFFFEu;

            if (cart_addr >= 0x10000000u && g_n64.rom) {
                uint32_t rom_off = cart_addr - 0x10000000u;
                uint32_t clen = dma_len;
                if (dram_addr + clen > RDRAM_ALLOC_SIZE) clen = RDRAM_ALLOC_SIZE - dram_addr;
                if (rom_off < g_n64.rom_info.rom_size) {
                    uint32_t avail = g_n64.rom_info.rom_size - rom_off;
                    if (avail >= clen) {
                        memcpy(g_n64.rdram + dram_addr, g_n64.rom + rom_off, clen);
                    } else {
                        memcpy(g_n64.rdram + dram_addr, g_n64.rom + rom_off, avail);
                        memset(g_n64.rdram + dram_addr + avail, 0, clen - avail);
                    }
                } else {
                    memset(g_n64.rdram + dram_addr, 0, clen);
                }
            } else if (cart_addr >= 0x08000000u && cart_addr < 0x10000000u) {
                uint32_t sram_off = (cart_addr - 0x08000000u) & 0x7FFFu;
                uint32_t clen = dma_len;
                if (dram_addr + clen > RDRAM_ALLOC_SIZE) clen = RDRAM_ALLOC_SIZE - dram_addr;
                if (sram_off + clen <= SRAM_SIZE) {
                    memcpy(g_n64.rdram + dram_addr, g_n64.sram + sram_off, clen);
                } else {
                    for (uint32_t i = 0; i < clen; i++) {
                        g_n64.rdram[dram_addr + i] = g_n64.sram[(sram_off + i) & 0x7FFFu];
                    }
                }
            }
            g_n64.pi_dram_addr = (dram_addr + dma_len) & 0x7FFFFEu;
            g_n64.pi_cart_addr = cart_addr + dma_len;
            mi_set_interrupt(MI_INTR_PI);
            break;
        }
        case 0x10u: if (val & 2u) mi_clear_interrupt(MI_INTR_PI); break;
        case 0x14u: g_n64.pi_bsd_dom1_lat = val & 0xFFu; break;
        case 0x18u: g_n64.pi_bsd_dom1_pwd = val & 0xFFu; break;
        case 0x1Cu: g_n64.pi_bsd_dom1_pgs = val & 0x0Fu; break;
        case 0x20u: g_n64.pi_bsd_dom1_rls = val & 0x03u; break;
    }
}

static uint32_t ri_read32(uint32_t phys) {
    uint32_t idx = (phys & 0x1Fu) >> 2;
    return (idx < 8u) ? g_n64.ri_regs[idx] : 0;
}

static void ri_write32(uint32_t phys, uint32_t val) {
    uint32_t idx = (phys & 0x1Fu) >> 2;
    if (idx < 8u) g_n64.ri_regs[idx] = val;
}

static uint32_t si_read32(uint32_t phys) {
    switch (phys & 0xFFu) {
        case 0x00u: return g_n64.si_dram_addr;
        case 0x18u: return (g_n64.mi_intr & MI_INTR_SI) ? (g_n64.si_status | 0x1000u) : g_n64.si_status;
        default:    return 0;
    }
}

static void si_write32(uint32_t phys, uint32_t val) {
    uint32_t dram_addr;
    switch (phys & 0xFFu) {
        case 0x00u: g_n64.si_dram_addr = val & 0x7FFFFCu; break;
        case 0x04u: /* SI_PIF_ADDR_RD64B */
            pif_on_read_64b();
            dram_addr = g_n64.si_dram_addr & 0x7FFFFCu;
            if (dram_addr + 64u <= RDRAM_ALLOC_SIZE) {
                memcpy(g_n64.rdram + dram_addr, g_n64.pif_ram, 64u);
            }
            mi_set_interrupt(MI_INTR_SI);
            break;
        case 0x10u: /* SI_PIF_ADDR_WR64B */
            dram_addr = g_n64.si_dram_addr & 0x7FFFFCu;
            if (dram_addr + 64u <= RDRAM_ALLOC_SIZE) {
                memcpy(g_n64.pif_ram, g_n64.rdram + dram_addr, 64u);
            }
            pif_on_write_64b();
            mi_set_interrupt(MI_INTR_SI);
            break;
        case 0x18u: mi_clear_interrupt(MI_INTR_SI); break;
    }
}

/* =============================================================================
 * 통합 메모리 읽기/쓰기 API (8 / 16 / 32 / 64비트)
 * ============================================================================= */
uint8_t mem_read_u8(uint32_t vaddr) {
    uint32_t phys = virt_to_phys(vaddr);
    if (phys < RDRAM_ALLOC_SIZE) return g_n64.rdram[phys];
    if (phys >= 0x10000000u && phys < 0x1FC00000u) {
        uint32_t off = phys - 0x10000000u;
        return (g_n64.rom && off < g_n64.rom_info.rom_size) ? g_n64.rom[off] : 0;
    }
    if (phys >= 0x08000000u && phys < 0x08008000u) return g_n64.sram[phys & 0x7FFFu];
    if (phys >= 0x04000000u && phys < 0x04001000u) return g_n64.sp_dmem[phys & 0xFFFu];
    if (phys >= 0x04001000u && phys < 0x04002000u) return g_n64.sp_imem[phys & 0xFFFu];
    if (phys >= 0x1FC007C0u && phys < 0x1FC00800u) return g_n64.pif_ram[phys - 0x1FC007C0u];
    if (phys >= 0x1FC00000u && phys < 0x1FC007C0u) return g_n64.pif_rom[phys - 0x1FC00000u];

    uint32_t w = mem_read_u32(vaddr & ~3u);
    return (uint8_t)((w >> ((3u - (phys & 3u)) * 8u)) & 0xFFu);
}

uint16_t mem_read_u16(uint32_t vaddr) {
    uint32_t phys = virt_to_phys(vaddr) & ~1u;
    if (phys + 1u < RDRAM_ALLOC_SIZE) return read_be16(g_n64.rdram, phys);
    if (phys >= 0x10000000u && phys < 0x1FC00000u) {
        uint32_t off = phys - 0x10000000u;
        return (g_n64.rom && off + 1u < g_n64.rom_info.rom_size) ? read_be16(g_n64.rom, off) : 0;
    }
    if (phys >= 0x08000000u && phys < 0x08008000u) return read_be16(g_n64.sram, phys & 0x7FFEu);
    if (phys >= 0x04000000u && phys < 0x04001000u) return read_be16(g_n64.sp_dmem, phys & 0xFFFu);
    if (phys >= 0x04001000u && phys < 0x04002000u) return read_be16(g_n64.sp_imem, phys & 0xFFFu);
    if (phys >= 0x1FC007C0u && phys < 0x1FC00800u) return read_be16(g_n64.pif_ram, phys - 0x1FC007C0u);
    return (uint16_t)(((uint16_t)mem_read_u8(vaddr) << 8) | mem_read_u8(vaddr + 1u));
}

uint32_t mem_read_u32(uint32_t vaddr) {
    uint32_t phys = virt_to_phys(vaddr) & ~3u;
    if (phys + 3u < RDRAM_ALLOC_SIZE) return read_be32(g_n64.rdram, phys);
    if (phys >= 0x10000000u && phys < 0x1FC00000u) {
        uint32_t off = phys - 0x10000000u;
        return (g_n64.rom && off + 3u < g_n64.rom_info.rom_size) ? read_be32(g_n64.rom, off) : 0;
    }
    if (phys >= 0x08000000u && phys < 0x08008000u) return read_be32(g_n64.sram, phys & 0x7FFCu);
    if (phys >= 0x04000000u && phys < 0x04001000u) return read_be32(g_n64.sp_dmem, phys & 0xFFFu);
    if (phys >= 0x04001000u && phys < 0x04002000u) return read_be32(g_n64.sp_imem, phys & 0xFFFu);
    if (phys >= 0x1FC007C0u && phys < 0x1FC00800u) return read_be32(g_n64.pif_ram, phys - 0x1FC007C0u);
    if (phys >= 0x1FC00000u && phys < 0x1FC007C0u) return read_be32(g_n64.pif_rom, phys - 0x1FC00000u);

    switch (phys & 0xFFF00000u) {
        case 0x04000000u: return sp_read32(phys);
        case 0x04100000u: return dpc_read32(phys);
        case 0x04300000u: return mi_read32(phys);
        case 0x04400000u: return vi_read32(phys);
        case 0x04500000u: return ai_read32(phys);
        case 0x04600000u: return pi_read32(phys);
        case 0x04700000u: return ri_read32(phys);
        case 0x04800000u: return si_read32(phys);
        default:
            dbg_trap_once(DBG_CAT_MMIO_R, phys, vaddr, 0u, "Unmapped Read32");
            return 0;
    }
}

uint64_t mem_read_u64(uint32_t vaddr) {
    uint32_t aligned = vaddr & ~7u;
    uint64_t hi = (uint64_t)mem_read_u32(aligned);
    uint64_t lo = (uint64_t)mem_read_u32(aligned + 4u);
    return (hi << 32) | lo;
}

void mem_write_u8(uint32_t vaddr, uint8_t val) {
    uint32_t phys = virt_to_phys(vaddr);
    if (phys < RDRAM_ALLOC_SIZE) {
        g_n64.rdram[phys] = val;
    } else if (phys >= 0x08000000u && phys < 0x08008000u) {
        g_n64.sram[phys & 0x7FFFu] = val;
        g_n64.sram_dirty = true;
    } else if (phys >= 0x04000000u && phys < 0x04001000u) {
        g_n64.sp_dmem[phys & 0xFFFu] = val;
    } else if (phys >= 0x04001000u && phys < 0x04002000u) {
        g_n64.sp_imem[phys & 0xFFFu] = val;
    } else if (phys >= 0x1FC007C0u && phys < 0x1FC00800u) {
        g_n64.pif_ram[phys - 0x1FC007C0u] = val;
    }
}

void mem_write_u16(uint32_t vaddr, uint16_t val) {
    uint32_t phys = virt_to_phys(vaddr) & ~1u;
    if (phys + 1u < RDRAM_ALLOC_SIZE) {
        write_be16(g_n64.rdram, phys, val);
    } else if (phys >= 0x08000000u && phys < 0x08008000u) {
        write_be16(g_n64.sram, phys & 0x7FFEu, val);
        g_n64.sram_dirty = true;
    } else if (phys >= 0x04000000u && phys < 0x04001000u) {
        write_be16(g_n64.sp_dmem, phys & 0xFFFu, val);
    } else if (phys >= 0x04001000u && phys < 0x04002000u) {
        write_be16(g_n64.sp_imem, phys & 0xFFFu, val);
    } else if (phys >= 0x1FC007C0u && phys < 0x1FC00800u) {
        write_be16(g_n64.pif_ram, phys - 0x1FC007C0u, val);
    }
}

void mem_write_u32(uint32_t vaddr, uint32_t val) {
    uint32_t phys = virt_to_phys(vaddr) & ~3u;
    if (phys + 3u < RDRAM_ALLOC_SIZE) {
        write_be32(g_n64.rdram, phys, val);
        return;
    }
    if (phys >= 0x08000000u && phys < 0x08008000u) {
        write_be32(g_n64.sram, phys & 0x7FFCu, val);
        g_n64.sram_dirty = true;
        return;
    }
    if (phys >= 0x04000000u && phys < 0x04001000u) {
        write_be32(g_n64.sp_dmem, phys & 0xFFFu, val);
        return;
    }
    if (phys >= 0x04001000u && phys < 0x04002000u) {
        write_be32(g_n64.sp_imem, phys & 0xFFFu, val);
        return;
    }
    if (phys >= 0x1FC007C0u && phys < 0x1FC00800u) {
        write_be32(g_n64.pif_ram, phys - 0x1FC007C0u, val);
        return;
    }

    switch (phys & 0xFFF00000u) {
        case 0x04000000u: sp_write32(phys, val);  break;
        case 0x04100000u: dpc_write32(phys, val); break;
        case 0x04300000u: mi_write32(phys, val);  break;
        case 0x04400000u: vi_write32(phys, val);  break;
        case 0x04500000u: ai_write32(phys, val);  break;
        case 0x04600000u: pi_write32(phys, val);  break;
        case 0x04700000u: ri_write32(phys, val);  break;
        case 0x04800000u: si_write32(phys, val);  break;
    }
}

void mem_write_u64(uint32_t vaddr, uint64_t val) {
    uint32_t aligned = vaddr & ~7u;
    mem_write_u32(aligned,      (uint32_t)(val >> 32));
    mem_write_u32(aligned + 4u, (uint32_t)(val & 0xFFFFFFFFu));
}