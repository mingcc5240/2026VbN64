#ifndef N64_H
#define N64_H

#ifndef _CRT_SECURE_NO_WARNINGS
#define _CRT_SECURE_NO_WARNINGS
#endif

#include <stdint.h>
#include <stdbool.h>
#include <stddef.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>

/* --- 메모리 크기 상수 --- */
#define RDRAM_ALLOC_SIZE     0x00800000u  /* 내부 8MB 확보 */
#define RDRAM_REPORTED_SIZE  0x00400000u  /* 기본 OS 보고 4MB */
#define SP_DMEM_SIZE         0x00001000u
#define SP_IMEM_SIZE         0x00001000u
#define SRAM_SIZE            0x00008000u  /* 32KB SRAM */
#define PIF_ROM_SIZE         0x000007C0u
#define PIF_RAM_SIZE         0x00000040u
#define EEPROM_MAX_SIZE      2048u        /* 4Kbit(512B) / 16Kbit(2048B) */

/* --- MI 인터럽트 비트 --- */
#define MI_INTR_SP  0x01u
#define MI_INTR_SI  0x02u
#define MI_INTR_AI  0x04u
#define MI_INTR_VI  0x08u
#define MI_INTR_PI  0x10u
#define MI_INTR_DP  0x20u

/* --- RSP 태스크 / 마이크로코드 / 오디오 ABI 상수 --- */
#define M_GFXTASK   1u
#define M_AUDTASK   2u
#define M_VIDTASK   3u
#define M_JPGTASK   4u

#define UCODE_F3D     0u
#define UCODE_F3DEX   1u
#define UCODE_F3DEX2  2u
#define UCODE_F3DWRUS 3u

#define AUD_ABI_1     1u
#define AUD_ABI_2     2u

/* --- Big-Endian 메모리 유틸리티 (Strict-Aliasing 안전) --- */
static inline uint16_t read_be16(const uint8_t *buf, uint32_t off) {
    return (uint16_t)(((uint16_t)buf[off] << 8) | (uint16_t)buf[off + 1]);
}

static inline uint32_t read_be32(const uint8_t *buf, uint32_t off) {
    return ((uint32_t)buf[off]     << 24) |
           ((uint32_t)buf[off + 1] << 16) |
           ((uint32_t)buf[off + 2] <<  8) |
           ((uint32_t)buf[off + 3]);
}

static inline void write_be16(uint8_t *buf, uint32_t off, uint16_t v) {
    buf[off]     = (uint8_t)(v >> 8);
    buf[off + 1] = (uint8_t)(v & 0xFFu);
}

static inline void write_be32(uint8_t *buf, uint32_t off, uint32_t v) {
    buf[off]     = (uint8_t)(v >> 24);
    buf[off + 1] = (uint8_t)((v >> 16) & 0xFFu);
    buf[off + 2] = (uint8_t)((v >>  8) & 0xFFu);
    buf[off + 3] = (uint8_t)(v & 0xFFu);
}

/* --- 구조체 정의 --- */
typedef struct {
    char     format_name[32];
    char     title[24];
    char     game_id[5];
    char     country_code;
    uint32_t entry_point;
    uint32_t crc1;
    uint32_t crc2;
    uint32_t cic_type;
    uint32_t cic_seed;
    uint32_t rom_size;
    bool     use_sram;
    bool     use_eeprom_16k;
    bool     needs_expansion_pak;
} N64RomHeader;

typedef struct {
    uint32_t page_mask;
    uint32_t entry_hi;
    uint32_t entry_lo0;
    uint32_t entry_lo1;
} TLBEntry;

typedef struct {
    uint32_t task_type;
    uint32_t flags;
    uint32_t ucode_boot;
    uint32_t ucode_boot_size;
    uint32_t ucode;
    uint32_t ucode_size;
    uint32_t ucode_data;
    uint32_t ucode_data_size;
    uint32_t dram_stack;
    uint32_t dram_stack_size;
    uint32_t output_buff;
    uint32_t output_buff_size;
    uint32_t data_ptr;
    uint32_t data_size;
    uint32_t yield_data_ptr;
    uint32_t yield_data_size;
} N64OSTask;

/* --- 전역 N64 에뮬레이터 컨텍스트 (BSS 배치) --- */
typedef struct {
    /* ROM 및 세이브 */
    uint8_t     *rom;
    N64RomHeader rom_info;
    uint8_t      rdram[RDRAM_ALLOC_SIZE];
    uint8_t      sp_dmem[SP_DMEM_SIZE];
    uint8_t      sp_imem[SP_IMEM_SIZE];
    uint8_t      sram[SRAM_SIZE];
    uint8_t      pif_rom[PIF_ROM_SIZE];
    uint8_t      pif_ram[PIF_RAM_SIZE];
    uint8_t      eeprom[EEPROM_MAX_SIZE];

    uint32_t     reported_ram_size;
    char         sram_path[512];
    bool         sram_dirty;
    char         eeprom_path[512];
    bool         eeprom_dirty;

    /* 부트 초기값 */
    uint32_t     boot_pc;
    uint64_t     boot_gpr[32];
    uint32_t     boot_cp0[32];

    /* VR4300 CPU / COP0 / TLB */
    uint64_t     gpr[32];
    uint64_t     hi;
    uint64_t     lo;
    uint32_t     cp0[32];
    uint32_t     pc;
    uint32_t     next_pc;
    bool         next_delay_slot;
    uint32_t     ll_bit;
    TLBEntry     tlb[32];
    bool         tlb_has_entries;
    uint32_t     last_tlb;
    uint32_t     cpu_count_step;   /* 표준 +2 / 웨이브레이스 +3 */

    /* COP1 (FPU) */
    uint32_t     fpr_hi[32];
    uint32_t     fpr_lo[32];
    uint32_t     fcr0;
    uint32_t     fcr31;

    /* MMIO 레지스터 */
    uint32_t     mi_mode, mi_version, mi_intr, mi_intr_mask;
    bool         mi_pending;

    uint32_t     sp_mem_addr, sp_dram_addr, sp_rd_len, sp_wr_len;
    uint32_t     sp_status, sp_semaphore, sp_pc;
    uint32_t     sp_start_count;

    uint32_t     dpc_start, dpc_end, dpc_current, dpc_status;
    uint32_t     dpc_clock, dpc_buf_busy, dpc_pipe_busy, dpc_tmem;

    uint32_t     vi_status, vi_origin, vi_width, vi_intr, vi_current;
    uint32_t     vi_burst, vi_vsync, vi_hsync, vi_leap;
    uint32_t     vi_hstart, vi_vstart, vi_vburst, vi_xscale, vi_yscale;
    uint32_t     vi_frame_count;
    uint32_t     insts_per_frame;

    uint32_t     ai_dram_addr, ai_len, ai_control, ai_status;
    uint32_t     ai_dac_rate, ai_bit_rate;

    uint32_t ai_fifo_addr[2];
    uint32_t ai_fifo_len[2];
    int      ai_fifo_count;
    double   ai_byte_accum;


    uint32_t     pi_dram_addr, pi_cart_addr, pi_rd_len, pi_wr_len, pi_status;
    uint32_t     pi_bsd_dom1_lat, pi_bsd_dom1_pwd, pi_bsd_dom1_pgs, pi_bsd_dom1_rls;

    uint32_t     ri_regs[8];
    uint32_t     si_dram_addr, si_status;

    /* RSP / 그래픽 / 오디오 상태 */
    N64OSTask    last_task;
    uint32_t     rsp_gfx_count;
    uint32_t     rsp_aud_count;
    uint32_t     rsp_other_count;
    uint32_t     gfx_ucode;
    uint32_t     aud_abi;
    uint32_t     f3d_tri_count;
    bool         frame_rendered;
    bool         dump_next_dl;

    /* 입력 / 오디오 출력 설정 */
    uint8_t      pad_btn_hi;
    uint8_t      pad_btn_lo;
    int8_t       pad_stick_x;
    int8_t       pad_stick_y;
    uint32_t     pif_packet_count;
    int          win_width;
    int          win_height;
    int          audio_sample_rate;
    bool         audio_muted;

    /* 디버거 / 통계 */
    uint64_t     total_insts;
    uint32_t     exception_count;
    uint32_t     unknown_op_count;
    bool         bp_enabled;
    uint32_t     bp_addr;
    bool         bp_hit;
    bool         bp_skip_first;
    bool         break_on_unk;
    uint32_t     unk_log_pc[32];
    uint32_t     unk_log_inst[32];
    uint32_t     unk_log_count;
} N64State;

extern N64State g_n64;
void ai_step_slice(uint32_t slices_per_frame);
/* --- 모듈별 API 선언 --- */
/* rom.c */
bool     rom_load(const char *file_path);
void     rom_free(void);

/* memory.c */
void     sram_reset(void);
void     sram_load(const char *file_path);
void     sram_save(void);
void     mem_reset(void);
bool     boot_n64_hle(void);
uint32_t virt_to_phys(uint32_t vaddr);
void     mi_update_pending(void);
void     mi_set_interrupt(uint32_t mask);
void     mi_clear_interrupt(uint32_t mask);
bool     mi_has_pending_interrupt(void);
uint8_t  mem_read_u8(uint32_t vaddr);
uint16_t mem_read_u16(uint32_t vaddr);
uint32_t mem_read_u32(uint32_t vaddr);
uint64_t mem_read_u64(uint32_t vaddr);
void     mem_write_u8(uint32_t vaddr, uint8_t val);
void     mem_write_u16(uint32_t vaddr, uint16_t val);
void     mem_write_u32(uint32_t vaddr, uint32_t val);
void     mem_write_u64(uint32_t vaddr, uint64_t val);

/* cpu.c */
void     cpu_reset(void);
void     cpu_set_gpr32(uint32_t reg, uint32_t val);
void     cpu_set_gpr64(uint32_t reg, uint64_t val);
void     cpu_do_branch(bool taken, bool is_likely, uint32_t target);
void     cpu_raise_exception(uint32_t exc_code, uint32_t cur_pc, bool in_delay_slot, uint32_t cop_err);
void     cpu_check_interrupts(void);
void     cpu_run_slice(uint32_t inst_count);

/* fpu.c (2단계 구현 예정) */
void     fpu_reset(void);
void     fpu_ldc1(uint32_t ft, uint32_t addr);
void     fpu_sdc1(uint32_t ft, uint32_t addr);
void     cop1_execute(uint32_t inst);

/* pif.c (2단계 구현 예정) */
void     pif_reset(void);
void     pif_load_eeprom(const char *file_path);
void     pif_save_eeprom(void);
void     pif_on_write_64b(void);
void     pif_on_read_64b(void);
void     pif_handle_key_event(int scancode, bool is_down);
void     pif_clear_keys(void);

/* rsp_hle.c / rdp_f3d.c / audio_hle.c / vi.c (2~3단계 구현 예정) */
void     rsp_reset(void);
void     rsp_execute_task(void);
void     f3d_reset(void);
void     f3d_process_display_list(uint32_t start_addr);
void     audio_hle_reset(void);
void     audio_hle_process_list(uint32_t data_ptr, uint32_t data_size);
void     vi_reset(void);
void     vi_run_one_frame(void);

/* main_sdl2.c 오디오 브릿지 (3단계 구현 예정) */
uint32_t sdl_get_queued_audio_bytes(void);
void     sdl_clear_queued_audio(void);
void     sdl_queue_audio_pcm(const int16_t *pcm, uint32_t byte_len);
void     sdl_reopen_audio(int new_sample_rate);

/* savestate.cpp / 모듈별 상태 직렬화 */
bool savestate_save(const char* rom_path, int slot);
bool savestate_load(const char* rom_path, int slot);
void audio_hle_save_state(FILE* fp);
bool audio_hle_load_state(FILE* fp);
void f3d_save_state(FILE* fp);
bool f3d_load_state(FILE* fp);
void rsp_on_state_loaded(void);

#include "debug.h"
#endif /* N64_H */
