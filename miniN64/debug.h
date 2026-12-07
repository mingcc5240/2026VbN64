#ifndef N64_DEBUG_H
#define N64_DEBUG_H

#include <stdint.h>
#include <stdbool.h>

typedef enum {
    DBG_CAT_CPU = 0,
    DBG_CAT_COP0,
    DBG_CAT_FPU,
    DBG_CAT_TLB_MISS,
    DBG_CAT_MMIO_R,
    DBG_CAT_MMIO_W,
    DBG_CAT_PIF,
    DBG_CAT_F3D,
    DBG_CAT_AUD,
    DBG_CAT_RSP_TASK
} DbgCat;

/* 핫패스용 PC 링버퍼 (인라인 2줄, 성능 영향 극소) */
extern uint32_t g_dbg_pc_ring[64];
extern uint32_t g_dbg_pc_idx;
extern bool     g_dbg_trace_active;
extern bool     g_dbg_audio_telemetry;

static inline void dbg_record_pc(uint32_t pc) {
    g_dbg_pc_ring[g_dbg_pc_idx++ & 63u] = pc;
}

/* 수명주기 */
void dbg_reset(void);
void dbg_shutdown(void);

/* 유틸리티 & 지문 로거 */
uint32_t dbg_crc32(const uint8_t *buf, uint32_t len);
void dbg_log_ostask(uint32_t task_type,
                    uint32_t ucode_addr, uint32_t ucode_size,
                    uint32_t ucode_data_addr, uint32_t ucode_data_size,
                    uint32_t data_ptr, uint32_t data_size);

/* 중복제거 미구현/이상 트랩 */
void dbg_trap_once(DbgCat cat, uint32_t key, uint32_t v0, uint32_t v1, const char *note);

/* CPU/MMIO 트레이스 (F7) */
void dbg_toggle_trace(uint32_t max_lines);
void dbg_trace_line(const char *fmt, ...);

/* 오디오 텔레메트리 & WAV 덤프 (F6, F8) */
void dbg_audio_on_dacrate(uint32_t dac_reg, int calc_hz, int actual_hz);
void dbg_audio_on_push(const int16_t *pcm, uint32_t byte_len,
                       uint32_t queued_before, bool dropped, bool cleared);
void dbg_audio_on_frame_tick(uint32_t queued_now);
void dbg_audio_toggle_wav(int sample_rate);

/* 행(Hang)/상태 스냅샷 덤프 (F4) */
void dbg_dump_snapshot(const char *reason);

#endif /* N64_DEBUG_H */