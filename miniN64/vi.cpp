#include "n64.h"

static bool s_vi_origin_logged = false;

void vi_reset(void) {
    g_n64.vi_frame_count = 0;
    /* NWR: 260,000 * 3 = 780,000Æ½/ÇÁ·¹ÀÓ, ±× ¿Ü: 390,000 * 2 = 780,000Æ½/ÇÁ·¹ÀÓ */
    g_n64.insts_per_frame = (strncmp(g_n64.rom_info.game_id, "NWR", 3) == 0) ? 260000u : 390000u;
    s_vi_origin_logged = false;
}

void vi_run_one_frame(void) {
    const uint32_t SLICES = 64u;
    uint32_t insts_per_slice = g_n64.insts_per_frame / SLICES;
    uint32_t max_line = (g_n64.vi_vsync > 100u && g_n64.vi_vsync <= 700u)
                            ? (g_n64.vi_vsync & 0x3FEu)
                            : 524u;

    int32_t prev_line = -1;
    bool intr_fired = false;

    for (uint32_t s = 0; s < SLICES; s++) {
        uint32_t cur_line = ((s * max_line) / (SLICES - 1u)) & 0x3FEu;
        g_n64.vi_current = cur_line;

        uint32_t target_line = g_n64.vi_intr & 0x3FEu;
        if (!intr_fired && target_line <= max_line) {
            if (prev_line < (int32_t)target_line && cur_line >= target_line) {
                mi_set_interrupt(MI_INTR_VI);
                intr_fired = true;
            }
        }

        cpu_run_slice(insts_per_slice);
        ai_step_slice(SLICES);
        if (g_n64.bp_hit) return;
        prev_line = (int32_t)cur_line;
    }

    g_n64.vi_frame_count++;

    if (!s_vi_origin_logged && g_n64.vi_origin != 0u) {
        s_vi_origin_logged = true;
        printf("[VI] Framebuffer active! Origin=0x%08X Width=%u Status=0x%08X\n",
               g_n64.vi_origin, g_n64.vi_width, g_n64.vi_status);
    }
}