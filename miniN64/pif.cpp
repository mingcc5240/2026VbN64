#include "n64.h"

/* SDL2 물리 스캔코드 상수 (한/영 입력기와 무관) */
enum {
    SC_A = 4,  SC_C = 6,  SC_D = 7,  SC_E = 8,  SC_F = 9,
    SC_G = 10, SC_H = 11, SC_I = 12, SC_J = 13, SC_K = 14,
    SC_L = 15, SC_Q = 20, SC_S = 22, SC_T = 23, SC_W = 26,
    SC_X = 27, SC_Z = 29, SC_RETURN = 40,
    SC_RIGHT = 79, SC_LEFT = 80, SC_DOWN = 81, SC_UP = 82
};

static bool s_key_down[512];

static void update_pad_state(void) {
    uint8_t b_hi = 0, b_lo = 0;
    int sx = 0, sy = 0;

    /* Byte 0: A(7), B(6), Z(5), Start(4), D-Up(3), D-Down(2), D-Left(1), D-Right(0) */
    if (s_key_down[SC_X])      b_hi |= 0x80u;
    if (s_key_down[SC_C])      b_hi |= 0x40u;
    if (s_key_down[SC_Z])      b_hi |= 0x20u;
    if (s_key_down[SC_RETURN]) b_hi |= 0x10u;
    if (s_key_down[SC_T])      b_hi |= 0x08u;
    if (s_key_down[SC_G])      b_hi |= 0x04u;
    if (s_key_down[SC_F])      b_hi |= 0x02u;
    if (s_key_down[SC_H])      b_hi |= 0x01u;

    /* Byte 1: 0(7), 0(6), L(5), R(4), C-Up(3), C-Down(2), C-Left(1), C-Right(0) */
    if (s_key_down[SC_Q]) b_lo |= 0x20u;
    if (s_key_down[SC_E]) b_lo |= 0x10u;
    if (s_key_down[SC_W] || s_key_down[SC_I]) b_lo |= 0x08u;
    if (s_key_down[SC_S] || s_key_down[SC_K]) b_lo |= 0x04u;
    if (s_key_down[SC_A] || s_key_down[SC_J]) b_lo |= 0x02u;
    if (s_key_down[SC_D] || s_key_down[SC_L]) b_lo |= 0x01u;

    /* 아날로그 스틱 (-80 ~ +80) */
    if (s_key_down[SC_RIGHT]) sx += 80;
    if (s_key_down[SC_LEFT])  sx -= 80;
    if (s_key_down[SC_UP])    sy += 80;
    if (s_key_down[SC_DOWN])  sy -= 80;

    g_n64.pad_btn_hi  = b_hi;
    g_n64.pad_btn_lo  = b_lo;
    g_n64.pad_stick_x = (int8_t)sx;
    g_n64.pad_stick_y = (int8_t)sy;
}

void pif_reset(void) {
    memset(g_n64.eeprom, 0xFF, EEPROM_MAX_SIZE);
    memset(s_key_down, 0, sizeof(s_key_down));
    g_n64.pad_btn_hi = 0;
    g_n64.pad_btn_lo = 0;
    g_n64.pad_stick_x = 0;
    g_n64.pad_stick_y = 0;
    g_n64.eeprom_dirty = false;
    g_n64.pif_packet_count = 0;
}

void pif_handle_key_event(int scancode, bool is_down) {
    if (scancode >= 0 && scancode < 512) {
        s_key_down[scancode] = is_down;
        update_pad_state();
    }
}

void pif_clear_keys(void) {
    memset(s_key_down, 0, sizeof(s_key_down));
    update_pad_state();
}

void pif_load_eeprom(const char *file_path) {
    strncpy(g_n64.eeprom_path, file_path, sizeof(g_n64.eeprom_path) - 1);
    g_n64.eeprom_path[sizeof(g_n64.eeprom_path) - 1] = '\0';

    FILE *fp = fopen(file_path, "rb");
    if (!fp) return;
    size_t need = g_n64.rom_info.use_eeprom_16k ? 2048u : 512u;
    fread(g_n64.eeprom, 1, need, fp);
    fclose(fp);
}

void pif_save_eeprom(void) {
    if (!g_n64.eeprom_dirty || g_n64.eeprom_path[0] == '\0') return;
    FILE *fp = fopen(g_n64.eeprom_path, "wb");
    if (!fp) return;
    size_t sz = g_n64.rom_info.use_eeprom_16k ? 2048u : 512u;
    fwrite(g_n64.eeprom, 1, sz, fp);
    fclose(fp);
    g_n64.eeprom_dirty = false;
}

/* --- X-Scale CIC-NUS-6105 챌린지-응답 (젤다 OoT / MM 필수) --- */
static void pif_challenge_6105(void) {
    static const uint8_t lut0[16] = {
        0x4, 0x7, 0xA, 0x7, 0xE, 0x5, 0xE, 0x1,
        0xC, 0xF, 0x8, 0xF, 0x6, 0x3, 0x6, 0x9
    };
    static const uint8_t lut1[16] = {
        0x4, 0x1, 0xA, 0x7, 0xE, 0x5, 0xE, 0x1,
        0xC, 0x9, 0x8, 0x5, 0x6, 0x3, 0xC, 0x9
    };

    uint8_t chl[30], rsp[30];
    memset(rsp, 0, sizeof(rsp));

    for (int i = 0; i < 15; i++) {
        uint8_t b = g_n64.pif_ram[0x30 + i];
        chl[i * 2]     = (b >> 4) & 0x0Fu;
        chl[i * 2 + 1] = b & 0x0Fu;
    }

    uint8_t key = 0x0Bu;
    bool use_lut1 = false;

    for (int i = 0; i < 28; i++) {
        uint8_t r = (uint8_t)((key + 5u * chl[i]) & 0x0Fu);
        rsp[i] = r;
        key = use_lut1 ? lut1[r] : lut0[r];

        uint8_t sgn1 = (r >> 3) & 1u;
        uint8_t mag  = sgn1 ? ((uint8_t)(~r) & 7u) : (r & 7u);
        uint8_t modv = ((mag % 3u) == 1u) ? sgn1 : (uint8_t)(1u - sgn1);

        if (use_lut1) {
            if (r == 0x1u || r == 0x9u) modv = 1u;
            if (r == 0xBu || r == 0xEu) modv = 0u;
        }
        use_lut1 = (modv == 1u);
    }

    g_n64.pif_ram[0x2E] = 0;
    g_n64.pif_ram[0x2F] = 0;
    for (int i = 0; i < 15; i++) {
        g_n64.pif_ram[0x30 + i] = (uint8_t)((rsp[i * 2] << 4) | rsp[i * 2 + 1]);
    }
}

static void handle_controller0(uint8_t cmd, uint32_t rx_off, uint32_t rx_len, uint32_t rx_byte_idx) {
    switch (cmd) {
        case 0x00u:
        case 0xFFu: /* Status / Reset: 표준 컨트롤러(0x0500), 팩 미장착(0x02) */
            if (rx_len >= 3u) {
                g_n64.pif_ram[rx_off]     = 0x05u;
                g_n64.pif_ram[rx_off + 1] = 0x00u;
                g_n64.pif_ram[rx_off + 2] = 0x02u;
            }
            break;
        case 0x01u: /* Read Button & Analog Stick */
            if (rx_len >= 4u) {
                g_n64.pif_ram[rx_off]     = g_n64.pad_btn_hi;
                g_n64.pif_ram[rx_off + 1] = g_n64.pad_btn_lo;
                g_n64.pif_ram[rx_off + 2] = (uint8_t)g_n64.pad_stick_x;
                g_n64.pif_ram[rx_off + 3] = (uint8_t)g_n64.pad_stick_y;
            }
            break;
        default:
            g_n64.pif_ram[rx_byte_idx] |= 0x80u;
            dbg_trap_once(DBG_CAT_PIF, (0u << 8) | cmd, rx_len, 0u, "Ctrl0 Unimpl Cmd");
            break;
    }
}

static void handle_eeprom(uint8_t cmd, uint32_t cmd_off, uint32_t rx_off,
                          uint32_t tx_len, uint32_t rx_len, uint32_t rx_byte_idx,
                          bool allow_write) {
    uint32_t blk_mask = g_n64.rom_info.use_eeprom_16k ? 0xFFu : 0x3Fu;

    switch (cmd) {
        case 0x00u:
        case 0xFFu: /* 4Kbit(00 80 00) / 16Kbit(00 C0 00) */
            if (rx_len >= 3u) {
                g_n64.pif_ram[rx_off]     = 0x00u;
                g_n64.pif_ram[rx_off + 1] = g_n64.rom_info.use_eeprom_16k ? 0xC0u : 0x80u;
                g_n64.pif_ram[rx_off + 2] = 0x00u;
            }
            break;
        case 0x04u: /* Read Block (8바이트) */
            if (tx_len >= 2u && rx_len >= 8u) {
                uint32_t blk = g_n64.pif_ram[cmd_off + 1] & blk_mask;
                memcpy(g_n64.pif_ram + rx_off, g_n64.eeprom + blk * 8u, 8u);
            }
            break;
        case 0x05u: /* Write Block (8바이트) */
            if (tx_len >= 10u) {
                if (allow_write) {
                    uint32_t blk = g_n64.pif_ram[cmd_off + 1] & blk_mask;
                    memcpy(g_n64.eeprom + blk * 8u, g_n64.pif_ram + cmd_off + 2u, 8u);
                    g_n64.eeprom_dirty = true;
                }
                if (rx_len >= 1u) g_n64.pif_ram[rx_off] = 0u;
            }
            break;
        default:
            g_n64.pif_ram[rx_byte_idx] |= 0x80u;
            dbg_trap_once(DBG_CAT_PIF, (0u << 8) | cmd, rx_len, 0u, "Ctrl0 Unimpl Cmd");
            break;
    }
}

static void pif_process_joybus(bool allow_write) {
    uint32_t i = 0, channel = 0;
    g_n64.pif_packet_count++;

    while (i < 63u) {
        uint8_t tx = g_n64.pif_ram[i];
        if (tx == 0xFEu) {
            break;
        } else if (tx == 0xFFu || tx == 0xFDu) {
            i++;
        } else if (tx == 0x00u) {
            channel++;
            i++;
        } else {
            if (i + 1u >= 63u) break;
            uint32_t tx_len = tx & 0x3Fu;
            uint8_t  rx     = g_n64.pif_ram[i + 1u];
            uint32_t rx_len = rx & 0x3Fu;

            uint32_t cmd_off = i + 2u;
            uint32_t rx_off  = i + 2u + tx_len;
            if (rx_off + rx_len > 63u) break;

            if (tx_len > 0u) {
                uint8_t cmd = g_n64.pif_ram[cmd_off];
                switch (channel) {
                    case 0:
                        handle_controller0(cmd, rx_off, rx_len, i + 1u);
                        break;
                    case 4:
                        if (g_n64.rom_info.use_sram) {
                            g_n64.pif_ram[i + 1u] = rx | 0x80u;
                        } else {
                            handle_eeprom(cmd, cmd_off, rx_off, tx_len, rx_len, i + 1u, allow_write);
                        }
                        break;
                    default:
                        g_n64.pif_ram[i + 1u] = rx | 0x80u;
                        break;
                }
            }

            channel++;
            i = rx_off + rx_len;
        }
    }
}

void pif_on_write_64b(void) {
    uint8_t ctrl = g_n64.pif_ram[63];

    if (ctrl & 0x02u) {
        pif_challenge_6105();
        g_n64.pif_ram[63] = 0;
        return;
    }
    if (ctrl & 0x08u) {
        g_n64.pif_ram[63] = 0;
        return;
    }
    if (ctrl & 0x20u) {
        g_n64.pif_ram[63] |= 0x80u;
        return;
    }
    if (ctrl & 0x01u) {
        pif_process_joybus(true);
        g_n64.pif_ram[63] = 0;
    }
}

void pif_on_read_64b(void) {
    pif_process_joybus(false);
}