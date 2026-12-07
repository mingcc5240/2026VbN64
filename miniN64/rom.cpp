#include "n64.h"

static uint32_t s_crc32_table[256];
static bool     s_crc32_ready = false;

static void init_crc32_table(void) {
    if (s_crc32_ready) return;
    for (uint32_t i = 0; i < 256; i++) {
        uint32_t c = i;
        for (int j = 0; j < 8; j++) {
            c = (c & 1u) ? ((c >> 1) ^ 0xEDB88320u) : (c >> 1);
        }
        s_crc32_table[i] = c;
    }
    s_crc32_ready = true;
}

static uint32_t calc_crc32(const uint8_t *buf, uint32_t start_off, uint32_t length) {
    init_crc32_table();
    uint32_t crc = 0xFFFFFFFFu;
    for (uint32_t i = 0; i < length; i++) {
        uint8_t idx = (uint8_t)((crc ^ buf[start_off + i]) & 0xFFu);
        crc = (crc >> 8) ^ s_crc32_table[idx];
    }
    return ~crc;
}

static void detect_cic_chip(void) {
    uint32_t crc = calc_crc32(g_n64.rom, 0x40u, 0xFC0u);
    N64RomHeader *info = &g_n64.rom_info;

    switch (crc) {
        case 0x6170A4A1u: info->cic_type = 6101; info->cic_seed = 0x3Fu; break;
        case 0x90BB6CB5u: info->cic_type = 6102; info->cic_seed = 0x3Fu; break;
        case 0x0B050EE0u: info->cic_type = 6103; info->cic_seed = 0x78u; break;
        case 0x98BC2C86u: info->cic_type = 6105; info->cic_seed = 0x91u; break;
        case 0xACC8580Au: info->cic_type = 6106; info->cic_seed = 0x85u; break;
        default:
            if (strncmp(info->game_id, "CZL", 3) == 0 || strncmp(info->game_id, "NZS", 3) == 0) {
                info->cic_type = 6105;
                info->cic_seed = 0x91u;
            } else {
                info->cic_type = 6102;
                info->cic_seed = 0x3Fu;
            }
            break;
    }
}

void rom_free(void) {
    if (g_n64.rom) {
        free(g_n64.rom);
        g_n64.rom = NULL;
    }
    memset(&g_n64.rom_info, 0, sizeof(g_n64.rom_info));
}

bool rom_load(const char *file_path) {
    FILE *fp = fopen(file_path, "rb");
    if (!fp) {
        fprintf(stderr, "[ROM] Failed to open: %s\n", file_path);
        return false;
    }

    fseek(fp, 0, SEEK_END);
    long flen = ftell(fp);
    fseek(fp, 0, SEEK_SET);
    if (flen < 0x1000) {
        fclose(fp);
        return false;
    }

    rom_free();
    g_n64.rom = (uint8_t *)malloc((size_t)flen);
    if (!g_n64.rom) {
        fclose(fp);
        return false;
    }

    if (fread(g_n64.rom, 1, (size_t)flen, fp) != (size_t)flen) {
        fclose(fp);
        rom_free();
        return false;
    }
    fclose(fp);

    uint32_t rom_size = (uint32_t)flen;
    N64RomHeader *info = &g_n64.rom_info;

    /* 매직 바이트 판별 및 Big-Endian(.z64) 정규화 */
    if (g_n64.rom[0] == 0x80 && g_n64.rom[1] == 0x37 &&
        g_n64.rom[2] == 0x12 && g_n64.rom[3] == 0x40) {
        strcpy(info->format_name, "Z64 (Big-Endian)");
    } else if (g_n64.rom[0] == 0x37 && g_n64.rom[1] == 0x80 &&
               g_n64.rom[2] == 0x40 && g_n64.rom[3] == 0x12) {
        strcpy(info->format_name, "V64 (Byte-Swapped -> Z64)");
        for (uint32_t i = 0; i + 1 < rom_size; i += 2) {
            uint8_t t = g_n64.rom[i];
            g_n64.rom[i] = g_n64.rom[i + 1];
            g_n64.rom[i + 1] = t;
        }
    } else if (g_n64.rom[0] == 0x40 && g_n64.rom[1] == 0x12 &&
               g_n64.rom[2] == 0x37 && g_n64.rom[3] == 0x80) {
        strcpy(info->format_name, "N64 (Little-Endian -> Z64)");
        for (uint32_t i = 0; i + 3 < rom_size; i += 4) {
            uint8_t t0 = g_n64.rom[i],     t1 = g_n64.rom[i + 1];
            uint8_t t2 = g_n64.rom[i + 2], t3 = g_n64.rom[i + 3];
            g_n64.rom[i]     = t3; g_n64.rom[i + 1] = t2;
            g_n64.rom[i + 2] = t1; g_n64.rom[i + 3] = t0;
        }
    } else {
        fprintf(stderr, "[ROM] Invalid N64 ROM header.\n");
        rom_free();
        return false;
    }

    info->rom_size    = rom_size;
    info->entry_point = read_be32(g_n64.rom, 0x08u);
    info->crc1        = read_be32(g_n64.rom, 0x10u);
    info->crc2        = read_be32(g_n64.rom, 0x14u);

    /* 타이틀 문자열 추출 및 끝 공백 제거 */
    int len = 0;
    for (uint32_t i = 0x20u; i <= 0x33u; i++) {
        uint8_t ch = g_n64.rom[i];
        info->title[len++] = (ch >= 32 && ch <= 126) ? (char)ch : ' ';
    }
    while (len > 0 && info->title[len - 1] == ' ') len--;
    info->title[len] = '\0';

    info->game_id[0] = (char)g_n64.rom[0x3Bu];
    info->game_id[1] = (char)g_n64.rom[0x3Cu];
    info->game_id[2] = (char)g_n64.rom[0x3Du];
    info->game_id[3] = (char)g_n64.rom[0x3Eu];
    info->game_id[4] = '\0';
    info->country_code = (char)g_n64.rom[0x3Eu];

    detect_cic_chip();

    info->use_sram =
        strncmp(info->game_id, "CZL", 3) == 0 ||
        strncmp(info->game_id, "NZL", 3) == 0 ||
        strncmp(info->game_id, "CFZ", 3) == 0 ||
        strncmp(info->game_id, "NAL", 3) == 0 ||
        strncmp(info->game_id, "NRE", 3) == 0;

    info->needs_expansion_pak =
        strncmp(info->game_id, "NZS", 3) == 0 ||
        strncmp(info->game_id, "NDO", 3) == 0 ||
        strncmp(info->game_id, "NPD", 3) == 0;

    info->use_eeprom_16k =
        strncmp(info->game_id, "NRZ", 3) == 0 ||
        strncmp(info->game_id, "NDO", 3) == 0 ||
        strncmp(info->game_id, "NPD", 3) == 0 ||
        strncmp(info->game_id, "NYK", 3) == 0 ||
        strncmp(info->game_id, "NSI", 3) == 0 ||
        strncmp(info->game_id, "NMW", 3) == 0 ||
        strncmp(info->game_id, "NB7", 3) == 0;

    printf("[ROM] %s | ID=%s | CIC-%u (Seed=0x%02X) | %uMB | SRAM=%d | EEP16K=%d\n",
           info->title, info->game_id, info->cic_type, info->cic_seed,
           rom_size / (1024u * 1024u), info->use_sram ? 1 : 0, info->use_eeprom_16k ? 1 : 0);
    return true;
}