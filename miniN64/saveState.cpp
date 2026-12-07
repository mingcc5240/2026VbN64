#include "n64.h"

#define SS_MAGIC   0x34364E53u /* "SN64" */
#define SS_VERSION 1u

typedef struct {
    uint32_t magic;
    uint32_t version;
    uint32_t crc1;
    uint32_t crc2;
    uint32_t state_size;
} SaveStateHeader;

static void build_state_path(const char *rom_path, int slot, char *out, size_t out_sz) {
    strncpy(out, rom_path, out_sz - 1);
    out[out_sz - 1] = '\0';
    char *dot   = strrchr(out, '.');
    char *slash = strrchr(out, '\\');
    char *fsl   = strrchr(out, '/');
    if (fsl > slash) slash = fsl;
    if (dot && (!slash || dot > slash)) *dot = '\0';

    char ext[16];
    snprintf(ext, sizeof(ext), ".st%d", slot % 10);
    strncat(out, ext, out_sz - strlen(out) - 1);
}

bool savestate_save(const char *rom_path, int slot) {
    if (!rom_path || !rom_path[0] || !g_n64.rom) return false;

    char path[512];
    build_state_path(rom_path, slot, path, sizeof(path));

    FILE *fp = fopen(path, "wb");
    if (!fp) {
        fprintf(stderr, "[SAVE] Failed to create: %s\n", path);
        return false;
    }

    SaveStateHeader hdr;
    hdr.magic      = SS_MAGIC;
    hdr.version    = SS_VERSION;
    hdr.crc1       = g_n64.rom_info.crc1;
    hdr.crc2       = g_n64.rom_info.crc2;
    hdr.state_size = (uint32_t)sizeof(N64State);

    bool ok = (fwrite(&hdr, sizeof(hdr), 1, fp) == 1) &&
              (fwrite(&g_n64, sizeof(N64State), 1, fp) == 1);
    if (ok) {
        audio_hle_save_state(fp);
        f3d_save_state(fp);
    }
    fclose(fp);

    if (ok) printf("[SAVE] Saved Slot %d -> %s (VI=%u, PC=0x%08X)\n", slot, path, g_n64.vi_frame_count, g_n64.pc);
    return ok;
}

bool savestate_load(const char *rom_path, int slot) {
    if (!rom_path || !rom_path[0] || !g_n64.rom) return false;

    char path[512];
    build_state_path(rom_path, slot, path, sizeof(path));

    FILE *fp = fopen(path, "rb");
    if (!fp) {
        printf("[LOAD] Slot %d empty (%s)\n", slot, path);
        return false;
    }

    SaveStateHeader hdr;
    if (fread(&hdr, sizeof(hdr), 1, fp) != 1 ||
        hdr.magic != SS_MAGIC || hdr.version != SS_VERSION ||
        hdr.state_size != (uint32_t)sizeof(N64State)) {
        fprintf(stderr, "[LOAD] Invalid or incompatible state file: %s\n", path);
        fclose(fp);
        return false;
    }
    if (hdr.crc1 != g_n64.rom_info.crc1 || hdr.crc2 != g_n64.rom_info.crc2) {
        fprintf(stderr, "[LOAD] ROM CRC mismatch! Cannot load slot %d.\n", slot);
        fclose(fp);
        return false;
    }

    /* 힙 임시 버퍼로 안전 읽기 (스택 오버플로 및 실패 시 오염 방지) */
    N64State *tmp = (N64State *)malloc(sizeof(N64State));
    if (!tmp) {
        fclose(fp);
        return false;
    }
    if (fread(tmp, sizeof(N64State), 1, fp) != 1) {
        free(tmp);
        fclose(fp);
        return false;
    }

    /* 호스트 전용 포인터·경로·윈도우/오디오 설정 보존 */
    uint8_t     *saved_rom       = g_n64.rom;
    N64RomHeader saved_rom_info  = g_n64.rom_info;
    char         saved_sram_path[512];
    char         saved_eep_path[512];
    memcpy(saved_sram_path, g_n64.sram_path, sizeof(saved_sram_path));
    memcpy(saved_eep_path,  g_n64.eeprom_path, sizeof(saved_eep_path));
    int  saved_win_w     = g_n64.win_width;
    int  saved_win_h     = g_n64.win_height;
    int  saved_aud_rate  = g_n64.audio_sample_rate;
    bool saved_aud_muted = g_n64.audio_muted;

    memcpy(&g_n64, tmp, sizeof(N64State));
    free(tmp);

    g_n64.rom               = saved_rom;
    g_n64.rom_info          = saved_rom_info;
    memcpy(g_n64.sram_path,   saved_sram_path, sizeof(g_n64.sram_path));
    memcpy(g_n64.eeprom_path, saved_eep_path,  sizeof(g_n64.eeprom_path));
    g_n64.win_width         = saved_win_w;
    g_n64.win_height        = saved_win_h;
    g_n64.audio_sample_rate = saved_aud_rate;
    g_n64.audio_muted       = saved_aud_muted;
    g_n64.dump_next_dl      = false;
    g_n64.bp_hit            = false;

    bool ok = audio_hle_load_state(fp) && f3d_load_state(fp);
    fclose(fp);

    rsp_on_state_loaded();
    pif_clear_keys();
    sdl_clear_queued_audio();
    if (g_n64.ai_dac_rate > 0u) {
        int rate = (int)(48681812.0 / (double)(g_n64.ai_dac_rate + 1u));
        sdl_reopen_audio(rate);
    }

    printf("[LOAD] Loaded Slot %d <- %s (VI=%u, PC=0x%08X, ok=%d)\n",
           slot, path, g_n64.vi_frame_count, g_n64.pc, ok ? 1 : 0);
    return ok;
}