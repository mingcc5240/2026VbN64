#define SDL_MAIN_HANDLED
#include "n64.h"
#include <SDL.h>
#include <SDL_opengl.h>

#ifdef _WIN32
#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <commdlg.h>
#pragma comment(lib, "opengl32.lib")
#pragma comment(lib, "comdlg32.lib")
#endif

static SDL_Window       *s_window = NULL;
static SDL_GLContext     s_gl_ctx = NULL;
static SDL_AudioDeviceID s_audio_dev = 0;

static bool s_app_running = true;
static bool s_rom_loaded  = false;
static bool s_emu_paused  = false;
static bool s_limit_60fps = true;
static bool s_reset_pacing = true;
static char s_current_rom_path[512] = { 0 };

static int s_save_slot = 0;

/* --- SDL2 오디오 브릿지 (memory.c에서 호출) --- */
uint32_t sdl_get_queued_audio_bytes(void) {
    return s_audio_dev ? SDL_GetQueuedAudioSize(s_audio_dev) : 0u;
}

void sdl_clear_queued_audio(void) {
    if (s_audio_dev) SDL_ClearQueuedAudio(s_audio_dev);
}

void sdl_queue_audio_pcm(const int16_t *pcm, uint32_t byte_len) {
    if (s_audio_dev && byte_len > 0u) {
        SDL_QueueAudio(s_audio_dev, pcm, byte_len);
    }
}

void sdl_reopen_audio(int new_sample_rate) {
    if (new_sample_rate < 8000 || new_sample_rate > 48000) return;
    if (abs(new_sample_rate - g_n64.audio_sample_rate) < 100 && s_audio_dev != 0) return;

    if (s_audio_dev) {
        SDL_CloseAudioDevice(s_audio_dev);
        s_audio_dev = 0;
    }

    SDL_AudioSpec want, have;
    memset(&want, 0, sizeof(want));
    want.freq     = new_sample_rate;
    want.format   = AUDIO_S16LSB;
    want.channels = 2;
    want.samples = 512; //1024;

    s_audio_dev = SDL_OpenAudioDevice(NULL, 0, &want, &have, 0);
    if (s_audio_dev) {
        g_n64.audio_sample_rate = new_sample_rate;
        SDL_PauseAudioDevice(s_audio_dev, 0);
    }
}

/* --- OpenGL 기본 초기화 --- */
static void gl_init_renderer(int width, int height) {
    g_n64.win_width  = width;
    g_n64.win_height = height;
    g_n64.frame_rendered = false;

    glViewport(0, 0, width, height);
    glClearColor(0.0f, 0.0f, 0.0f, 1.0f);
    glClearDepth(1.0);
    glEnable(GL_DEPTH_TEST);
    glDepthFunc(GL_LEQUAL);
    glFrontFace(GL_CCW);
    glBlendFunc(GL_SRC_ALPHA, GL_ONE_MINUS_SRC_ALPHA);
    glTexEnvi(GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_MODULATE);
    glMatrixMode(GL_PROJECTION); glLoadIdentity();
    glMatrixMode(GL_MODELVIEW);  glLoadIdentity();
    glClear(GL_COLOR_BUFFER_BIT | GL_DEPTH_BUFFER_BIT);
}

static void make_save_path(const char *rom_path, const char *ext, char *out, size_t out_sz) {
    strncpy(out, rom_path, out_sz - 1);
    out[out_sz - 1] = '\0';
    char *dot   = strrchr(out, '.');
    char *slash = strrchr(out, '\\');
    char *fsl   = strrchr(out, '/');
    if (fsl > slash) slash = fsl;
    if (dot && (!slash || dot > slash)) *dot = '\0';
    strncat(out, ext, out_sz - strlen(out) - 1);
}

static void emu_save_current_data(void) {
    if (!s_rom_loaded) return;
    if (g_n64.rom_info.use_sram) sram_save();
    else pif_save_eeprom();
}

static bool emu_load_and_boot_rom(const char *rom_path) {
    emu_save_current_data();
    sdl_clear_queued_audio();

    if (!rom_load(rom_path)) return false;
    if (!boot_n64_hle())     return false;

    cpu_reset();
    pif_reset();
    sram_reset();

    char save_path[512];
    if (g_n64.rom_info.use_sram) {
        make_save_path(rom_path, ".sra", save_path, sizeof(save_path));
        sram_load(save_path);
    } else {
        make_save_path(rom_path, ".eep", save_path, sizeof(save_path));
        pif_load_eeprom(save_path);
    }

    rsp_reset();
    audio_hle_reset();
    f3d_reset();
    vi_reset();

    dbg_reset();

    glClearColor(0.0f, 0.0f, 0.0f, 1.0f);
    glClear(GL_COLOR_BUFFER_BIT | GL_DEPTH_BUFFER_BIT);
    SDL_GL_SwapWindow(s_window);

    strncpy(s_current_rom_path, rom_path, sizeof(s_current_rom_path) - 1);
    s_current_rom_path[sizeof(s_current_rom_path) - 1] = '\0';
    s_rom_loaded   = true;
    s_emu_paused   = false;
    s_reset_pacing = true;
    return true;
}

static bool file_exists(const char *path) {
    FILE *fp = fopen(path, "rb");
    if (!fp) return false;
    fclose(fp);
    return true;
}

#ifdef _WIN32
static bool show_rom_open_dialog(char *out_path, size_t out_sz) {
    OPENFILENAMEA ofn;
    memset(&ofn, 0, sizeof(ofn));
    out_path[0] = '\0';
    ofn.lStructSize = sizeof(ofn);
    ofn.lpstrFilter = "N64 ROM (*.z64;*.v64;*.n64)\0*.z64;*.v64;*.n64\0All Files (*.*)\0*.*\0";
    ofn.lpstrFile   = out_path;
    ofn.nMaxFile    = (DWORD)out_sz;
    ofn.lpstrTitle  = "Select N64 ROM";
    ofn.Flags       = OFN_FILEMUSTEXIST | OFN_HIDEREADONLY | OFN_NOCHANGEDIR;
    return GetOpenFileNameA(&ofn) != 0;
}
#endif

static void set_window_resolution(int w, int h) {
    SDL_SetWindowSize(s_window, w, h);
    SDL_SetWindowPosition(s_window, SDL_WINDOWPOS_CENTERED, SDL_WINDOWPOS_CENTERED);
    g_n64.win_width  = w;
    g_n64.win_height = h;
    glViewport(0, 0, w, h);
}

int main(int argc, char *argv[]) {
    SDL_SetMainReady();
    if (SDL_Init(SDL_INIT_VIDEO | SDL_INIT_AUDIO | SDL_INIT_TIMER) != 0) {
        fprintf(stderr, "SDL_Init failed: %s\n", SDL_GetError());
        return 1;
    }

    SDL_GL_SetAttribute(SDL_GL_DOUBLEBUFFER, 1);
    SDL_GL_SetAttribute(SDL_GL_DEPTH_SIZE, 24);

    s_window = SDL_CreateWindow("C99-N64 | Drag & Drop ROM or Ctrl+O",
                                SDL_WINDOWPOS_CENTERED, SDL_WINDOWPOS_CENTERED,
                                640, 480,
                                SDL_WINDOW_OPENGL | SDL_WINDOW_SHOWN | SDL_WINDOW_RESIZABLE);
    if (!s_window) {
        fprintf(stderr, "SDL_CreateWindow failed: %s\n", SDL_GetError());
        SDL_Quit();
        return 1;
    }

    s_gl_ctx = SDL_GL_CreateContext(s_window);
    if (!s_gl_ctx) {
        fprintf(stderr, "SDL_GL_CreateContext failed: %s\n", SDL_GetError());
        SDL_DestroyWindow(s_window);
        SDL_Quit();
        return 1;
    }
    SDL_GL_SetSwapInterval(0); /* 자체 60FPS 페이싱 사용 */

    gl_init_renderer(640, 480);
    f3d_reset();
    g_n64.audio_muted = false;
    sdl_reopen_audio(32000);

    /* 초기 롬 탐색: 명령행 인자 -> 기본 후보 파일 */
    if (argc >= 2 && file_exists(argv[1])) {
        emu_load_and_boot_rom(argv[1]);
    } else {
        static const char *candidates[] = {
            "rr64.z64", "sm64.z64", "waverace.z64", "oot.z64", "zelda.z64", "sm64.n64", "sm64.v64"
        };
        for (size_t i = 0; i < sizeof(candidates) / sizeof(candidates[0]); i++) {
            if (file_exists(candidates[i])) {
                emu_load_and_boot_rom(candidates[i]);
                break;
            }
        }
    }

    uint32_t last_stat_tick = SDL_GetTicks();
    double   next_frame_tick = (double)last_stat_tick;

    uint64_t perf_freq = SDL_GetPerformanceFrequency();
    uint64_t next_frame_perf = SDL_GetPerformanceCounter();

    uint32_t frames_since_stat = 0;

    while (s_app_running) {
        SDL_Event ev;
        while (SDL_PollEvent(&ev)) {
            switch (ev.type) {
                case SDL_QUIT:
                    s_app_running = false;
                    break;
                case SDL_WINDOWEVENT:
                    if (ev.window.event == SDL_WINDOWEVENT_SIZE_CHANGED) {
                        g_n64.win_width  = ev.window.data1;
                        g_n64.win_height = ev.window.data2;
                        glViewport(0, 0, g_n64.win_width, g_n64.win_height);
                    } else if (ev.window.event == SDL_WINDOWEVENT_FOCUS_LOST) {
                        pif_clear_keys();
                    }
                    break;
                case SDL_DROPFILE:
                    if (ev.drop.file) {
                        emu_load_and_boot_rom(ev.drop.file);
                        SDL_free(ev.drop.file);
                    }
                    break;
                case SDL_KEYDOWN:
                    if (ev.key.repeat) break;
                    if (ev.key.keysym.scancode == SDL_SCANCODE_ESCAPE) {
                        s_app_running = false;
                    } else if (ev.key.keysym.scancode == SDL_SCANCODE_F1) {
                        s_limit_60fps = !s_limit_60fps;
                        s_reset_pacing = true;
                    } else if (ev.key.keysym.scancode == SDL_SCANCODE_F2) {
                        g_n64.audio_muted = !g_n64.audio_muted;
                        if (g_n64.audio_muted) sdl_clear_queued_audio();
                    } else if (ev.key.keysym.scancode == SDL_SCANCODE_F3) {
                        g_n64.dump_next_dl = true;
                    } else if (ev.key.keysym.scancode == SDL_SCANCODE_F5) {
                        s_emu_paused = !s_emu_paused;
                        if (s_emu_paused) sdl_clear_queued_audio();
                        else s_reset_pacing = true;
                    } else if ((ev.key.keysym.mod & KMOD_CTRL) && ev.key.keysym.scancode == SDL_SCANCODE_R) {
                        if (s_current_rom_path[0]) emu_load_and_boot_rom(s_current_rom_path);
                    } else if (ev.key.keysym.scancode == SDL_SCANCODE_F4) {
                       dbg_dump_snapshot("Manual F4");
                    } else if (ev.key.keysym.scancode == SDL_SCANCODE_F6) {
                      dbg_audio_toggle_wav(g_n64.audio_sample_rate);
                    } else if (ev.key.keysym.scancode == SDL_SCANCODE_F7) {
                      dbg_toggle_trace(2000u);
                    }
                    else if (ev.key.keysym.scancode == SDL_SCANCODE_F8) {
                        g_dbg_audio_telemetry = !g_dbg_audio_telemetry;
                        printf("[DBG] Audio telemetry: %s\n", g_dbg_audio_telemetry ? "ON" : "OFF");
                    }
#ifdef _WIN32
                    else if ((ev.key.keysym.mod & KMOD_CTRL) && ev.key.keysym.scancode == SDL_SCANCODE_O) {
                        char path[512];
                        pif_clear_keys();
                        if (show_rom_open_dialog(path, sizeof(path))) emu_load_and_boot_rom(path);
                        s_reset_pacing = true;
                    }
#endif
                    else if (ev.key.keysym.scancode == SDL_SCANCODE_1) set_window_resolution(640, 480);
                    else if (ev.key.keysym.scancode == SDL_SCANCODE_2) set_window_resolution(800, 600);
                    else if (ev.key.keysym.scancode == SDL_SCANCODE_3) set_window_resolution(1024, 768);
                    else if (ev.key.keysym.scancode == SDL_SCANCODE_4) set_window_resolution(1280, 960);
                   
                   else if (ev.key.keysym.scancode == SDL_SCANCODE_F9) {
                        if (s_rom_loaded) savestate_save(s_current_rom_path, s_save_slot);
                   }
                   else if (ev.key.keysym.scancode == SDL_SCANCODE_F10) {
                       if (s_rom_loaded && savestate_load(s_current_rom_path, s_save_slot)) {
                          s_reset_pacing = true;
                       }
                   }
                   else if (ev.key.keysym.scancode == SDL_SCANCODE_F11) {
                        s_save_slot = (s_save_slot + 1) % 10;
                        printf("[SAVE] Active slot -> %d\n", s_save_slot);
                    }
                  else pif_handle_key_event((int)ev.key.keysym.scancode, true);
                    break;
                case SDL_KEYUP:
                    pif_handle_key_event((int)ev.key.keysym.scancode, false);
                    break;
            }
        }

        if (s_reset_pacing) {
            next_frame_perf = SDL_GetPerformanceCounter();
            s_reset_pacing = false;
        }
        //if (s_reset_pacing) {
        //    next_frame_tick = (double)SDL_GetTicks();
        //    s_reset_pacing = false;
       // }

        if (s_rom_loaded && !s_emu_paused) {
            vi_run_one_frame();
            dbg_audio_on_frame_tick(sdl_get_queued_audio_bytes());
            if ((g_n64.vi_frame_count % 120u) == 0u) {
                emu_save_current_data();
            }
            frames_since_stat++;

            if (g_n64.frame_rendered) {
                SDL_GL_SwapWindow(s_window);
                g_n64.frame_rendered = false;
            }

            if (s_limit_60fps) {
                double target_fps = (g_n64.vi_vsync > 600u) ? 50.0 : 59.94;
                next_frame_perf += (uint64_t)((double)perf_freq / target_fps);
                uint64_t now_perf = SDL_GetPerformanceCounter();
                if (next_frame_perf > now_perf) {
                    double rem_ms = (double)(next_frame_perf - now_perf) * 1000.0 / (double)perf_freq;
                    if (rem_ms > 2.0 && rem_ms < 40.0) SDL_Delay((uint32_t)(rem_ms - 1.5));
                    while (SDL_GetPerformanceCounter() < next_frame_perf) { /* 마지막 1.5ms 정밀 대기 */ }
                }
                else if ((double)(now_perf - next_frame_perf) * 1000.0 / (double)perf_freq > 50.0) {
                    next_frame_perf = now_perf;
                }
            }
            //if (s_limit_60fps) {
            //    next_frame_tick += 1000.0 / 60.0;
            //    uint32_t now = SDL_GetTicks();
            //    int wait_ms = (int)(next_frame_tick - (double)now);
            //    if (wait_ms > 1 && wait_ms < 40) SDL_Delay((uint32_t)wait_ms);
            //    else if (wait_ms < -50) next_frame_tick = (double)now;
            //}
        } else {
            SDL_Delay(16);
        }

        uint32_t now = SDL_GetTicks();
        if (now - last_stat_tick >= 500u) {
            if (s_rom_loaded) {
                float fps = (float)frames_since_stat * 1000.0f / (float)(now - last_stat_tick);
                const char *uc = (g_n64.gfx_ucode == UCODE_F3DEX2) ? "EX2" :
                                 (g_n64.gfx_ucode == UCODE_F3DEX)  ? "EX1" :
                                 (g_n64.gfx_ucode == UCODE_F3DWRUS)? "WRUS" : "F3D";
                char title[256];
                snprintf(title, sizeof(title),
                         "MiniN64 [%s %dx%d] %s | VI:%.1f | GFX:%u | AUD:%u | Tri:%u | AQ:%uKB | PC:0x%08X",
                         uc, g_n64.win_width, g_n64.win_height, g_n64.rom_info.title,
                         fps, g_n64.rsp_gfx_count, g_n64.rsp_aud_count, g_n64.f3d_tri_count,
                         sdl_get_queued_audio_bytes() / 1024u, g_n64.pc);
                SDL_SetWindowTitle(s_window, title);
            }
            frames_since_stat = 0;
            last_stat_tick = now;
        }
    }

    dbg_shutdown();
    emu_save_current_data();
    rom_free();
    if (s_audio_dev) SDL_CloseAudioDevice(s_audio_dev);
    if (s_gl_ctx)    SDL_GL_DeleteContext(s_gl_ctx);
    if (s_window)    SDL_DestroyWindow(s_window);
    SDL_Quit();
    return 0;
}