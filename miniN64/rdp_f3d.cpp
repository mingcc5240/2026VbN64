#include "n64.h"
#include <math.h>
#include <SDL_opengl.h>

#ifndef GL_CLAMP_TO_EDGE
#define GL_CLAMP_TO_EDGE 0x812F
#endif
#ifndef GL_MIRRORED_REPEAT
#define GL_MIRRORED_REPEAT 0x8370
#endif

#ifndef GL_COMBINE
#define GL_COMBINE          0x8570
#define GL_COMBINE_RGB      0x8571
#define GL_COMBINE_ALPHA    0x8572
#define GL_INTERPOLATE      0x8575
#define GL_CONSTANT         0x8576
#define GL_PRIMARY_COLOR    0x8577
#define GL_SRC0_RGB         0x8580
#define GL_SRC1_RGB         0x8581
#define GL_SRC2_RGB         0x8582
#define GL_SRC0_ALPHA       0x8588
#define GL_SRC1_ALPHA       0x8589
#define GL_SRC2_ALPHA       0x858A
#define GL_OPERAND0_RGB     0x8590
#define GL_OPERAND1_RGB     0x8591
#define GL_OPERAND2_RGB     0x8592
#define GL_OPERAND0_ALPHA   0x8598
#define GL_OPERAND1_ALPHA   0x8599
#define GL_OPERAND2_ALPHA   0x859A
#endif

#define G_ZBUFFER            0x00000001u
#define G_SHADE              0x00000004u
#define G_LIGHTING           0x00020000u
#define G_TEXTURE_GEN        0x00040000u
#define G_TEXTURE_GEN_LINEAR 0x00080000u

#define G_CULL_FRONT_F3D     0x00001000u
#define G_CULL_BACK_F3D      0x00002000u
#define G_CULL_FRONT_EX2     0x00000200u
#define G_CULL_BACK_EX2      0x00000400u

#define INV_255              (1.0f / 255.0f)
#define TEX_CACHE_SIZE       1024

typedef struct { float m[16]; } Mtx44;

typedef struct {
    float cx, cy, cz, cw;
    float s_texel, t_texel;
    float r, g, b, a;
} F3DVertex;

typedef struct {
    float r, g, b;
    float dx, dy, dz;
} F3DLight;

typedef struct {
    uint32_t fmt, siz, line, tmem, palette;
    uint32_t cm_t, mask_t, shift_t;
    uint32_t cm_s, mask_s, shift_s;
    uint32_t uls, ult, lrs, lrt;
} RDPTile;


typedef struct {
    GLuint   gl_id;
    uint64_t hash_key;
    uint32_t fmt, siz, w, h, raw_w, raw_h, cm_s, cm_t, lut_mode;
    uint32_t last_used;
} TexCacheEntry;

/* --- 상태 변수 --- */
static uint32_t s_segments[16];
static uint32_t s_dl_stack[64];
static int      s_dl_stack_ptr;

static Mtx44    s_proj_mtx;
static Mtx44    s_mv_stack[32];
static int      s_mv_ptr;
static Mtx44    s_mvp_mtx;

static F3DVertex s_vtx[32];
static F3DLight  s_lights[8];
static int       s_num_lights;

static uint32_t s_geom_mode, s_other_mode_l, s_other_mode_h;
static uint32_t s_combine_hi, s_combine_lo, s_half1, s_half2;

/* 컴바이너 해석 캐시 */
static bool     s_comb_use_tex, s_comb_use_tex_a, s_comb_use_tex1_only, s_comb_use_both_tex;
static bool     s_comb_use_shade, s_comb_use_prim, s_comb_use_env;
static bool     s_comb_mul_prim, s_comb_mul_env;
static bool     s_comb_use_shade_a, s_comb_use_prim_a, s_comb_use_env_a;
static int      s_comb_tex_mode, s_comb_blend_src_a, s_comb_blend_src_b;
static bool     s_comb_blend_add_b;
static float    s_tex_env_color[4];
static int      s_comb_dual_mode, s_comb_dual_factor_src;

static bool     s_comb_blend_c_alpha;
static bool     s_comb_alpha_interp;
static int      s_comb_alpha_src_a, s_comb_alpha_src_b;

/* 컬러 레지스터 */
static uint32_t s_fill_color;
static float    s_prim_r, s_prim_g, s_prim_b, s_prim_a;
static float    s_env_r, s_env_g, s_env_b, s_env_a;
static float    s_fog_r, s_fog_g, s_fog_b, s_fog_a;

/* 이미지 / 텍스처 / TMEM / 캐시 */
static uint32_t s_color_img_addr, s_color_img_width, s_depth_img_addr;
static uint32_t s_timg_addr, s_timg_fmt, s_timg_siz, s_timg_width;

static bool     s_tex_on;
static uint32_t s_tex_tile;
static float    s_tex_scale_s, s_tex_scale_t;

static RDPTile  s_tiles[8];
static uint8_t  s_tmem[4096];
static int32_t  s_tmem_dxt[512];
static uint8_t  s_tlut_r[256], s_tlut_g[256], s_tlut_b[256], s_tlut_a[256];

static TexCacheEntry s_tex_cache[TEX_CACHE_SIZE];
static uint8_t  s_tex_rgba[512 * 512 * 4];
static uint32_t s_cache_use_counter;
static GLuint   s_active_tex_id;
static uint32_t s_active_tex_w, s_active_tex_h;
static bool     s_tile_cached[8];
static GLuint   s_tile_tex_id[8];
static uint32_t s_tile_tex_w[8], s_tile_tex_h[8];

/* 삼각형 배칭 */
static bool     s_in_tri_batch, s_batch_use_tex;
static int      s_batch_color_mode, s_batch_alpha_mode;
static float    s_batch_const_r, s_batch_const_g, s_batch_const_b, s_batch_const_a;
static float    s_batch_uls, s_batch_ult, s_batch_inv_w, s_batch_inv_h;
static float    s_batch_shift_s, s_batch_shift_t;

/* 뷰포트 / 깊이 / 시저 */
static float    s_vp_scale_x, s_vp_scale_y, s_vp_scale_z;
static float    s_vp_trans_x, s_vp_trans_y, s_vp_trans_z;
static float    s_logical_x, s_logical_y, s_logical_w, s_logical_h;
static float    s_prim_depth_z;
static bool     s_scissor_active;
static GLint    s_scissor_x, s_scissor_y;
static GLsizei  s_scissor_w, s_scissor_h;

/* OpenGL 상태 캐시 */
static bool     s_gl_state_valid, s_gl_last_is2d, s_gl_last_use_tex_a;
static bool     s_gl_last_flip_x, s_gl_last_flip_y;
static uint32_t s_gl_last_geom, s_gl_last_other_l, s_gl_last_other_h;
static bool     s_gl_vp_valid;
static GLint    s_gl_last_vp_x, s_gl_last_vp_y;
static GLsizei  s_gl_last_vp_w, s_gl_last_vp_h;

/* S2DEX2 배경 텍스처 캐시 */
static GLuint   s_bg_tex_id;
static uint8_t  s_bg_rgba[512 * 256 * 4];
static uint32_t s_bg_last_addr, s_bg_last_hash, s_bg_last_w, s_bg_last_h;

static void invalidate_all_tiles(void) {
    for (int i = 0; i < 8; i++) s_tile_cached[i] = false;
}

static void flush_tri_batch(void) {
    if (s_in_tri_batch) {
        glEnd();
        s_in_tri_batch = false;
    }
}

static void set_identity(Mtx44 *m) {
    memset(m->m, 0, sizeof(m->m));
    m->m[0] = m->m[5] = m->m[10] = m->m[15] = 1.0f;
}

static uint32_t seg_to_phys(uint32_t seg_addr) {
    if (seg_addr & 0x80000000u) return seg_addr & 0x1FFFFFFFu;
    uint32_t seg = (seg_addr >> 24) & 0xFu;
    return (s_segments[seg] + (seg_addr & 0xFFFFFFu)) & 0x7FFFFFu;
}

static float get_shift_scale(uint32_t shift) {
    if (shift == 0) return 1.0f;
    if (shift <= 10u) return 1.0f / (float)(1u << shift);
    return (float)(1u << (16u - shift));
}

static uint32_t next_pow2(uint32_t v) {
    uint32_t p = 1u;
    while (p < v && p < 512u) p <<= 1;
    return p;
}

/* --- Double 중간 정밀도 행렬 곱셈 (Single 오버플로 붕괴 차단) --- */
static void mul_mtx44(const Mtx44 *a, const Mtx44 *b, Mtx44 *dst) {
    Mtx44 tmp;
    for (int r = 0; r < 4; r++) {
        int r4 = r * 4;
        for (int c = 0; c < 4; c++) {
            double v = (double)a->m[r4 + 0] * (double)b->m[0 + c] +
                       (double)a->m[r4 + 1] * (double)b->m[4 + c] +
                       (double)a->m[r4 + 2] * (double)b->m[8 + c] +
                       (double)a->m[r4 + 3] * (double)b->m[12 + c];
            if (v >  1e30) v =  1e30;
            if (v < -1e30) v = -1e30;
            tmp.m[r4 + c] = (float)v;
        }
    }
    *dst = tmp;
}

static void update_mvp(void) {
    mul_mtx44(&s_mv_stack[s_mv_ptr], &s_proj_mtx, &s_mvp_mtx);
}

static void load_n64_matrix(uint32_t phys_addr, Mtx44 *dst) {
    if (phys_addr + 63u >= RDRAM_ALLOC_SIZE) { set_identity(dst); return; }
    uint32_t off_i = phys_addr, off_f = phys_addr + 32u;
    for (int i = 0; i < 16; i++) {
        int16_t  ip = (int16_t)read_be16(g_n64.rdram, off_i);
        uint16_t fp = read_be16(g_n64.rdram, off_f);
        dst->m[i] = (float)ip + (float)fp * (1.0f / 65536.0f);
        off_i += 2u; off_f += 2u;
    }
}

static void apply_matrix_op(uint32_t phys_addr, bool is_proj, bool is_load, bool is_push) {
    Mtx44 incoming;
    load_n64_matrix(phys_addr, &incoming);
    if (is_proj) {
        if (is_load) s_proj_mtx = incoming;
        else mul_mtx44(&incoming, &s_proj_mtx, &s_proj_mtx);
    } else {
        if (is_push && s_mv_ptr < 31) {
            s_mv_stack[s_mv_ptr + 1] = s_mv_stack[s_mv_ptr];
            s_mv_ptr++;
        }
        if (is_load) s_mv_stack[s_mv_ptr] = incoming;
        else mul_mtx44(&incoming, &s_mv_stack[s_mv_ptr], &s_mv_stack[s_mv_ptr]);
    }
    update_mvp();
}

void f3d_reset(void) {
    memset(s_segments, 0, sizeof(s_segments));
    memset(s_tmem, 0, sizeof(s_tmem));
    for (int i = 0; i < 512; i++) s_tmem_dxt[i] = -1;

    s_dl_stack_ptr = 0;
    s_mv_ptr = 0;
    set_identity(&s_proj_mtx);
    set_identity(&s_mv_stack[0]);
    set_identity(&s_mvp_mtx);

    s_geom_mode = s_other_mode_l = s_other_mode_h = 0;
    s_combine_hi = s_combine_lo = s_half1 = s_half2 = 0;
    s_comb_tex_mode = 0;
    s_num_lights = 1;
    s_color_img_addr = 0; s_color_img_width = 320;
    s_depth_img_addr = 0;
    s_tex_on = false; s_tex_tile = 0;
    s_tex_scale_s = s_tex_scale_t = 1.0f;

    s_prim_r = s_prim_g = s_prim_b = s_prim_a = 1.0f;
    s_env_r  = s_env_g  = s_env_b  = s_env_a  = 1.0f;
    s_fog_r  = s_fog_g  = s_fog_b  = 0.0f; s_fog_a = 1.0f;

    s_vp_scale_x = 160.0f; s_vp_scale_y = 120.0f; s_vp_scale_z = 511.0f;
    s_vp_trans_x = 160.0f; s_vp_trans_y = 120.0f; s_vp_trans_z = 511.0f;
    s_logical_x  = 0.0f;   s_logical_y  = 0.0f;
    s_logical_w  = 320.0f; s_logical_h  = 240.0f;
    s_prim_depth_z = 1.0f;
    s_scissor_active = false;

    s_cache_use_counter = 0;
    s_active_tex_id = 0;
    invalidate_all_tiles();
    s_in_tri_batch = false;
    s_gl_state_valid = false;
    s_gl_vp_valid = false;

    for (int i = 0; i < TEX_CACHE_SIZE; i++) {
        if (s_tex_cache[i].gl_id) {
            glDeleteTextures(1, &s_tex_cache[i].gl_id);
            s_tex_cache[i].gl_id = 0;
        }
        s_tex_cache[i].hash_key = 0;
        s_tex_cache[i].last_used = 0;
    }
    if (s_bg_tex_id) { glDeleteTextures(1, &s_bg_tex_id); s_bg_tex_id = 0; }
    s_bg_last_addr = 0xFFFFFFFFu;
    s_bg_last_hash = s_bg_last_w = s_bg_last_h = 0;
}

/* --- 뷰포트 및 렌더 상태 적용 (백미러 X반전 + Z_UPD=1 GL_ALWAYS + 미니맵 알파) --- */
static void apply_3d_viewport(void) {
    float vp_w = fabsf(s_vp_scale_x) * 2.0f;
    float vp_h = fabsf(s_vp_scale_y) * 2.0f;
    GLint gx, gy; GLsizei gw, gh;

    if (vp_w < 16.0f || vp_h < 16.0f) {
        gx = 0; gy = 0; gw = g_n64.win_width; gh = g_n64.win_height;
    } else {
        float vl = (s_vp_trans_x - fabsf(s_vp_scale_x)) - s_logical_x;
        float vt = (s_vp_trans_y - fabsf(s_vp_scale_y)) - s_logical_y;
        gx = (GLint)(vl * (float)g_n64.win_width / s_logical_w);
        gw = (GLsizei)(vp_w * (float)g_n64.win_width / s_logical_w);
        gh = (GLsizei)(vp_h * (float)g_n64.win_height / s_logical_h);
        gy = g_n64.win_height - (GLint)((vt + vp_h) * (float)g_n64.win_height / s_logical_h);
        if (gw < 16 || gh < 16) {
            gx = 0; gy = 0; gw = g_n64.win_width; gh = g_n64.win_height;
        }
    }

    if (s_gl_vp_valid && gx == s_gl_last_vp_x && gy == s_gl_last_vp_y &&
        gw == s_gl_last_vp_w && gh == s_gl_last_vp_h) return;

    s_gl_vp_valid = true;
    s_gl_last_vp_x = gx; s_gl_last_vp_y = gy;
    s_gl_last_vp_w = gw; s_gl_last_vp_h = gh;
    glViewport(gx, gy, gw, gh);

    double near_z = 0.0, far_z = 1.0;
    if (fabsf(s_vp_scale_z) > 0.1f) {
        near_z = ((double)s_vp_trans_z - (double)s_vp_scale_z) / 1023.0;
        far_z  = ((double)s_vp_trans_z + (double)s_vp_scale_z) / 1023.0;
        if (near_z < 0.0) near_z = 0.0; else if (near_z > 1.0) near_z = 1.0;
        if (far_z  < 0.0) far_z  = 0.0; else if (far_z  > 1.0) far_z  = 1.0;
    }
    glDepthRange(near_z, far_z);
}

static void apply_render_states(bool is_2d) {
    bool flip_x = (s_vp_scale_x < 0.0f);
    bool flip_y = (s_vp_scale_y < 0.0f);

    if (s_gl_state_valid && is_2d == s_gl_last_is2d && s_geom_mode == s_gl_last_geom &&
        s_other_mode_l == s_gl_last_other_l && s_other_mode_h == s_gl_last_other_h &&
        s_comb_use_tex_a == s_gl_last_use_tex_a &&
        flip_x == s_gl_last_flip_x && flip_y == s_gl_last_flip_y) return;

    s_gl_state_valid   = true;
    s_gl_last_is2d     = is_2d;
    s_gl_last_geom     = s_geom_mode;
    s_gl_last_other_l  = s_other_mode_l;
    s_gl_last_other_h  = s_other_mode_h;
    s_gl_last_use_tex_a = s_comb_use_tex_a;
    s_gl_last_flip_x   = flip_x;
    s_gl_last_flip_y   = flip_y;

    bool is_2cyc = (((s_other_mode_h >> 20) & 3u) == 1u);
    uint32_t bl_m = is_2cyc ? ((s_other_mode_l >> 20) & 3u) : ((s_other_mode_l >> 22) & 3u);
    uint32_t bl_b = is_2cyc ? ((s_other_mode_l >> 16) & 3u) : ((s_other_mode_l >> 18) & 3u);

    if (is_2d) {
        glDisable(GL_DEPTH_TEST);
        glDepthMask(GL_FALSE);
        glDisable(GL_POLYGON_OFFSET_FILL);
        glDisable(GL_CULL_FACE);
        glFrontFace(GL_CCW);
    } else {
        bool z_cmp   = (((s_geom_mode & G_ZBUFFER) != 0) || ((s_other_mode_l & 4u) != 0)) && ((s_other_mode_l & 0x10u) != 0);
        bool z_upd   = (s_other_mode_l & 0x20u) != 0;
        bool z_decal = ((s_other_mode_l & 0x0C00u) == 0x0C00u);

        if (z_cmp) {
            glEnable(GL_DEPTH_TEST);
            glDepthFunc(GL_LEQUAL);
        } else if (z_upd) {
            glEnable(GL_DEPTH_TEST);
            glDepthFunc(GL_ALWAYS);
        } else {
            glDisable(GL_DEPTH_TEST);
        }
        glDepthMask(z_upd ? GL_TRUE : GL_FALSE);

        if (z_decal && z_cmp) {
            glEnable(GL_POLYGON_OFFSET_FILL);
            glPolygonOffset(-1.0f, -1.0f);
        } else {
            glDisable(GL_POLYGON_OFFSET_FILL);
        }

        //glFrontFace((flip_x != flip_y) ? GL_CW : GL_CCW);
        /* 기존: glFrontFace((flip_x != flip_y) ? GL_CW : GL_CCW); */
        glFrontFace(GL_CCW);

        bool cull_f, cull_b;
        if (g_n64.gfx_ucode == UCODE_F3DEX2) {
            cull_f = (s_geom_mode & G_CULL_FRONT_EX2) != 0;
            cull_b = (s_geom_mode & G_CULL_BACK_EX2)  != 0;
        } else {
            cull_f = (s_geom_mode & G_CULL_FRONT_F3D) != 0;
            cull_b = (s_geom_mode & G_CULL_BACK_F3D)  != 0;
        }

        if (cull_b && cull_f) { glEnable(GL_CULL_FACE); glCullFace(GL_FRONT_AND_BACK); }
        else if (cull_b)      { glEnable(GL_CULL_FACE); glCullFace(GL_BACK); }
        else if (cull_f)      { glEnable(GL_CULL_FACE); glCullFace(GL_FRONT); }
        else                  { glDisable(GL_CULL_FACE); }
    }

    bool uses_mem_blend = ((s_other_mode_l & 0x4000u) != 0) && (bl_m == 1u || bl_m == 3u);
    bool alpha_cutout   = ((s_other_mode_l & 3u) == 1u) ||
                          (((s_other_mode_l & 0x1000u) != 0) && !uses_mem_blend && s_comb_use_tex_a);
    bool force_blend    = uses_mem_blend || is_2d;

    if (alpha_cutout) {
        glEnable(GL_ALPHA_TEST);
        glAlphaFunc(GL_GREATER, force_blend ? 0.1f : 0.45f);
    } else {
        glDisable(GL_ALPHA_TEST);
    }

    if (force_blend) {
        glEnable(GL_BLEND);
        if (!is_2d && uses_mem_blend && bl_m == 1u && bl_b == 2u) {
            glBlendFunc(GL_SRC_ALPHA, GL_ONE);
        } else {
            glBlendFunc(GL_SRC_ALPHA, GL_ONE_MINUS_SRC_ALPHA);
        }
    } else {
        glDisable(GL_BLEND);
    }
}

/* --- Color Combiner 해석 --- */
static int map_dual_factor_src(uint32_t c) {
    switch (c) {
        case 3: return 1; case 5: return 2; case 10: return 3;
        case 12: return 4; case 11: return 5; case 8: case 9: return 6;
        default: return 0;
    }
}

static int map_comb_src(uint32_t c) {
    switch (c) {
        case 3: return 1; case 5: return 2; case 4: return 3; case 6: return 0;
        default: return 5;
    }
}

static bool try_detect_tex_blend(uint32_t a, uint32_t b, uint32_t c, uint32_t d, bool act, bool is_c1) {
    
    if (!act) return false;
    bool is_tex_a  = is_c1 ? (a <= 2u) : (a == 1u || a == 2u);
    bool is_tex_c  = is_c1 ? (c <= 2u) : (c == 1u || c == 2u);
    bool is_tex_ac = is_c1 ? (c >= 7u && c <= 9u) : (c == 8u || c == 9u);

    if ((b == d) && (b == 3u || b == 4u || b == 5u)) {
        if (is_tex_a && is_tex_ac) {
            s_comb_tex_mode = 2; /* GL_DECAL */
            s_comb_blend_src_b = map_comb_src(b);
            return true;
        } else if (is_tex_c || is_tex_ac) {
            if (a == 3u || a == 5u || a == 6u || a >= 8u) {
                s_comb_tex_mode = 3; /* GL_BLEND */
                s_comb_blend_src_a = map_comb_src(a);
                s_comb_blend_src_b = map_comb_src(b);
                s_comb_blend_add_b = false;
                s_comb_blend_c_alpha = !is_tex_c;
                return true;
            }
        }
    }
    return false;
}

static void set_tex_env_color(int src_a, int src_b, bool add_b) {
    float ar = 1.0f, ag = 1.0f, ab = 1.0f;
    switch (src_a) {
        case 1: ar = s_prim_r; ag = s_prim_g; ab = s_prim_b; break;
        case 2: ar = s_env_r;  ag = s_env_g;  ab = s_env_b;  break;
        case 5: ar = ag = ab = 0.0f; break;
    }
    if (add_b) {
        float br = 1.0f, bg = 1.0f, bb = 1.0f;
        switch (src_b) {
            case 1: br = s_prim_r; bg = s_prim_g; bb = s_prim_b; break;
            case 2: br = s_env_r;  bg = s_env_g;  bb = s_env_b;  break;
            case 5: br = bg = bb = 0.0f; break;
        }
        ar += br; if (ar > 1.0f) ar = 1.0f;
        ag += bg; if (ag > 1.0f) ag = 1.0f;
        ab += bb; if (ab > 1.0f) ab = 1.0f;
    }
    s_tex_env_color[0] = ar; s_tex_env_color[1] = ag;
    s_tex_env_color[2] = ab; s_tex_env_color[3] = 1.0f;
}

static float get_comb_alpha_val(int src) {
    switch (src) {
    case 1: return s_prim_a;
    case 2: return s_env_a;
    case 5: return 0.0f;
    default: return 1.0f;
    }
}

static void apply_tex_combine_interp(void) {
    set_tex_env_color(s_comb_blend_src_a, s_comb_blend_src_b, s_comb_blend_add_b);
    s_tex_env_color[3] = get_comb_alpha_val(s_comb_alpha_src_a);

    glTexEnvfv(GL_TEXTURE_ENV, GL_TEXTURE_ENV_COLOR, s_tex_env_color);
    glTexEnvi(GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_COMBINE);

    glTexEnvi(GL_TEXTURE_ENV, GL_COMBINE_RGB, GL_INTERPOLATE);
    glTexEnvi(GL_TEXTURE_ENV, GL_SRC0_RGB, GL_CONSTANT);
    glTexEnvi(GL_TEXTURE_ENV, GL_OPERAND0_RGB, GL_SRC_COLOR);
    glTexEnvi(GL_TEXTURE_ENV, GL_SRC1_RGB, GL_PRIMARY_COLOR);
    glTexEnvi(GL_TEXTURE_ENV, GL_OPERAND1_RGB, GL_SRC_COLOR);
    glTexEnvi(GL_TEXTURE_ENV, GL_SRC2_RGB, GL_TEXTURE);
    glTexEnvi(GL_TEXTURE_ENV, GL_OPERAND2_RGB, s_comb_blend_c_alpha ? GL_SRC_ALPHA : GL_SRC_COLOR);

    glTexEnvi(GL_TEXTURE_ENV, GL_COMBINE_ALPHA, GL_INTERPOLATE);
    glTexEnvi(GL_TEXTURE_ENV, GL_SRC0_ALPHA, GL_CONSTANT);
    glTexEnvi(GL_TEXTURE_ENV, GL_OPERAND0_ALPHA, GL_SRC_ALPHA);
    glTexEnvi(GL_TEXTURE_ENV, GL_SRC1_ALPHA, GL_PRIMARY_COLOR);
    glTexEnvi(GL_TEXTURE_ENV, GL_OPERAND1_ALPHA, GL_SRC_ALPHA);
    glTexEnvi(GL_TEXTURE_ENV, GL_SRC2_ALPHA, GL_TEXTURE);
    glTexEnvi(GL_TEXTURE_ENV, GL_OPERAND2_ALPHA, GL_SRC_ALPHA);
}

static void decode_combine(void) {
    uint32_t a0  = (s_combine_hi >> 20) & 0xFu;
    uint32_t c0  = (s_combine_hi >> 15) & 0x1Fu;
    uint32_t aa0 = (s_combine_hi >> 12) & 0x7u;
    uint32_t ac0 = (s_combine_hi >>  9) & 0x7u;
    uint32_t a1  = (s_combine_hi >>  5) & 0xFu;
    uint32_t c1  = s_combine_hi & 0x1Fu;

    uint32_t b0  = (s_combine_lo >> 28) & 0xFu;
    uint32_t b1  = (s_combine_lo >> 24) & 0xFu;
    uint32_t aa1 = (s_combine_lo >> 21) & 0x7u;
    uint32_t ac1 = (s_combine_lo >> 18) & 0x7u;
    uint32_t d0  = (s_combine_lo >> 15) & 0x7u;
    uint32_t ab0 = (s_combine_lo >> 12) & 0x7u;
    uint32_t ad0 = (s_combine_lo >>  9) & 0x7u;
    uint32_t d1  = (s_combine_lo >>  6) & 0x7u;
    uint32_t ab1 = (s_combine_lo >>  3) & 0x7u;
    uint32_t ad1 = s_combine_lo & 0x7u;

    bool is_2cyc  = (((s_other_mode_h >> 20) & 3u) == 1u);
    bool rgb_act0 = !(a0 >= 8u && b0 >= 8u) && (a0 != b0) && (c0 < 16u);
    bool alp_act0 = (aa0 != ab0) && (ac0 != 7u);
    bool rgb_act1 = is_2cyc && !(a1 >= 8u && b1 >= 8u) && (a1 != b1) && (c1 < 16u);
    bool alp_act1 = is_2cyc && (aa1 != ab1) && (ac1 != 7u);

    bool c1_uses_rgb = !is_2cyc || (d1 == 0u) || (rgb_act1 && (a1 == 0u || b1 == 0u || c1 == 0u || c1 == 7u));
    bool c1_uses_a   = !is_2cyc || (ad1 == 0u) || (alp_act1 && (aa1 == 0u || ab1 == 0u || ac1 == 0u));

    bool has_t0 = false, has_t1 = false;
    s_comb_use_tex = s_comb_use_tex_a = s_comb_use_tex1_only = s_comb_use_both_tex = false;
    s_comb_use_shade = s_comb_use_prim = s_comb_use_env = false;
    s_comb_mul_prim = s_comb_mul_env = false;
    s_comb_use_shade_a = s_comb_use_prim_a = s_comb_use_env_a = false;

    s_comb_alpha_interp = false;
    s_comb_alpha_src_a = s_comb_alpha_src_b = 0;

    if (c1_uses_rgb) {
        if (d0 == 1u || (rgb_act0 && (a0 == 1u || b0 == 1u || c0 == 1u || c0 == 8u))) has_t0 = true;
        if (d0 == 2u || (rgb_act0 && (a0 == 2u || b0 == 2u || c0 == 2u || c0 == 9u))) has_t1 = true;
        if (d0 == 4u || (rgb_act0 && (a0 == 4u || b0 == 4u || c0 == 4u))) s_comb_use_shade = true;
        if (d0 == 3u || (rgb_act0 && (a0 == 3u || b0 == 3u || c0 == 3u))) s_comb_use_prim  = true;
        if (d0 == 5u || (rgb_act0 && (a0 == 5u || b0 == 5u || c0 == 5u))) s_comb_use_env   = true;
        if (rgb_act0 && b0 >= 8u) {
            if (a0 == 3u || c0 == 3u) s_comb_mul_prim = true;
            if (a0 == 5u || c0 == 5u) s_comb_mul_env  = true;
        }
    }
    if (c1_uses_a) {
        if (ad0 == 1u || (alp_act0 && (aa0 == 1u || ab0 == 1u || ac0 == 1u))) { has_t0 = true; s_comb_use_tex_a = true; }
        if (ad0 == 2u || (alp_act0 && (aa0 == 2u || ab0 == 2u || ac0 == 2u))) { has_t1 = true; s_comb_use_tex_a = true; }
        if (alp_act0 && (ab0 == ad0) && (ac0 == 1u || ac0 == 2u)) {
            if (aa0 == 4u) s_comb_use_shade_a = true;
            if (aa0 == 3u) s_comb_use_prim_a = true;
            if (aa0 == 5u) s_comb_use_env_a = true;
            s_comb_alpha_interp = true;
            s_comb_alpha_src_a = map_comb_src(aa0);
            s_comb_alpha_src_b = map_comb_src(ab0);
        }
        else {
            if (ad0 == 4u || (alp_act0 && ab0 == 7u && (aa0 == 4u || ac0 == 4u))) s_comb_use_shade_a = true;
            if (ad0 == 3u || (alp_act0 && ab0 == 7u && (aa0 == 3u || ac0 == 3u))) s_comb_use_prim_a = true;
            if (ad0 == 5u || (alp_act0 && ab0 == 7u && (aa0 == 5u || ac0 == 5u))) s_comb_use_env_a = true;
        }
    }
    if (is_2cyc) {
        if (d1 == 1u || (rgb_act1 && (a1 == 1u || b1 == 1u || c1 == 1u || c1 == 8u))) has_t0 = true;
        if (d1 == 2u || (rgb_act1 && (a1 == 2u || b1 == 2u || c1 == 2u || c1 == 9u))) has_t1 = true;
        if (d1 == 4u || (rgb_act1 && (a1 == 4u || b1 == 4u || c1 == 4u))) s_comb_use_shade = true;
        if (d1 == 3u || (rgb_act1 && (a1 == 3u || b1 == 3u || c1 == 3u))) s_comb_use_prim = true;
        if (d1 == 5u || (rgb_act1 && (a1 == 5u || b1 == 5u || c1 == 5u))) s_comb_use_env = true;
        if (rgb_act1 && b1 >= 8u) {
            if (a1 == 3u || c1 == 3u) s_comb_mul_prim = true;
            if (a1 == 5u || c1 == 5u) s_comb_mul_env = true;
        }
        if (ad1 == 1u || (alp_act1 && (aa1 == 1u || ab1 == 1u || ac1 == 1u))) { has_t0 = true; s_comb_use_tex_a = true; }
        if (ad1 == 2u || (alp_act1 && (aa1 == 2u || ab1 == 2u || ac1 == 2u))) { has_t1 = true; s_comb_use_tex_a = true; }
        if (alp_act1 && (ab1 == ad1) && (ac1 == 1u || ac1 == 2u)) {
            if (aa1 == 4u) s_comb_use_shade_a = true;
            if (aa1 == 3u) s_comb_use_prim_a = true;
            if (aa1 == 5u) s_comb_use_env_a = true;

            s_comb_alpha_interp = true;
            s_comb_alpha_src_a = map_comb_src(aa1);
            s_comb_alpha_src_b = map_comb_src(ab1);
        }
        else {
            if (ad1 == 4u || (alp_act1 && ab1 == 7u && (aa1 == 4u || ac1 == 4u))) s_comb_use_shade_a = true;
            if (ad1 == 3u || (alp_act1 && ab1 == 7u && (aa1 == 3u || ac1 == 3u))) s_comb_use_prim_a = true;
            if (ad1 == 5u || (alp_act1 && ab1 == 7u && (aa1 == 5u || ac1 == 5u))) s_comb_use_env_a = true;
        }
    }

    s_comb_use_tex       = has_t0 || has_t1;
    s_comb_use_tex1_only = has_t1 && !has_t0;
    s_comb_use_both_tex  = has_t0 && has_t1;

    s_comb_dual_mode = 0;
    s_comb_dual_factor_src = 0;
    if (s_comb_use_both_tex) {
        if (b0 == 2u && d0 == 2u)                { s_comb_dual_mode = 1; s_comb_dual_factor_src = map_dual_factor_src(c0); }
        else if (is_2cyc && b1 == 2u && d1 == 2u){ s_comb_dual_mode = 1; s_comb_dual_factor_src = map_dual_factor_src(c1); }
        else if (b0 == 1u && d0 == 1u)           { s_comb_dual_mode = 3; s_comb_dual_factor_src = map_dual_factor_src(c0); }
        else if (is_2cyc && b1 == 1u && d1 == 1u){ s_comb_dual_mode = 3; s_comb_dual_factor_src = map_dual_factor_src(c1); }
        else if ((d0 == 2u && b0 >= 8u) || (is_2cyc && d1 == 2u && b1 >= 8u)) s_comb_dual_mode = 4;
        else s_comb_dual_mode = 2;
    }

    s_comb_tex_mode = 0;
    s_comb_blend_src_a = s_comb_blend_src_b = 0;
    s_comb_blend_add_b = false;
    if (s_comb_use_tex && !s_comb_use_both_tex) {
        if (is_2cyc && try_detect_tex_blend(a1, b1, c1, d1, rgb_act1, true)) {
        } else if (c1_uses_rgb && try_detect_tex_blend(a0, b0, c0, d0, rgb_act0, false)) {
        } else if (is_2cyc && rgb_act1 && b1 == 0u && d1 == 0u && (a1 == 3u || a1 == 5u)) {
            if (a1 == 5u) s_comb_mul_env  = true;
            if (a1 == 3u) s_comb_mul_prim = true;
        } else if (s_comb_use_shade) {
            if ((d0 == 4u) || (is_2cyc && d1 == 4u) ||
                (d0 == 1u && b0 < 8u) || (is_2cyc && d1 == 1u && b1 < 8u)) {
                s_comb_tex_mode = 1;
            }
        }
    }
}

/* --- TMEM -> RGBA8888 디코딩 및 1024슬롯(128x8-Way) + O(1) 타일 캐시 --- */
static uint64_t compute_tile_hash(uint32_t tidx, uint32_t tmem_base, uint32_t stride,
    uint32_t raw_w, uint32_t raw_h,
    uint32_t tile_w, uint32_t tile_h, uint32_t lut_mode) {
    const RDPTile* t = &s_tiles[tidx];
    uint64_t h = 14695981039346656037ULL;
#define FNV_MIX(v) do { h ^= (uint64_t)(v); h *= 1099511628211ULL; } while (0)

    FNV_MIX(t->fmt);
    FNV_MIX(t->siz);
    FNV_MIX(t->palette);
    FNV_MIX(raw_w);
    FNV_MIX(raw_h);
    FNV_MIX(tile_w);
    FNV_MIX(tile_h);
    FNV_MIX(t->mask_s);
    FNV_MIX(t->mask_t);
    FNV_MIX(t->cm_s);
    FNV_MIX(t->cm_t);
    FNV_MIX(stride);
    FNV_MIX(lut_mode);
    if (s_tmem_dxt[(tmem_base >> 3) & 511u] == 0) FNV_MIX(0x5A5A5A5Au);

    /* 디코딩에 쓰이는 TMEM 전체 영역(최대 4096B)을 32비트 단위로 누락 없이 해싱 */
    uint32_t hash_h = (t->mask_t > 0u && t->mask_t <= 8u && tile_h < raw_h) ? tile_h : raw_h;
    uint32_t total = stride * hash_h;
    if (total > 4096u) total = 4096u;
    if (total < 8u)    total = 8u;

    if (tmem_base + total <= 4096u) {
        const uint8_t* p = s_tmem + tmem_base;
        uint32_t i = 0;
        for (; i + 3u < total; i += 4u) {
            uint32_t w32 = ((uint32_t)p[i]) |
                ((uint32_t)p[i + 1] << 8) |
                ((uint32_t)p[i + 2] << 16) |
                ((uint32_t)p[i + 3] << 24);
            FNV_MIX(w32);
        }
        for (; i < total; i++) FNV_MIX(p[i]);
    }
    else {
        for (uint32_t i = 0; i < total; i++) {
            FNV_MIX(s_tmem[(tmem_base + i) & 0xFFFu]);
        }
    }

    /* CI4/CI8 팔레트 전체 해싱 */
    uint32_t eff_fmt = (t->fmt == 0u && t->siz <= 1u && lut_mode >= 2u) ? 2u : t->fmt;
    if (eff_fmt == 2u) {
        uint32_t pb = (t->siz == 0u) ? (t->palette * 16u) : 0u;
        uint32_t cnt = (t->siz == 0u) ? 16u : 256u;
        for (uint32_t p = 0; p < cnt; p++) {
            uint32_t idx = (pb + p) & 0xFFu;
            uint32_t rgba = (uint32_t)s_tlut_r[idx] |
                ((uint32_t)s_tlut_g[idx] << 8) |
                ((uint32_t)s_tlut_b[idx] << 16) |
                ((uint32_t)s_tlut_a[idx] << 24);
            FNV_MIX(rgba);
        }
    }

#undef FNV_MIX
    return h;
}

static void decode_tmem_to_rgba(uint32_t tidx, uint32_t tmem_base, uint32_t stride,
                                uint32_t raw_w, uint32_t raw_h, uint32_t pot_w, uint32_t pot_h,
                                uint32_t tile_w, uint32_t tile_h) {
    const RDPTile *t = &s_tiles[tidx];
    uint32_t fmt = t->fmt, siz = t->siz, pal_base = t->palette * 16u;
    bool use_ms = (t->mask_s > 0u && t->mask_s <= 8u && tile_w > 0u);
    bool use_mt = (t->mask_t > 0u && t->mask_t <= 8u && tile_h > 0u);
    bool mir_s  = (t->cm_s & 1u) != 0;
    bool mir_t  = (t->cm_t & 1u) != 0;
    bool odd_swap = (s_tmem_dxt[(tmem_base >> 3) & 511u] == 0) && (siz != 3u);

    uint32_t lut_mode = (s_other_mode_h >> 14) & 3u;
    uint32_t eff_fmt = (fmt == 0u && siz <= 1u && lut_mode >= 2u) ? 2u : fmt;

    uint8_t *dst = s_tex_rgba;
    for (uint32_t y = 0; y < pot_h; y++) {
        uint32_t cy = (y >= raw_h) ? (raw_h - 1u) : y;
        uint32_t ty = cy;
        if (use_mt) {
            ty = cy & (tile_h - 1u);
            if (mir_t && (cy & tile_h)) ty = (tile_h - 1u) - ty;
        }
        uint32_t row_off = tmem_base + ty * stride;
        uint32_t odd_xor = (odd_swap && (ty & 1u)) ? 4u : 0u;

        for (uint32_t x = 0; x < pot_w; x++) {
            uint32_t cx = (x >= raw_w) ? (raw_w - 1u) : x;
            uint32_t tx = cx;
            if (use_ms) {
                tx = cx & (tile_w - 1u);
                if (mir_s && (cx & tile_w)) tx = (tile_w - 1u) - tx;
            }

            switch (eff_fmt) {
                case 0: /* RGBA */
                    if (siz == 2u) {
                        uint32_t src = ((row_off + tx * 2u) ^ odd_xor) & 0xFFEu;
                        uint16_t p = read_be16(s_tmem, src);
                        uint8_t r5 = (p >> 11) & 31u, g5 = (p >> 6) & 31u, b5 = (p >> 1) & 31u;
                        dst[0] = (uint8_t)((r5 << 3) | (r5 >> 2));
                        dst[1] = (uint8_t)((g5 << 3) | (g5 >> 2));
                        dst[2] = (uint8_t)((b5 << 3) | (b5 >> 2));
                        dst[3] = (p & 1u) ? 255 : 0;
                    } else {
                        uint32_t src = ((row_off + tx * 4u) ^ odd_xor) & 0xFFCu;
                        dst[0] = s_tmem[src]; dst[1] = s_tmem[src + 1];
                        dst[2] = s_tmem[src + 2]; dst[3] = s_tmem[src + 3];
                    }
                    break;
                case 2: { /* CI */
                    uint8_t v;
                    if (siz == 0u) {
                        uint8_t b = s_tmem[((row_off + (tx >> 1)) ^ odd_xor) & 0xFFFu];
                        uint8_t nib = (tx & 1u) ? (b & 0x0Fu) : (b >> 4);
                        v = (uint8_t)((pal_base + nib) & 0xFFu);
                    } else {
                        v = s_tmem[((row_off + tx) ^ odd_xor) & 0xFFFu];
                    }
                    dst[0] = s_tlut_r[v]; dst[1] = s_tlut_g[v];
                    dst[2] = s_tlut_b[v]; dst[3] = s_tlut_a[v];
                    break;
                }
                case 3: /* IA */
                    if (siz == 0u) {
                        uint8_t b = s_tmem[((row_off + (tx >> 1)) ^ odd_xor) & 0xFFFu];
                        uint8_t nib = (tx & 1u) ? (b & 0x0Fu) : (b >> 4);
                        uint8_t v = (uint8_t)((((nib >> 1) & 7u) * 255u) / 7u);
                        dst[0] = dst[1] = dst[2] = v;
                        dst[3] = (nib & 1u) ? 255 : 0;
                    } else if (siz == 1u) {
                        uint8_t b = s_tmem[((row_off + tx) ^ odd_xor) & 0xFFFu];
                        uint8_t v = (uint8_t)((b >> 4) * 17u);
                        dst[0] = dst[1] = dst[2] = v;
                        dst[3] = (uint8_t)((b & 0x0Fu) * 17u);
                    } else {
                        uint32_t src = ((row_off + tx * 2u) ^ odd_xor) & 0xFFEu;
                        dst[0] = dst[1] = dst[2] = s_tmem[src];
                        dst[3] = s_tmem[src + 1];
                    }
                    break;
                case 4: { /* I */
                    uint8_t v;
                    if (siz == 0u) {
                        uint8_t b = s_tmem[((row_off + (tx >> 1)) ^ odd_xor) & 0xFFFu];
                        uint8_t nib = (tx & 1u) ? (b & 0x0Fu) : (b >> 4);
                        v = (uint8_t)(nib * 17u);
                    } else {
                        v = s_tmem[((row_off + tx) ^ odd_xor) & 0xFFFu];
                    }
                    dst[0] = dst[1] = dst[2] = dst[3] = v;
                    break;
                }
                default:
                    dst[0] = dst[1] = dst[2] = dst[3] = 255;
                    break;
            }
            dst += 4;
        }
    }
}

static void bind_tile_texture(uint32_t tidx) {
    if (s_tile_cached[tidx] && s_tile_tex_id[tidx] != 0) {
        s_active_tex_w = s_tile_tex_w[tidx];
        s_active_tex_h = s_tile_tex_h[tidx];
        if (s_active_tex_id != s_tile_tex_id[tidx]) {
            glBindTexture(GL_TEXTURE_2D, s_tile_tex_id[tidx]);
            s_active_tex_id = s_tile_tex_id[tidx];
        }
        return;
    }

    const RDPTile *t = &s_tiles[tidx];
    int32_t ts_w = ((int32_t)(t->lrs - t->uls) >> 2) + 1;
    int32_t ts_h = ((int32_t)(t->lrt - t->ult) >> 2) + 1;
    if (ts_w < 1) ts_w = 1;
    if (ts_h < 1) ts_h = 1;

    uint32_t tile_w = (t->mask_s > 0u && t->mask_s <= 8u) ? (1u << t->mask_s) : (uint32_t)ts_w;
    uint32_t tile_h = (t->mask_t > 0u && t->mask_t <= 8u) ? (1u << t->mask_t) : (uint32_t)ts_h;

    uint32_t w, h;
    GLint wrap_s, wrap_t;

    if (t->cm_s & 2u) { w = (uint32_t)ts_w; wrap_s = GL_CLAMP_TO_EDGE; }
    else if (t->mask_s > 0u && t->mask_s <= 8u) { w = tile_w; wrap_s = (t->cm_s & 1u) ? GL_MIRRORED_REPEAT : GL_REPEAT; }
    else { w = (uint32_t)ts_w; wrap_s = GL_CLAMP_TO_EDGE; }

    if (t->cm_t & 2u) { h = (uint32_t)ts_h; wrap_t = GL_CLAMP_TO_EDGE; }
    else if (t->mask_t > 0u && t->mask_t <= 8u) { h = tile_h; wrap_t = (t->cm_t & 1u) ? GL_MIRRORED_REPEAT : GL_REPEAT; }
    else { h = (uint32_t)ts_h; wrap_t = GL_CLAMP_TO_EDGE; }

    if (w < 1u) w = 1u; else if (w > 512u) w = 512u;
    if (h < 1u) h = 1u; else if (h > 512u) h = 512u;

    uint32_t pot_w = next_pow2(w), pot_h = next_pow2(h);
    s_active_tex_w = pot_w; s_active_tex_h = pot_h;

    uint32_t stride = (t->siz == 3u) ? (t->line * 16u) : (t->line * 8u);
    if (stride == 0u) {
        switch (t->siz) {
            case 0: stride = (tile_w + 1u) >> 1; break;
            case 1: stride = tile_w; break;
            case 2: stride = tile_w * 2u; break;
            default: stride = tile_w * 4u; break;
        }
    }

    uint32_t lut_mode = (s_other_mode_h >> 14) & 3u;
    uint32_t tmem_base = (t->tmem * 8u) & 0xFFFu;
    uint64_t hkey = compute_tile_hash(tidx, tmem_base, stride, w, h, tile_w, tile_h, lut_mode);
    s_cache_use_counter++;

    uint32_t bucket = (uint32_t)((hkey ^ (hkey >> 32)) & 0x7Fu) * 8u;
    int free_slot = -1, oldest_slot = (int)bucket;
    uint32_t oldest_use = 0xFFFFFFFFu;

    for (uint32_t i = bucket; i < bucket + 8u; i++) {
        TexCacheEntry* e = &s_tex_cache[i];
        if (e->gl_id == 0) {
            if (free_slot == -1) free_slot = (int)i;
        }
        else {
            if (e->hash_key == hkey && e->fmt == t->fmt && e->siz == t->siz &&
                e->w == pot_w && e->h == pot_h && e->raw_w == w && e->raw_h == h &&
                e->cm_s == t->cm_s && e->cm_t == t->cm_t && e->lut_mode == lut_mode) {
                e->last_used = s_cache_use_counter;
                if (s_active_tex_id != e->gl_id) {
                    glBindTexture(GL_TEXTURE_2D, e->gl_id);
                    s_active_tex_id = e->gl_id;
                }
                s_tile_cached[tidx] = true;
                s_tile_tex_id[tidx] = e->gl_id;
                s_tile_tex_w[tidx]  = pot_w;
                s_tile_tex_h[tidx]  = pot_h;
                return;
            }
            if (e->last_used < oldest_use) { oldest_use = e->last_used; oldest_slot = (int)i; }
        }
    }

    if (free_slot == -1) free_slot = oldest_slot;
    TexCacheEntry *slot = &s_tex_cache[free_slot];
    if (slot->gl_id == 0) glGenTextures(1, &slot->gl_id);

    decode_tmem_to_rgba(tidx, tmem_base, stride, w, h, pot_w, pot_h, tile_w, tile_h);

    glBindTexture(GL_TEXTURE_2D, slot->gl_id);
    s_active_tex_id = slot->gl_id;

    GLint filt = (((s_other_mode_h >> 12) & 3u) == 0u) ? GL_NEAREST : GL_LINEAR;
    glTexParameteri(GL_TEXTURE_2D, GL_TEXTURE_MIN_FILTER, filt);
    glTexParameteri(GL_TEXTURE_2D, GL_TEXTURE_MAG_FILTER, filt);
    glTexParameteri(GL_TEXTURE_2D, GL_TEXTURE_WRAP_S, wrap_s);
    glTexParameteri(GL_TEXTURE_2D, GL_TEXTURE_WRAP_T, wrap_t);
    glTexImage2D(GL_TEXTURE_2D, 0, GL_RGBA, (GLsizei)pot_w, (GLsizei)pot_h, 0, GL_RGBA, GL_UNSIGNED_BYTE, s_tex_rgba);

    slot->hash_key = hkey; slot->fmt = t->fmt; slot->siz = t->siz;
    slot->w = pot_w; slot->h = pot_h; slot->raw_w = w; slot->raw_h = h;
    slot->cm_s = t->cm_s; slot->cm_t = t->cm_t; slot->lut_mode = lut_mode;
    slot->last_used = s_cache_use_counter;

    s_tile_cached[tidx] = true;
    s_tile_tex_id[tidx] = slot->gl_id;
    s_tile_tex_w[tidx]  = pot_w;
    s_tile_tex_h[tidx]  = pot_h;
}

/* --- 삼각형 출력 (단일 / 2-패스 멀티텍스처) --- */
static void emit_dual_tex_triangle(uint32_t i0, uint32_t i1, uint32_t i2) {
    uint32_t idx[3] = { i0, i1, i2 };
    uint32_t t0 = s_tex_tile, t1 = (s_tex_tile + 1u) & 7u;
    uint32_t base_tile = (s_comb_dual_mode == 1 || s_comb_dual_mode == 4) ? t1 : t0;
    uint32_t over_tile = (base_tile == t1) ? t0 : t1;

    flush_tri_batch();
    apply_3d_viewport();
    apply_render_states(false);

    float mul_r = 1.0f, mul_g = 1.0f, mul_b = 1.0f;
    if (s_comb_mul_prim) { mul_r *= s_prim_r; mul_g *= s_prim_g; mul_b *= s_prim_b; }
    if (s_comb_mul_env)  { mul_r *= s_env_r;  mul_g *= s_env_g;  mul_b *= s_env_b;  }

    float blend_fac = 1.0f;
    bool use_vtx_a = false, skip_pass2 = false;
    if (s_comb_dual_mode == 1 || s_comb_dual_mode == 3) {
        switch (s_comb_dual_factor_src) {
            case 1: blend_fac = (s_prim_r + s_prim_g + s_prim_b) * (1.0f / 3.0f); break;
            case 2: blend_fac = (s_env_r  + s_env_g  + s_env_b)  * (1.0f / 3.0f); break;
            case 3: blend_fac = s_prim_a; break;
            case 4: blend_fac = s_env_a;  break;
            case 5: use_vtx_a = true; break;
        }
        if (!use_vtx_a && blend_fac <= 0.004f) skip_pass2 = true;
    }

    bool use_prim_z = (s_other_mode_l & 4u) != 0;

    /* Pass 1 */
    bind_tile_texture(base_tile);
    glEnable(GL_TEXTURE_2D);
    glTexEnvi(GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_MODULATE);
    float uls = (float)s_tiles[base_tile].uls * 0.25f;
    float ult = (float)s_tiles[base_tile].ult * 0.25f;
    float sh_s = get_shift_scale(s_tiles[base_tile].shift_s) * ((g_n64.gfx_ucode == UCODE_F3DEX2) ? s_tex_scale_s : 1.0f);
    float sh_t = get_shift_scale(s_tiles[base_tile].shift_t) * ((g_n64.gfx_ucode == UCODE_F3DEX2) ? s_tex_scale_t : 1.0f);
    float inv_w = s_active_tex_w ? (1.0f / (float)s_active_tex_w) : 0.0f;
    float inv_h = s_active_tex_h ? (1.0f / (float)s_active_tex_h) : 0.0f;

    glBegin(GL_TRIANGLES);
    for (int k = 0; k < 3; k++) {
        const F3DVertex *v = &s_vtx[idx[k]];
        if (s_comb_use_shade) glColor4f(v->r * mul_r, v->g * mul_g, v->b * mul_b, 1.0f);
        else                  glColor4f(mul_r, mul_g, mul_b, 1.0f);
        glTexCoord2f((v->s_texel * sh_s - uls + 0.5f) * inv_w, (v->t_texel * sh_t - ult + 0.5f) * inv_h);
        glVertex4f(v->cx, v->cy, use_prim_z ? (s_prim_depth_z * v->cw) : v->cz, v->cw);
    }
    glEnd();

    /* Pass 2 */
    if (!skip_pass2) {
        bind_tile_texture(over_tile);
        glDepthMask(GL_FALSE);
        glDepthFunc(GL_LEQUAL);
        glEnable(GL_BLEND);
        if (s_comb_dual_mode == 2)      glBlendFunc(GL_DST_COLOR, GL_ZERO);
        else if (s_comb_dual_mode == 4) glBlendFunc(GL_SRC_ALPHA, GL_ONE);
        else                            glBlendFunc(GL_SRC_ALPHA, GL_ONE_MINUS_SRC_ALPHA);

        uls = (float)s_tiles[over_tile].uls * 0.25f;
        ult = (float)s_tiles[over_tile].ult * 0.25f;
        sh_s = get_shift_scale(s_tiles[over_tile].shift_s) * ((g_n64.gfx_ucode == UCODE_F3DEX2) ? s_tex_scale_s : 1.0f);
        sh_t = get_shift_scale(s_tiles[over_tile].shift_t) * ((g_n64.gfx_ucode == UCODE_F3DEX2) ? s_tex_scale_t : 1.0f);
        inv_w = s_active_tex_w ? (1.0f / (float)s_active_tex_w) : 0.0f;
        inv_h = s_active_tex_h ? (1.0f / (float)s_active_tex_h) : 0.0f;

        glBegin(GL_TRIANGLES);
        for (int k = 0; k < 3; k++) {
            const F3DVertex *v = &s_vtx[idx[k]];
            float ca = use_vtx_a ? v->a : blend_fac;
            if (s_comb_use_shade) glColor4f(v->r * mul_r, v->g * mul_g, v->b * mul_b, ca);
            else                  glColor4f(mul_r, mul_g, mul_b, ca);
            glTexCoord2f((v->s_texel * sh_s - uls + 0.5f) * inv_w, (v->t_texel * sh_t - ult + 0.5f) * inv_h);
            glVertex4f(v->cx, v->cy, use_prim_z ? (s_prim_depth_z * v->cw) : v->cz, v->cw);
        }
        glEnd();
        glBlendFunc(GL_SRC_ALPHA, GL_ONE_MINUS_SRC_ALPHA);
        if (s_other_mode_l & 0x20u) glDepthMask(GL_TRUE);
    }

    g_n64.f3d_tri_count++;
}

static void emit_triangle(uint32_t i0, uint32_t i1, uint32_t i2) {
    if (i0 > 31u || i1 > 31u || i2 > 31u) return;
    if (s_tex_on && s_comb_use_both_tex) {
        emit_dual_tex_triangle(i0, i1, i2);
        return;
    }

    if (!s_in_tri_batch) {
        apply_3d_viewport();
        apply_render_states(false);

        s_batch_use_tex = s_tex_on && s_comb_use_tex;
        if (s_batch_use_tex) {
            uint32_t ut = s_comb_use_tex1_only ? ((s_tex_tile + 1u) & 7u) : s_tex_tile;
            bind_tile_texture(ut);
            glEnable(GL_TEXTURE_2D);

            if (s_comb_tex_mode == 3) {
                set_tex_env_color(s_comb_blend_src_a, s_comb_blend_src_b, s_comb_blend_add_b);
                glTexEnvi(GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_BLEND);
                glTexEnvfv(GL_TEXTURE_ENV, GL_TEXTURE_ENV_COLOR, s_tex_env_color);
            } else if (s_comb_tex_mode == 1) {
                glTexEnvi(GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_ADD);
            } else if (s_comb_tex_mode == 2) {
                glTexEnvi(GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_DECAL);
            } else {
                glTexEnvi(GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_MODULATE);
            }

            s_batch_uls = (float)s_tiles[ut].uls * 0.25f;
            s_batch_ult = (float)s_tiles[ut].ult * 0.25f;
            s_batch_shift_s = get_shift_scale(s_tiles[ut].shift_s) * ((g_n64.gfx_ucode == UCODE_F3DEX2) ? s_tex_scale_s : 1.0f);
            s_batch_shift_t = get_shift_scale(s_tiles[ut].shift_t) * ((g_n64.gfx_ucode == UCODE_F3DEX2) ? s_tex_scale_t : 1.0f);
            s_batch_inv_w = s_active_tex_w ? (1.0f / (float)s_active_tex_w) : 0.0f;
            s_batch_inv_h = s_active_tex_h ? (1.0f / (float)s_active_tex_h) : 0.0f;
        } else {
            glDisable(GL_TEXTURE_2D);
        }

        if (s_comb_tex_mode == 3 || s_comb_tex_mode == 2) {
            switch (s_comb_blend_src_b) {
                case 1: s_batch_color_mode = 5; s_batch_const_r = s_prim_r; s_batch_const_g = s_prim_g; s_batch_const_b = s_prim_b; break;
                case 2: s_batch_color_mode = 5; s_batch_const_r = s_env_r;  s_batch_const_g = s_env_g;  s_batch_const_b = s_env_b;  break;
                case 3: s_batch_color_mode = 1; break;
                case 5: s_batch_color_mode = 5; s_batch_const_r = s_batch_const_g = s_batch_const_b = 0.0f; break;
                default: s_batch_color_mode = 0; break;
            }
        } else if (s_comb_tex_mode == 1) {
            s_batch_color_mode = 1;
        } else if (s_comb_use_shade) {
            if (s_comb_mul_env && s_comb_mul_prim) {
                s_batch_color_mode = 4;
                s_batch_const_r = s_env_r * s_prim_r;
                s_batch_const_g = s_env_g * s_prim_g;
                s_batch_const_b = s_env_b * s_prim_b;
            } else if (s_comb_mul_env)  s_batch_color_mode = 2;
            else if (s_comb_mul_prim)   s_batch_color_mode = 3;
            else                        s_batch_color_mode = 1;
        } else if (s_comb_use_prim && (s_comb_mul_prim || !s_comb_use_tex)) {
            s_batch_color_mode = 5;
            if (s_comb_mul_env && s_comb_mul_prim) {
                s_batch_const_r = s_prim_r * s_env_r; s_batch_const_g = s_prim_g * s_env_g; s_batch_const_b = s_prim_b * s_env_b;
            } else {
                s_batch_const_r = s_prim_r; s_batch_const_g = s_prim_g; s_batch_const_b = s_prim_b;
            }
        } else if (s_comb_use_env && (s_comb_mul_env || !s_comb_use_tex)) {
            s_batch_color_mode = 5;
            s_batch_const_r = s_env_r; s_batch_const_g = s_env_g; s_batch_const_b = s_env_b;
        } else {
            s_batch_color_mode = 0;
        }

        if (s_comb_use_env_a)        { s_batch_alpha_mode = 0; s_batch_const_a = s_env_a; }
        else if (s_comb_use_prim_a)  { s_batch_alpha_mode = 0; s_batch_const_a = s_prim_a; }
        else if (s_comb_use_shade_a) { s_batch_alpha_mode = 1; }
        else                         { s_batch_alpha_mode = 0; s_batch_const_a = 1.0f; }

        glBegin(GL_TRIANGLES);
        s_in_tri_batch = true;
    }

    uint32_t idx[3] = { i0, i1, i2 };
    bool use_prim_z = (s_other_mode_l & 4u) != 0;

    for (int k = 0; k < 3; k++) {
        const F3DVertex *v = &s_vtx[idx[k]];
        float cr = 1.0f, cg = 1.0f, cb = 1.0f;
        switch (s_batch_color_mode) {
            case 1: cr = v->r; cg = v->g; cb = v->b; break;
            case 2: cr = v->r * s_env_r; cg = v->g * s_env_g; cb = v->b * s_env_b; break;
            case 3: cr = v->r * s_prim_r; cg = v->g * s_prim_g; cb = v->b * s_prim_b; break;
            case 4: cr = v->r * s_batch_const_r; cg = v->g * s_batch_const_g; cb = v->b * s_batch_const_b; break;
            case 5: cr = s_batch_const_r; cg = s_batch_const_g; cb = s_batch_const_b; break;
        }
        float ca = (s_batch_alpha_mode == 1) ? v->a : s_batch_const_a;
        glColor4f(cr, cg, cb, ca);

        if (s_batch_use_tex) {
            glTexCoord2f((v->s_texel * s_batch_shift_s - s_batch_uls + 0.5f) * s_batch_inv_w,
                         (v->t_texel * s_batch_shift_t - s_batch_ult + 0.5f) * s_batch_inv_h);
        }
        glVertex4f(v->cx, v->cy, use_prim_z ? (s_prim_depth_z * v->cw) : v->cz, v->cw);
    }

    g_n64.f3d_tri_count++;
}

/* --- 정점 로드·변환·조명 --- */
static void load_vertices(uint32_t v0, uint32_t n, uint32_t addr, uint32_t max_slot) {
    bool use_light   = (s_geom_mode & G_LIGHTING) != 0;
    bool use_tex_gen = (s_geom_mode & (G_TEXTURE_GEN | G_TEXTURE_GEN_LINEAR)) != 0;
    bool flip_x      = (s_vp_scale_x < 0.0f);
    bool flip_y      = (s_vp_scale_y < 0.0f);
    float s_scale    = (g_n64.gfx_ucode == UCODE_F3DEX2) ? 0.03125f : (s_tex_scale_s * 0.03125f);
    float t_scale    = (g_n64.gfx_ucode == UCODE_F3DEX2) ? 0.03125f : (s_tex_scale_t * 0.03125f);

    const float *m  = s_mvp_mtx.m;
    const float *mv = s_mv_stack[s_mv_ptr].m;
    float amb_r = s_lights[s_num_lights].r;
    float amb_g = s_lights[s_num_lights].g;
    float amb_b = s_lights[s_num_lights].b;

    for (uint32_t i = 0; i < n; i++) {
        uint32_t slot = v0 + i;
        if (slot > max_slot) break;
        uint32_t off = addr + i * 16u;
        if (off + 15u >= RDRAM_ALLOC_SIZE) break;

        float vx = (float)(int16_t)read_be16(g_n64.rdram, off);
        float vy = (float)(int16_t)read_be16(g_n64.rdram, off + 2u);
        float vz = (float)(int16_t)read_be16(g_n64.rdram, off + 4u);

        F3DVertex *v = &s_vtx[slot];
        float cx = vx * m[0] + vy * m[4] + vz * m[8]  + m[12];
        float cy = vx * m[1] + vy * m[5] + vz * m[9]  + m[13];
        float cz = vx * m[2] + vy * m[6] + vz * m[10] + m[14];
        float cw = vx * m[3] + vy * m[7] + vz * m[11] + m[15];

        if (cw > 0.0f && cz > cw * 0.9995f && cz <= cw * 1.02f) cz = cw * 0.9995f;

        v->cx = flip_x ? -cx : cx;
        v->cy = flip_y ? -cy : cy;
        v->cz = cz;
        v->cw = cw;

        v->s_texel = (float)(int16_t)read_be16(g_n64.rdram, off + 8u)  * s_scale;
        v->t_texel = (float)(int16_t)read_be16(g_n64.rdram, off + 10u) * t_scale;
        v->a       = (float)g_n64.rdram[off + 15u] * INV_255;

        if (use_light) {
            float nx = (float)(int8_t)g_n64.rdram[off + 12u];
            float ny = (float)(int8_t)g_n64.rdram[off + 13u];
            float nz = (float)(int8_t)g_n64.rdram[off + 14u];
            float tnx = nx * mv[0] + ny * mv[4] + nz * mv[8];
            float tny = nx * mv[1] + ny * mv[5] + nz * mv[9];
            float tnz = nx * mv[2] + ny * mv[6] + nz * mv[10];
            float lsq = tnx * tnx + tny * tny + tnz * tnz;
            if (lsq > 1e-6f) {
                float inv = 1.0f / sqrtf(lsq);
                tnx *= inv; tny *= inv; tnz *= inv;
            }
            float lr = amb_r, lg = amb_g, lb = amb_b;
            for (int li = 0; li < s_num_lights; li++) {
                float dot = tnx * s_lights[li].dx + tny * s_lights[li].dy + tnz * s_lights[li].dz;
                if (dot > 0.0f) {
                    lr += dot * s_lights[li].r;
                    lg += dot * s_lights[li].g;
                    lb += dot * s_lights[li].b;
                }
            }
            v->r = (lr > 1.0f) ? 1.0f : lr;
            v->g = (lg > 1.0f) ? 1.0f : lg;
            v->b = (lb > 1.0f) ? 1.0f : lb;

            if (use_tex_gen) {
                v->s_texel = (tnx * 0.5f + 0.5f) * 32.0f;
                v->t_texel = (-tny * 0.5f + 0.5f) * 32.0f;
            }
        } else {
            v->r = (float)g_n64.rdram[off + 12u] * INV_255;
            v->g = (float)g_n64.rdram[off + 13u] * INV_255;
            v->b = (float)g_n64.rdram[off + 14u] * INV_255;
        }
    }
}

/* --- 뷰포트 / 조명 / MoveMem / MoveWord / SetOtherMode --- */
static void load_viewport_from_dram(uint32_t addr) {
    s_vp_scale_x = (float)(int16_t)read_be16(g_n64.rdram, addr +  0u) * 0.25f;
    s_vp_scale_y = (float)(int16_t)read_be16(g_n64.rdram, addr +  2u) * 0.25f;
    s_vp_scale_z = (float)(int16_t)read_be16(g_n64.rdram, addr +  4u);
    s_vp_trans_x = (float)(int16_t)read_be16(g_n64.rdram, addr +  8u) * 0.25f;
    s_vp_trans_y = (float)(int16_t)read_be16(g_n64.rdram, addr + 10u) * 0.25f;
    s_vp_trans_z = (float)(int16_t)read_be16(g_n64.rdram, addr + 12u);

    s_logical_x = 0.0f; s_logical_y = 0.0f;
    if (g_n64.vi_width > 320u && g_n64.vi_width <= 640u) {
        s_logical_w = (float)g_n64.vi_width;
        s_logical_h = (float)((g_n64.vi_width * 3u) >> 2);
    } else {
        s_logical_w = 320.0f; s_logical_h = 240.0f;
    }
    s_gl_vp_valid = false;
    s_gl_state_valid = false;
}

static void load_light_from_dram(int idx, uint32_t addr) {
    if (idx < 0 || idx > 7) return;
    s_lights[idx].r  = (float)g_n64.rdram[addr +  0u] * INV_255;
    s_lights[idx].g  = (float)g_n64.rdram[addr +  1u] * INV_255;
    s_lights[idx].b  = (float)g_n64.rdram[addr +  2u] * INV_255;
    s_lights[idx].dx = (float)(int8_t)g_n64.rdram[addr +  8u] / 127.0f;
    s_lights[idx].dy = (float)(int8_t)g_n64.rdram[addr +  9u] / 127.0f;
    s_lights[idx].dz = (float)(int8_t)g_n64.rdram[addr + 10u] / 127.0f;
}

static void insert_matrix_word(uint32_t offset, uint32_t w1) {
    uint16_t hi16 = (uint16_t)(w1 >> 16), lo16 = (uint16_t)(w1 & 0xFFFFu);
    if (offset < 32u) {
        uint32_t idx = offset >> 1;
        if (idx <= 14u) {
            double f0 = (double)s_mvp_mtx.m[idx];     s_mvp_mtx.m[idx]     = (float)((double)(int16_t)hi16 + (f0 - floor(f0)));
            double f1 = (double)s_mvp_mtx.m[idx + 1]; s_mvp_mtx.m[idx + 1] = (float)((double)(int16_t)lo16 + (f1 - floor(f1)));
        }
    } else if (offset < 64u) {
        uint32_t idx = (offset - 32u) >> 1;
        if (idx <= 14u) {
            s_mvp_mtx.m[idx]     = (float)(floor((double)s_mvp_mtx.m[idx])     + (double)hi16 / 65536.0);
            s_mvp_mtx.m[idx + 1] = (float)(floor((double)s_mvp_mtx.m[idx + 1]) + (double)lo16 / 65536.0);
        }
    }
}

/* --- 2D / RDP 명령 --- */
static void cmd_set_scissor(uint32_t w0, uint32_t w1) {
    float ulx = (float)((w0 >> 12) & 0xFFFu) * 0.25f - s_logical_x;
    float uly = (float)(w0 & 0xFFFu) * 0.25f - s_logical_y;
    float lrx = (float)((w1 >> 12) & 0xFFFu) * 0.25f - s_logical_x;
    float lry = (float)(w1 & 0xFFFu) * 0.25f - s_logical_y;

    GLint   sx = (GLint)(ulx * (float)g_n64.win_width / s_logical_w);
    GLsizei sw = (GLsizei)((lrx - ulx) * (float)g_n64.win_width / s_logical_w);
    GLsizei sh = (GLsizei)((lry - uly) * (float)g_n64.win_height / s_logical_h);
    GLint   sy = g_n64.win_height - (GLint)(lry * (float)g_n64.win_height / s_logical_h);

    if (sw > 0 && sh > 0) {
        s_scissor_active = true;
        s_scissor_x = sx; s_scissor_y = sy; s_scissor_w = sw; s_scissor_h = sh;
        glEnable(GL_SCISSOR_TEST);
        glScissor(sx, sy, sw, sh);
    }
}

static void cmd_fill_rect(uint32_t w0, uint32_t w1) {
    float xl = (float)((w0 >> 12) & 0xFFFu) * 0.25f;
    float yl = (float)(w0 & 0xFFFu) * 0.25f;
    float xh = (float)((w1 >> 12) & 0xFFFu) * 0.25f;
    float yh = (float)(w1 & 0xFFFu) * 0.25f;

    /* 부분 Z-클리어 (백미러/메인화면 시저 영역 격리) */
    if ((s_color_img_addr == s_depth_img_addr && s_depth_img_addr != 0u) || (s_fill_color == 0xFFFCFFFCu)) {
        GLint   zx = (GLint)((xh - s_logical_x) * (float)g_n64.win_width / s_logical_w);
        GLsizei zw = (GLsizei)((xl - xh + 1.0f) * (float)g_n64.win_width / s_logical_w);
        GLsizei zh = (GLsizei)((yl - yh + 1.0f) * (float)g_n64.win_height / s_logical_h);
        GLint   zy = g_n64.win_height - (GLint)((yl + 1.0f - s_logical_y) * (float)g_n64.win_height / s_logical_h);
        if (zw > 0 && zh > 0) {
            glEnable(GL_SCISSOR_TEST);
            glScissor(zx, zy, zw, zh);
            glDepthMask(GL_TRUE);
            glClear(GL_DEPTH_BUFFER_BIT);
            if (s_scissor_active) glScissor(s_scissor_x, s_scissor_y, s_scissor_w, s_scissor_h);
            else glDisable(GL_SCISSOR_TEST);
        }
        return;
    }

    uint32_t cyc = (s_other_mode_h >> 20) & 3u;
    float r = 0.0f, g = 0.0f, b = 0.0f, a = 1.0f;

    if (cyc == 3u) { /* G_CYC_FILL */
        xl += 1.0f; yl += 1.0f;
        uint16_t c16 = (uint16_t)(s_fill_color >> 16);
        r = (float)((c16 >> 11) & 31u) / 31.0f;
        g = (float)((c16 >>  6) & 31u) / 31.0f;
        b = (float)((c16 >>  1) & 31u) / 31.0f;
        if (xh <= s_logical_x + 2.0f && yh <= s_logical_y + 2.0f &&
            xl >= s_logical_x + s_logical_w - 4.0f && yl >= s_logical_y + s_logical_h - 4.0f) {
            glClearColor(r, g, b, 1.0f);
            glClear(GL_COLOR_BUFFER_BIT);
            return;
        }
    } else {
        if (s_other_mode_l & 0x4000u) {
            uint32_t bl_p = (cyc == 1u) ? ((s_other_mode_l >> 28) & 3u) : ((s_other_mode_l >> 30) & 3u);
            uint32_t bl_a = (cyc == 1u) ? ((s_other_mode_l >> 24) & 3u) : ((s_other_mode_l >> 26) & 3u);
            uint32_t bl_m = (cyc == 1u) ? ((s_other_mode_l >> 20) & 3u) : ((s_other_mode_l >> 22) & 3u);
            uint32_t bl_b = (cyc == 1u) ? ((s_other_mode_l >> 16) & 3u) : ((s_other_mode_l >> 18) & 3u);
            if ((bl_p == 1u && bl_m == 1u) || (bl_a == 3u && bl_m == 1u && bl_b == 0u)) return;
        }
        if (s_comb_use_prim)     { r = s_prim_r; g = s_prim_g; b = s_prim_b; a = s_prim_a; }
        else if (s_comb_use_env) { r = s_env_r;  g = s_env_g;  b = s_env_b;  a = s_env_a; }
    }

    glViewport(0, 0, g_n64.win_width, g_n64.win_height);
    glDisable(GL_TEXTURE_2D);
    glDisable(GL_DEPTH_TEST);
    glDepthMask(GL_FALSE);
    glDisable(GL_CULL_FACE);
    if (a < 0.99f) glEnable(GL_BLEND); else glDisable(GL_BLEND);

    glMatrixMode(GL_PROJECTION); glLoadIdentity();
    glOrtho(s_logical_x, s_logical_x + s_logical_w, s_logical_y + s_logical_h, s_logical_y, -1.0, 1.0);
    glMatrixMode(GL_MODELVIEW); glLoadIdentity();

    glColor4f(r, g, b, a);
    glBegin(GL_QUADS);
        glVertex2f(xh, yh); glVertex2f(xl, yh); glVertex2f(xl, yl); glVertex2f(xh, yl);
    glEnd();

    glMatrixMode(GL_PROJECTION); glLoadIdentity();
    glMatrixMode(GL_MODELVIEW);  glLoadIdentity();
    s_gl_state_valid = false; s_gl_vp_valid = false;
}

static void cmd_tex_rect(uint32_t w0, uint32_t w1, int16_t s_raw, int16_t t_raw,
                         int16_t dsdx, int16_t dtdy, bool is_flip) {
    float xl = (float)((w0 >> 12) & 0xFFFu) * 0.25f;
    float yl = (float)(w0 & 0xFFFu) * 0.25f;
    uint32_t tidx = (w1 >> 24) & 7u;
    float xh = (float)((w1 >> 12) & 0xFFFu) * 0.25f;
    float yh = (float)(w1 & 0xFFFu) * 0.25f;

    uint32_t cyc = (s_other_mode_h >> 20) & 3u;
    float ds, dt;
    if (cyc == 2u) { xl += 1.0f; yl += 1.0f; ds = (float)dsdx / 4096.0f; dt = (float)dtdy / 1024.0f; }
    else           { ds = (float)dsdx / 1024.0f; dt = (float)dtdy / 1024.0f; }

    bind_tile_texture(tidx);
    if (s_active_tex_w == 0 || s_active_tex_h == 0) return;

    float s0 = (float)s_raw * 0.03125f - (float)s_tiles[tidx].uls * 0.25f;
    float t0 = (float)t_raw * 0.03125f - (float)s_tiles[tidx].ult * 0.25f;
    float s1 = is_flip ? (s0 + (yl - yh) * ds) : (s0 + (xl - xh) * ds);
    float t1 = is_flip ? (t0 + (xl - xh) * dt) : (t0 + (yl - yh) * dt);

    float u0 = s0 / (float)s_active_tex_w, u1 = s1 / (float)s_active_tex_w;
    float v0 = t0 / (float)s_active_tex_h, v1 = t1 / (float)s_active_tex_h;

    glViewport(0, 0, g_n64.win_width, g_n64.win_height);
    apply_render_states(true);
    glEnable(GL_TEXTURE_2D);

    float r = 1.0f, g = 1.0f, b = 1.0f, a = 1.0f;
    if (cyc == 2u) {
        glTexEnvi(GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_MODULATE);
    } else {
        if (s_comb_tex_mode == 3) {
            if (s_comb_alpha_interp) {
                apply_tex_combine_interp();
                a = get_comb_alpha_val(s_comb_alpha_src_b);
            }
            else {
                set_tex_env_color(s_comb_blend_src_a, s_comb_blend_src_b, s_comb_blend_add_b);
                glTexEnvi(GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_BLEND);
                glTexEnvfv(GL_TEXTURE_ENV, GL_TEXTURE_ENV_COLOR, s_tex_env_color);
                if (s_comb_use_env_a)       a = s_env_a;
                else if (s_comb_use_prim_a) a = s_prim_a;
            }
            switch (s_comb_blend_src_b) {
            case 1: r = s_prim_r; g = s_prim_g; b = s_prim_b; break;
            case 2: r = s_env_r;  g = s_env_g;  b = s_env_b;  break;
            case 5: r = g = b = 0.0f; break;
            }
        }
        else {
            glTexEnvi(GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_MODULATE);
            if (s_comb_use_prim) { r = s_prim_r; g = s_prim_g; b = s_prim_b; }
            else if (s_comb_use_env) { r = s_env_r;  g = s_env_g;  b = s_env_b; }
            if (s_comb_use_env_a)       a = s_env_a;
            else if (s_comb_use_prim_a) a = s_prim_a;
        }
    }

    glMatrixMode(GL_PROJECTION); glLoadIdentity();
    glOrtho(s_logical_x, s_logical_x + s_logical_w, s_logical_y + s_logical_h, s_logical_y, -1.0, 1.0);
    glMatrixMode(GL_MODELVIEW); glLoadIdentity();

    glColor4f(r, g, b, a);
    glBegin(GL_QUADS);
    if (is_flip) {
        glTexCoord2f(u0, v0); glVertex2f(xh, yh);
        glTexCoord2f(u0, v1); glVertex2f(xl, yh);
        glTexCoord2f(u1, v1); glVertex2f(xl, yl);
        glTexCoord2f(u1, v0); glVertex2f(xh, yl);
    } else {
        glTexCoord2f(u0, v0); glVertex2f(xh, yh);
        glTexCoord2f(u1, v0); glVertex2f(xl, yh);
        glTexCoord2f(u1, v1); glVertex2f(xl, yl);
        glTexCoord2f(u0, v1); glVertex2f(xh, yl);
    }
    glEnd();

    glMatrixMode(GL_PROJECTION); glLoadIdentity();
    glMatrixMode(GL_MODELVIEW);  glLoadIdentity();
    s_gl_state_valid = false; s_gl_vp_valid = false;
}

/* --- TMEM 로드 / TLUT / S2DEX2 배경 --- */
static void cmd_load_block(uint32_t w0, uint32_t w1) {
    uint32_t t = (w1 >> 24) & 7u;
    uint32_t uls = ((w0 >> 12) & 0xFFFu) >> 2;
    uint32_t ult = (w0 & 0xFFFu) >> 2;
    uint32_t lrs = (w1 >> 12) & 0xFFFu;
    uint32_t texels = (lrs >= uls) ? (lrs - uls + 1u) : (lrs + 1u);

    uint32_t start_px = ult * s_timg_width + uls;
    uint32_t byte_len = 0u, start_off = 0u;
    switch (s_tiles[t].siz) {
    case 0: byte_len = (texels + 1u) >> 1; start_off = start_px >> 1; break;
    case 1: byte_len = texels;             start_off = start_px;      break;
    case 2: byte_len = texels * 2u;        start_off = start_px * 2u; break;
    default: byte_len = texels * 4u;       start_off = start_px * 4u; break;
    }

    uint32_t tmem_off = (s_tiles[t].tmem * 8u) & 0xFFFu;
    uint32_t src = s_timg_addr + start_off;
    if (tmem_off + byte_len > 4096u) byte_len = 4096u - tmem_off;
    if (src >= RDRAM_ALLOC_SIZE || byte_len == 0u) return;
    if (src + byte_len > RDRAM_ALLOC_SIZE) byte_len = RDRAM_ALLOC_SIZE - src;

    memcpy(s_tmem + tmem_off, g_n64.rdram + src, byte_len);

    int32_t dxt = (int32_t)(w1 & 0xFFFu);
    uint32_t w_end = (tmem_off + byte_len - 1u) >> 3;
    if (w_end > 511u) w_end = 511u;
    for (uint32_t wi = tmem_off >> 3; wi <= w_end; wi++) s_tmem_dxt[wi] = dxt;
    invalidate_all_tiles();
}

static void cmd_load_tile(uint32_t w0, uint32_t w1) {
    uint32_t t = (w1 >> 24) & 7u;
    uint32_t uls = ((w0 >> 12) & 0xFFFu) >> 2, ult = (w0 & 0xFFFu) >> 2;
    uint32_t lrs = ((w1 >> 12) & 0xFFFu) >> 2, lrt = (w1 & 0xFFFu) >> 2;
    if (lrs < uls || lrt < ult) return;
    uint32_t w = lrs - uls + 1u, h = lrt - ult + 1u;
    uint32_t bpp_num = (s_timg_siz == 0u) ? 1u : (s_timg_siz == 1u ? 2u : (s_timg_siz == 2u ? 4u : 8u));
    uint32_t src_stride = (s_timg_width * bpp_num) >> 1;
    uint32_t copy_bytes = (w * bpp_num + 1u) >> 1;
    uint32_t dst_stride = (s_tiles[t].siz == 3u) ? (s_tiles[t].line * 16u) : (s_tiles[t].line * 8u);
    if (dst_stride == 0u) dst_stride = copy_bytes;

    for (uint32_t row = 0; row < h; row++) {
        uint32_t src_off = s_timg_addr + (ult + row) * src_stride + ((uls * bpp_num) >> 1);
        uint32_t dst_off = (s_tiles[t].tmem * 8u + row * dst_stride) & 0xFFFu;
        if (src_off < RDRAM_ALLOC_SIZE && dst_off < 4096u) {
            uint32_t clen = copy_bytes;
            if (src_off + clen > RDRAM_ALLOC_SIZE) clen = RDRAM_ALLOC_SIZE - src_off;
            if (dst_off + clen > 4096u) clen = 4096u - dst_off;
            if (clen > 0u) {
                memcpy(s_tmem + dst_off, g_n64.rdram + src_off, clen);
                uint32_t w_end = (dst_off + clen - 1u) >> 3;
                if (w_end > 511u) w_end = 511u;
                for (uint32_t wi = dst_off >> 3; wi <= w_end; wi++) s_tmem_dxt[wi] = -1;
            }
        }
    }
    invalidate_all_tiles();
}

static void cmd_load_tlut(uint32_t w0, uint32_t w1) {
   
    
    uint32_t t = (w1 >> 24) & 7u;
    uint32_t cnt = (((w1 >> 12) & 0xFFFu) >> 2) + 1u;
    if (cnt > 256u) cnt = 256u;
    uint32_t pal_start = (s_tiles[t].tmem >= 0x100u) ? ((s_tiles[t].tmem - 0x100u) & 0xFFu) : 0u;
    uint32_t lut_type  = (s_other_mode_h >> 14) & 3u;

    uint32_t uls = ((w0 >> 12) & 0xFFFu) >> 2; uint32_t lrs = ((w1 >> 12) & 0xFFFu) >> 2; cnt = (lrs >= uls) ? (lrs - uls + 1u) : (lrs + 1u);

    for (uint32_t i = 0; i < cnt; i++) {
        uint32_t off = s_timg_addr + (uls+i) * 2u;
        
        if (off + 1u < RDRAM_ALLOC_SIZE) {
            uint32_t di = (pal_start + i) & 0xFFu;
            uint16_t p16 = read_be16(g_n64.rdram, off);
            if (lut_type == 3u) {
                s_tlut_r[di] = s_tlut_g[di] = s_tlut_b[di] = (uint8_t)(p16 >> 8);
                s_tlut_a[di] = (uint8_t)(p16 & 0xFFu);
            } else {
                uint8_t r5 = (p16 >> 11) & 31u, g5 = (p16 >> 6) & 31u, b5 = (p16 >> 1) & 31u;
                s_tlut_r[di] = (uint8_t)((r5 << 3) | (r5 >> 2));
                s_tlut_g[di] = (uint8_t)((g5 << 3) | (g5 >> 2));
                s_tlut_b[di] = (uint8_t)((b5 << 3) | (b5 >> 2));
                s_tlut_a[di] = (p16 & 1u) ? 255 : 0;
            }
        }
    }
    invalidate_all_tiles();
}

static void cmd_s2dex_bg(uint32_t w1, bool is_copy) {
    uint32_t obj = seg_to_phys(w1);
    if (obj + 31u >= RDRAM_ALLOC_SIZE) return;

    float    img_x   = (float)read_be16(g_n64.rdram, obj + 0u) * 0.03125f;
    uint32_t img_w   = read_be16(g_n64.rdram, obj + 2u) >> 2;
    float    frm_x   = (float)(int16_t)read_be16(g_n64.rdram, obj + 4u) * 0.25f;
    float    frm_w   = (float)read_be16(g_n64.rdram, obj + 6u) * 0.25f;
    float    img_y   = (float)read_be16(g_n64.rdram, obj + 8u) * 0.03125f;
    uint32_t img_h   = read_be16(g_n64.rdram, obj + 10u) >> 2;
    float    frm_y   = (float)(int16_t)read_be16(g_n64.rdram, obj + 12u) * 0.25f;
    float    frm_h   = (float)read_be16(g_n64.rdram, obj + 14u) * 0.25f;
    uint32_t img_phy = seg_to_phys(read_be32(g_n64.rdram, obj + 16u));
    uint32_t img_fmt = g_n64.rdram[obj + 22u];
    uint32_t img_siz = g_n64.rdram[obj + 23u];
    uint32_t img_pal = read_be16(g_n64.rdram, obj + 24u) & 0xFu;
    uint32_t img_flp = read_be16(g_n64.rdram, obj + 26u);

    if (img_w == 0 || img_h == 0 || frm_w <= 0.0f || frm_h <= 0.0f || img_phy >= RDRAM_ALLOC_SIZE) return;
    uint32_t copy_w = (img_w > 512u) ? 512u : img_w;
    uint32_t copy_h = (img_h > 256u) ? 256u : img_h;

    uint32_t bpp = (img_siz == 0u) ? 0u : (img_siz == 1u ? 1u : (img_siz == 3u ? 4u : 2u));
    uint32_t total = (bpp == 0u) ? ((img_w * copy_h) >> 1) : (img_w * copy_h * bpp);
    if (total == 0u || img_phy + total > RDRAM_ALLOC_SIZE) return;

    uint32_t hval = img_phy ^ (copy_w * 65537u) ^ (copy_h * 257u) ^ (img_fmt * 131u) ^ (img_siz * 17u);
    uint32_t step = (total >> 6) ? (total >> 6) : 1u;
    for (uint32_t i = 0; i < total; i += step) hval = (hval * 33u) ^ g_n64.rdram[img_phy + i];

    if (!s_bg_tex_id) glGenTextures(1, &s_bg_tex_id);
    if (s_bg_last_addr != img_phy || s_bg_last_hash != hval || s_bg_last_w != copy_w || s_bg_last_h != copy_h) {
        for (uint32_t y = 0; y < copy_h; y++) {
            uint8_t *dst = s_bg_rgba + y * 2048u;
            uint32_t src = img_phy + ((bpp == 0u) ? ((y * img_w) >> 1) : (y * img_w * bpp));
            if (img_fmt == 0u && img_siz == 2u) {
                for (uint32_t x = 0; x < copy_w; x++, src += 2u, dst += 4u) {
                    uint16_t p = read_be16(g_n64.rdram, src);
                    uint8_t r5 = (p >> 11) & 31u, g5 = (p >> 6) & 31u, b5 = (p >> 1) & 31u;
                    dst[0] = (uint8_t)((r5 << 3) | (r5 >> 2));
                    dst[1] = (uint8_t)((g5 << 3) | (g5 >> 2));
                    dst[2] = (uint8_t)((b5 << 3) | (b5 >> 2));
                    dst[3] = (p & 1u) ? 255 : 0;
                }
            } else if (img_fmt == 0u && img_siz == 3u) {
                memcpy(dst, g_n64.rdram + src, copy_w * 4u);
            } else if (img_fmt == 2u && img_siz == 1u) {
                for (uint32_t x = 0; x < copy_w; x++, src++, dst += 4u) {
                    uint8_t idx = g_n64.rdram[src];
                    dst[0] = s_tlut_r[idx]; dst[1] = s_tlut_g[idx];
                    dst[2] = s_tlut_b[idx]; dst[3] = s_tlut_a[idx];
                }
            } else if (img_fmt == 2u && img_siz == 0u) {
                for (uint32_t x = 0; x < copy_w; x++, dst += 4u) {
                    uint8_t b = g_n64.rdram[src + (x >> 1)];
                    uint8_t idx = (uint8_t)((img_pal * 16u + ((x & 1u) ? (b & 0xFu) : (b >> 4))) & 0xFFu);
                    dst[0] = s_tlut_r[idx]; dst[1] = s_tlut_g[idx];
                    dst[2] = s_tlut_b[idx]; dst[3] = s_tlut_a[idx];
                }
            }
        }
        glBindTexture(GL_TEXTURE_2D, s_bg_tex_id);
        glTexParameteri(GL_TEXTURE_2D, GL_TEXTURE_MIN_FILTER, GL_LINEAR);
        glTexParameteri(GL_TEXTURE_2D, GL_TEXTURE_MAG_FILTER, GL_LINEAR);
        glTexParameteri(GL_TEXTURE_2D, GL_TEXTURE_WRAP_S, GL_CLAMP_TO_EDGE);
        glTexParameteri(GL_TEXTURE_2D, GL_TEXTURE_WRAP_T, GL_CLAMP_TO_EDGE);
        glTexImage2D(GL_TEXTURE_2D, 0, GL_RGBA, 512, 256, 0, GL_RGBA, GL_UNSIGNED_BYTE, s_bg_rgba);
        s_bg_last_addr = img_phy; s_bg_last_hash = hval; s_bg_last_w = copy_w; s_bg_last_h = copy_h;
    } else {
        glBindTexture(GL_TEXTURE_2D, s_bg_tex_id);
    }

    float sw = is_copy ? 1.0f : ((float)read_be16(g_n64.rdram, obj + 28u) / 1024.0f);
    float sh = is_copy ? 1.0f : ((float)read_be16(g_n64.rdram, obj + 30u) / 1024.0f);
    if (sw <= 0.001f) sw = 1.0f;
    if (sh <= 0.001f) sh = 1.0f;

    float u0 = img_x / 512.0f, v0 = img_y / 256.0f;
    float u1 = (img_x + frm_w * sw) / 512.0f, v1 = (img_y + frm_h * sh) / 256.0f;
    if (img_flp & 1u) { float tmp = u0; u0 = u1; u1 = tmp; }

    glViewport(0, 0, g_n64.win_width, g_n64.win_height);
    glDisable(GL_DEPTH_TEST); glDepthMask(GL_FALSE);
    glDisable(GL_POLYGON_OFFSET_FILL); glDisable(GL_CULL_FACE); glDisable(GL_ALPHA_TEST);
    if (is_copy) glDisable(GL_BLEND); else glEnable(GL_BLEND);
    glEnable(GL_TEXTURE_2D);
    glTexEnvi(GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_MODULATE);

    glMatrixMode(GL_PROJECTION); glLoadIdentity();
    glOrtho(s_logical_x, s_logical_x + s_logical_w, s_logical_y + s_logical_h, s_logical_y, -1.0, 1.0);
    glMatrixMode(GL_MODELVIEW); glLoadIdentity();

    glColor4f(1.0f, 1.0f, 1.0f, 1.0f);
    glBegin(GL_QUADS);
        glTexCoord2f(u0, v0); glVertex2f(frm_x,         frm_y);
        glTexCoord2f(u1, v0); glVertex2f(frm_x + frm_w, frm_y);
        glTexCoord2f(u1, v1); glVertex2f(frm_x + frm_w, frm_y + frm_h);
        glTexCoord2f(u0, v1); glVertex2f(frm_x,         frm_y + frm_h);
    glEnd();

    glMatrixMode(GL_PROJECTION); glLoadIdentity();
    glMatrixMode(GL_MODELVIEW);  glLoadIdentity();
    s_active_tex_id = 0; invalidate_all_tiles();
    s_gl_state_valid = false; s_gl_vp_valid = false;
}

typedef struct {
    uint32_t seq, tri, cmd, w0, w1, omH, omL, geom;
} DlDumpRec;
static DlDumpRec s_dl_tail[1024];

/* =============================================================================
 * 통합 디스플레이 리스트 인터프리터 (F3D / F3DEX / F3DEX2 / F3DWRUS)
 * ============================================================================= */
void f3d_process_display_list(uint32_t start_addr) {
    s_gl_state_valid = false; s_gl_vp_valid = false;
    uint32_t pc = seg_to_phys(start_addr);
    s_dl_stack_ptr = 0;
    s_mv_ptr = 0;
    set_identity(&s_mv_stack[0]);
    update_mvp();
    s_active_tex_id = 0;
    invalidate_all_tiles();
    s_in_tri_batch = false;
    g_n64.f3d_tri_count = 0;

    s_logical_x = 0.0f; s_logical_y = 0.0f;
    s_logical_w = 320.0f; s_logical_h = 240.0f;
    s_vp_scale_z = 511.0f; s_vp_trans_z = 511.0f;
    s_prim_depth_z = 1.0f;
    s_scissor_active = false;

    bool is_ex2  = (g_n64.gfx_ucode == UCODE_F3DEX2);
    bool is_ex1  = (g_n64.gfx_ucode == UCODE_F3DEX);
    bool is_wrus = (g_n64.gfx_ucode == UCODE_F3DWRUS);

    glViewport(0, 0, g_n64.win_width, g_n64.win_height);
    glDepthRange(0.0, 1.0);
    glDisable(GL_SCISSOR_TEST);
    glMatrixMode(GL_PROJECTION); glLoadIdentity();
    glMatrixMode(GL_MODELVIEW);  glLoadIdentity();


    bool do_dump = false;
    uint32_t dump_total = 0;
    if (g_n64.dump_next_dl) {
        g_n64.dump_next_dl = false;
        do_dump = true;
    }
    /*
    FILE *dump_fp = NULL;
    int dump_lines = 0;
    if (g_n64.dump_next_dl) {
        g_n64.dump_next_dl = false;
        dump_fp = fopen("dl_dump.txt", "w");
        if (dump_fp) {
            fprintf(dump_fp, "Ucode=%u Start=0x%08X GfxCnt=%u\n",
                    g_n64.gfx_ucode, start_addr, g_n64.rsp_gfx_count);
        }
    } */

    for (uint32_t cmd_count = 0; cmd_count < 120000u; cmd_count++) {
        if (pc + 7u >= RDRAM_ALLOC_SIZE) break;
        uint32_t w0 = read_be32(g_n64.rdram, pc);
        uint32_t w1 = read_be32(g_n64.rdram, pc + 4u);
        pc += 8u;
        uint32_t cmd = w0 >> 24;


        if (do_dump) {
            DlDumpRec* r = &s_dl_tail[dump_total & 1023u];
            r->seq = dump_total; r->tri = g_n64.f3d_tri_count;
            r->cmd = cmd; r->w0 = w0; r->w1 = w1;
            r->omH = s_other_mode_h; r->omL = s_other_mode_l;
            r->geom = s_geom_mode;
            dump_total++;
        }
        /*
        if (dump_fp && dump_lines < 6000) {
            fprintf(dump_fp, "%03d tri=%u op=0x%02X w0=0x%08X w1=0x%08X omH=0x%08X omL=0x%08X\n",
                    dump_lines++, g_n64.f3d_tri_count, cmd, w0, w1, s_other_mode_h, s_other_mode_l);
        } */

        /* 1. 공통 RDP 명령 (0xE4..0xFF) */
        if (cmd >= 0xE4u) {
            switch (cmd) {
                case 0xEAu: case 0xEBu: case 0xECu: case 0xF9u: break;
                case 0xE6u: case 0xE7u: case 0xE8u: case 0xE9u: break;
                case 0xE4u: case 0xE5u: {
                    flush_tri_batch();
                    int16_t s_raw = 0, t_raw = 0, dsdx = 1024, dtdy = 1024;
                    if (pc + 7u < RDRAM_ALLOC_SIZE) {
                        uint32_t nw0 = read_be32(g_n64.rdram, pc);
                        uint32_t nw1 = read_be32(g_n64.rdram, pc + 4u);
                        uint32_t ncmd = nw0 >> 24;
                        if (ncmd == 0xE1u || ncmd == 0xB4u || ncmd == 0xB3u) {
                            s_raw = (int16_t)(nw1 >> 16);
                            t_raw = (int16_t)(nw1 & 0xFFFFu);
                            pc += 8u;
                            if (pc + 7u < RDRAM_ALLOC_SIZE) {
                                nw0 = read_be32(g_n64.rdram, pc);
                                nw1 = read_be32(g_n64.rdram, pc + 4u);
                                ncmd = nw0 >> 24;
                                if (ncmd == 0xF1u || ncmd == 0xB3u || (!is_ex1 && ncmd == 0xB2u)) {
                                    dsdx = (int16_t)(nw1 >> 16);
                                    dtdy = (int16_t)(nw1 & 0xFFFFu);
                                    pc += 8u;
                                }
                            }
                        }
                    }
                    cmd_tex_rect(w0, w1, s_raw, t_raw, dsdx, dtdy, cmd == 0xE5u);
                    break;
                }
                case 0xEDu: flush_tri_batch(); cmd_set_scissor(w0, w1); break;
                case 0xEEu: flush_tri_batch(); s_prim_depth_z = ((float)((w1 >> 16) & 0x7FFFu) / 16383.5f) - 1.0f; break;
                case 0xEFu: flush_tri_batch(); s_other_mode_h = w0 & 0xFFFFFFu; s_other_mode_l = w1; decode_combine(); invalidate_all_tiles(); break;
                case 0xF0u: flush_tri_batch(); cmd_load_tlut(w0,w1); break;
                case 0xF1u: s_half2 = w1; break;
                case 0xF2u: {
                    flush_tri_batch();
                    uint32_t t = (w1 >> 24) & 7u;
                    s_tiles[t].uls = (w0 >> 12) & 0xFFFu; s_tiles[t].ult = w0 & 0xFFFu;
                    s_tiles[t].lrs = (w1 >> 12) & 0xFFFu; s_tiles[t].lrt = w1 & 0xFFFu;
                    s_tile_cached[t] = false;
                    break;
                }
                case 0xF3u: flush_tri_batch(); cmd_load_block(w0, w1); break;
                case 0xF4u: flush_tri_batch(); cmd_load_tile(w0, w1); break;
                case 0xF5u: {
                    flush_tri_batch();
                    uint32_t t = (w1 >> 24) & 7u;
                    s_tiles[t].fmt     = (w0 >> 21) & 7u;
                    s_tiles[t].siz     = (w0 >> 19) & 3u;
                    s_tiles[t].line    = (w0 >>  9) & 0x1FFu;
                    s_tiles[t].tmem    = w0 & 0x1FFu;
                    s_tiles[t].palette = (w1 >> 20) & 0xFu;
                    s_tiles[t].cm_t    = (w1 >> 18) & 3u;
                    s_tiles[t].mask_t  = (w1 >> 14) & 0xFu;
                    s_tiles[t].shift_t = (w1 >> 10) & 0xFu;
                    s_tiles[t].cm_s    = (w1 >>  8) & 3u;
                    s_tiles[t].mask_s  = (w1 >>  4) & 0xFu;
                    s_tiles[t].shift_s = w1 & 0xFu;
                    s_tile_cached[t] = false;
                    break;
                }
                case 0xF6u: flush_tri_batch(); cmd_fill_rect(w0, w1); break;
                case 0xF7u: s_fill_color = w1; break;
                case 0xF8u:
                    s_fog_r = (float)(w1 >> 24) * INV_255; s_fog_g = (float)((w1 >> 16) & 0xFFu) * INV_255;
                    s_fog_b = (float)((w1 >> 8) & 0xFFu) * INV_255; s_fog_a = (float)(w1 & 0xFFu) * INV_255;
                    break;
                case 0xFAu:
                    flush_tri_batch();
                    s_prim_r = (float)(w1 >> 24) * INV_255; s_prim_g = (float)((w1 >> 16) & 0xFFu) * INV_255;
                    s_prim_b = (float)((w1 >> 8) & 0xFFu) * INV_255; s_prim_a = (float)(w1 & 0xFFu) * INV_255;
                    break;
                case 0xFBu:
                    flush_tri_batch();
                    s_env_r = (float)(w1 >> 24) * INV_255; s_env_g = (float)((w1 >> 16) & 0xFFu) * INV_255;
                    s_env_b = (float)((w1 >> 8) & 0xFFu) * INV_255; s_env_a = (float)(w1 & 0xFFu) * INV_255;
                    break;
                case 0xFCu: flush_tri_batch(); s_combine_hi = w0; s_combine_lo = w1; decode_combine(); break;
                case 0xFDu:
                    s_timg_fmt   = (w0 >> 21) & 7u;
                    s_timg_siz   = (w0 >> 19) & 3u;
                    s_timg_width = (w0 & 0xFFFu) + 1u;
                    s_timg_addr  = seg_to_phys(w1);
                    break;
                case 0xFEu: s_depth_img_addr = seg_to_phys(w1); break;
                case 0xFFu: flush_tri_batch(); s_color_img_width = (w0 & 0xFFFu) + 1u; s_color_img_addr = seg_to_phys(w1); break;
                default:
                    dbg_trap_once(DBG_CAT_F3D, (g_n64.gfx_ucode << 8) | cmd, w0, w1, "Unimpl GFX Cmd");
                    break;
            }
        }
        /* 2. F3DEX2 / F3DZEX */
        else if (is_ex2) {
            switch (cmd) {
                case 0x03u: break;
                case 0x00u: case 0xC0u: break;
                case 0x01u: {
                    flush_tri_batch();
                    uint32_t n  = (w0 >> 12) & 0xFFu;
                    int32_t  v0 = (int32_t)((w0 & 0xFFu) >> 1) - (int32_t)n;
                    if (v0 < 0) v0 = 0;
                    load_vertices((uint32_t)v0, n, seg_to_phys(w1), 31u);
                    break;
                }
                case 0x02u: {
                    flush_tri_batch();
                    uint32_t where = (w0 >> 16) & 0xFFu;
                    uint32_t slot  = (w0 & 0xFFFFu) >> 1;
                    if (slot <= 31u) {
                        if (where == 0x10u) {
                            s_vtx[slot].r = (float)(w1 >> 24) * INV_255;
                            s_vtx[slot].g = (float)((w1 >> 16) & 0xFFu) * INV_255;
                            s_vtx[slot].b = (float)((w1 >>  8) & 0xFFu) * INV_255;
                            s_vtx[slot].a = (float)(w1 & 0xFFu) * INV_255;
                        } else if (where == 0x14u) {
                            s_vtx[slot].s_texel = (float)(int16_t)(w1 >> 16) * 0.03125f;
                            s_vtx[slot].t_texel = (float)(int16_t)(w1 & 0xFFFFu) * 0.03125f;
                        }
                    }
                    break;
                }
                case 0x04u: { /* G_BRANCH_Z */
                    flush_tri_batch();
                    uint32_t vi = (w0 & 0xFFFu) >> 1;
                    if (vi <= 31u) {
                        if (s_vtx[vi].cw <= 0.0001f) {
                            if ((int32_t)w1 >= 0) pc = seg_to_phys(s_half1);
                        } else {
                            double sz = ((double)s_vtx[vi].cz / (double)s_vtx[vi].cw) * (double)s_vp_scale_z + (double)s_vp_trans_z;
                            if (sz < 0.0) sz = 0.0; else if (sz > 1023.0) sz = 1023.0;
                            if ((sz * 65536.0) <= (double)(int32_t)w1) pc = seg_to_phys(s_half1);
                        }
                    }
                    break;
                }
                case 0x05u:
                    emit_triangle(((w0 >> 16) & 0xFFu) >> 1, ((w0 >> 8) & 0xFFu) >> 1, (w0 & 0xFFu) >> 1);
                    break;
                case 0x06u: case 0x07u:
                    emit_triangle(((w0 >> 16) & 0xFFu) >> 1, ((w0 >> 8) & 0xFFu) >> 1, (w0 & 0xFFu) >> 1);
                    emit_triangle(((w1 >> 16) & 0xFFu) >> 1, ((w1 >> 8) & 0xFFu) >> 1, (w1 & 0xFFu) >> 1);
                    break;
                case 0x09u: flush_tri_batch(); cmd_s2dex_bg(w1, false); break;
                case 0x0Au: flush_tri_batch(); cmd_s2dex_bg(w1, true);  break;
                case 0xD7u:
                    flush_tri_batch();
                    s_tex_tile    = (w0 >> 8) & 7u;
                    s_tex_on      = (w0 & 0xFFu) != 0;
                    s_tex_scale_s = (float)(w1 >> 16) / 65536.0f;
                    s_tex_scale_t = (float)(w1 & 0xFFFFu) / 65536.0f;
                    break;
                case 0xD8u: {
                    flush_tri_batch();
                    int np = (int)(w1 >> 6);
                    if (np < 1) np = 1;
                    s_mv_ptr -= np;
                    if (s_mv_ptr < 0) s_mv_ptr = 0;
                    update_mvp();
                    break;
                }
                case 0xD9u:
                    flush_tri_batch();
                    s_geom_mode = (s_geom_mode & (w0 & 0xFFFFFFu)) | w1;
                    break;
                case 0xDAu: {
                    flush_tri_batch();
                    uint32_t p = (w0 & 0xFFu) ^ 1u;
                    apply_matrix_op(seg_to_phys(w1), (p & 4u) != 0, (p & 2u) != 0, (p & 1u) != 0);
                    break;
                }
                case 0xDBu: {
                    uint32_t idx = (w0 >> 16) & 0xFFu, off = w0 & 0xFFFFu;
                    if (idx == 0u)      { flush_tri_batch(); insert_matrix_word(off, w1); }
                    else if (idx == 2u) { int n = (int)((w1 & 0x7FFFFFFFu) / 24u); s_num_lights = (n > 7) ? 7 : n; }
                    else if (idx == 6u) { s_segments[(off >> 2) & 0xFu] = w1 & 0xFFFFFFu; }
                    break;
                }
                case 0xDCu: {
                    flush_tri_batch();
                    uint32_t idx = w0 & 0xFFu, roff = (w0 >> 8) & 0xFFu, addr = seg_to_phys(w1);
                    if (addr + 15u < RDRAM_ALLOC_SIZE) {
                        if (idx == 2u)       { load_n64_matrix(addr, &s_mv_stack[s_mv_ptr]); update_mvp(); }
                        else if (idx == 6u)  { load_n64_matrix(addr, &s_proj_mtx); update_mvp(); }
                        else if (idx == 8u)  { load_viewport_from_dram(addr); }
                        else if (idx == 10u && roff >= 6u) { load_light_from_dram((int)((roff - 6u) / 3u), addr); }
                        else if (idx == 14u) { load_n64_matrix(addr, &s_mvp_mtx); }
                    }
                    break;
                }
                case 0xDEu: {
                    uint32_t target = seg_to_phys(w1);
                    if (((w0 >> 16) & 0xFFu) == 0u && s_dl_stack_ptr < 64) s_dl_stack[s_dl_stack_ptr++] = pc;
                    pc = target;
                    break;
                }
                case 0xDFu:
                    if (s_dl_stack_ptr > 0) pc = s_dl_stack[--s_dl_stack_ptr];
                    else goto end_dl;
                    break;
                case 0xE1u: s_half1 = w1; break;
                case 0xE2u: case 0xE3u: {
                    flush_tri_batch();
                    uint32_t len = (w0 & 0xFFu) + 1u;
                    int32_t  sh  = 32 - (int32_t)((w0 >> 8) & 0xFFu) - (int32_t)len;
                    if (sh < 0) sh = 0;
                    uint32_t mask = (len >= 32u) ? 0xFFFFFFFFu : (((1u << len) - 1u) << sh);
                    if (cmd == 0xE3u) { s_other_mode_h = (s_other_mode_h & ~mask) | (w1 & mask); decode_combine(); invalidate_all_tiles(); }
                    else              { s_other_mode_l = (s_other_mode_l & ~mask) | (w1 & mask); }
                    break;
                }
                default:
                    dbg_trap_once(DBG_CAT_F3D, (g_n64.gfx_ucode << 8) | cmd, w0, w1, "Unimpl GFX Cmd");
                    break;
            }
        }
        /* 3. F3D / F3DEX / F3DWRUS */
        else {
            switch (cmd) {
                case 0x01u: {
                    flush_tri_batch();
                    uint32_t p = (w0 >> 16) & 0xFFu;
                    apply_matrix_op(seg_to_phys(w1), (p & 1u) != 0, (p & 2u) != 0, (p & 4u) != 0);
                    break;
                }
                case 0x03u: {
                    flush_tri_batch();
                    uint32_t idx = (w0 >> 16) & 0xFFu, addr = seg_to_phys(w1);
                    if (addr + 15u < RDRAM_ALLOC_SIZE) {
                        if (idx == 0x80u) load_viewport_from_dram(addr);
                        else if (idx >= 0x86u && idx <= 0x94u) load_light_from_dram((int)((idx - 0x86u) >> 1), addr);
                    }
                    break;
                }
                case 0x04u:
                    flush_tri_batch();
                    if (is_wrus) {
                        uint32_t v0 = ((w0 >> 16) & 0xFFu) / 5u;
                        uint32_t n  = (w0 >> 9) & 0x7Fu;
                        if (n == 0u) n = ((w0 & 0xFFFFu) + 1u) >> 4;
                        load_vertices(v0, n, seg_to_phys(w1), 31u);
                    } else if (is_ex1) {
                        load_vertices(((w0 >> 16) & 0xFFu) >> 1, (w0 >> 10) & 0x3Fu, seg_to_phys(w1), 31u);
                    } else {
                        load_vertices((w0 >> 16) & 0xFu, ((w0 >> 20) & 0xFu) + 1u, seg_to_phys(w1), 15u);
                    }
                    break;
                case 0x06u: {
                    uint32_t target = seg_to_phys(w1);
                    if (((w0 >> 16) & 0xFFu) == 0u && s_dl_stack_ptr < 64) s_dl_stack[s_dl_stack_ptr++] = pc;
                    pc = target;
                    break;
                }
                case 0xB0u: /* F3DEX G_BRANCH_Z */
                    if (is_ex1) {
                        flush_tri_batch();
                        uint32_t vi = (w0 & 0xFFFu) >> 1;
                        if (vi <= 31u) {
                            if (s_vtx[vi].cw <= 0.0001f) {
                                if ((int32_t)w1 >= 0) pc = seg_to_phys(s_half1);
                            }
                            else {
                                double sz = ((double)s_vtx[vi].cz / (double)s_vtx[vi].cw) * (double)s_vp_scale_z + (double)s_vp_trans_z;
                                if (sz < 0.0) sz = 0.0; else if (sz > 1023.0) sz = 1023.0;
                                if ((sz * 65536.0) <= (double)(int32_t)w1) pc = seg_to_phys(s_half1);
                            }
                        }
                    }
                    break;
                case 0xB1u:
                    if (is_wrus) {
                        emit_triangle(((w0 >> 16) & 0xFFu) / 5u, ((w0 >> 8) & 0xFFu) / 5u, (w0 & 0xFFu) / 5u);
                        emit_triangle(((w1 >> 16) & 0xFFu) / 5u, ((w1 >> 8) & 0xFFu) / 5u, (w1 & 0xFFu) / 5u);
                    } else {
                        emit_triangle(((w0 >> 16) & 0xFFu) >> 1, ((w0 >> 8) & 0xFFu) >> 1, (w0 & 0xFFu) >> 1);
                        emit_triangle(((w1 >> 16) & 0xFFu) >> 1, ((w1 >> 8) & 0xFFu) >> 1, (w1 & 0xFFu) >> 1);
                    }
                    break;
                //case 0xB2u: case 0xB3u: s_half2 = w1; break;
                case 0xB2u: /* F3DEX G_MODIFYVTX */
                    if (is_ex1) {
                        flush_tri_batch();
                        uint32_t where = (w0 >> 16) & 0xFFu;
                        uint32_t slot = (w0 & 0xFFFFu) >> 1;
                        if (slot <= 31u) {
                            if (where == 0x10u) {
                                s_vtx[slot].r = (float)(w1 >> 24) * INV_255;
                                s_vtx[slot].g = (float)((w1 >> 16) & 0xFFu) * INV_255;
                                s_vtx[slot].b = (float)((w1 >> 8) & 0xFFu) * INV_255;
                                s_vtx[slot].a = (float)(w1 & 0xFFu) * INV_255;
                            }
                            else if (where == 0x14u) {
                                s_vtx[slot].s_texel = (float)(int16_t)(w1 >> 16) * 0.03125f;
                                s_vtx[slot].t_texel = (float)(int16_t)(w1 & 0xFFFFu) * 0.03125f;
                            }
                        }
                    }
                    else {
                        s_half2 = w1;
                    }
                    break;
                case 0xB3u:
                    s_half2 = w1;
                    break;
                case 0xB4u: s_half1 = w1; break;
                case 0xB5u:
                    if (is_wrus) {
                        uint32_t a = (w1 >> 24) / 5u, b = ((w1 >> 16) & 0xFFu) / 5u;
                        uint32_t c = ((w1 >> 8) & 0xFFu) / 5u, d = (w1 & 0xFFu) / 5u;
                        emit_triangle(a, b, c); emit_triangle(a, c, d);
                    } else if (is_ex1) {
                        uint32_t a = ((w1 >> 16) & 0xFFu) >> 1, b = ((w1 >> 8) & 0xFFu) >> 1;
                        uint32_t c = (w1 & 0xFFu) >> 1, d = (w1 >> 24) >> 1;
                        emit_triangle(a, b, c); emit_triangle(a, c, d);
                    }
                    break;
                case 0xB6u: flush_tri_batch(); s_geom_mode &= ~w1; break;
                case 0xB7u: flush_tri_batch(); s_geom_mode |=  w1; break;
                case 0xB8u:
                    if (s_dl_stack_ptr > 0) pc = s_dl_stack[--s_dl_stack_ptr];
                    else goto end_dl;
                    break;
                case 0xB9u: case 0xBAu: {
                    flush_tri_batch();
                    uint32_t sh = (w0 >> 8) & 0xFFu, len = w0 & 0xFFu;
                    uint32_t mask = (len >= 32u) ? 0xFFFFFFFFu : ((len == 0u) ? 0u : (((1u << len) - 1u) << sh));
                    if (cmd == 0xBAu) { s_other_mode_h = (s_other_mode_h & ~mask) | w1; decode_combine(); invalidate_all_tiles(); }
                    else              { s_other_mode_l = (s_other_mode_l & ~mask) | w1; }
                    break;
                }
                case 0xBBu:
                    flush_tri_batch();
                    s_tex_tile    = (w0 >> 8) & 7u;
                    s_tex_on      = (w0 & 0xFFu) != 0;
                    s_tex_scale_s = (float)(w1 >> 16) / 65536.0f;
                    s_tex_scale_t = (float)(w1 & 0xFFFFu) / 65536.0f;
                    break;
                case 0xBCu: {
                    uint32_t idx = w0 & 0xFFu, off = (w0 >> 8) & 0xFFFFu;
                    if (idx == 2u) { int n = (int)((w1 & 0x7FFFFFFFu) >> 5) - 1; s_num_lights = (n < 0) ? 0 : (n > 7 ? 7 : n); }
                    else if (idx == 6u) { s_segments[(off >> 2) & 0xFu] = w1 & 0xFFFFFFu; }
                    break;
                }
                case 0xBDu:
                    flush_tri_batch();
                    if (s_mv_ptr > 0) { s_mv_ptr--; update_mvp(); }
                    break;
                case 0xBFu:
                    if (is_wrus)     emit_triangle(((w1 >> 16) & 0xFFu) / 5u,  ((w1 >> 8) & 0xFFu) / 5u,  (w1 & 0xFFu) / 5u);
                    else if (is_ex1) emit_triangle(((w1 >> 16) & 0xFFu) >> 1,  ((w1 >> 8) & 0xFFu) >> 1,  (w1 & 0xFFu) >> 1);
                    else             emit_triangle(((w1 >> 16) & 0xFFu) / 10u, ((w1 >> 8) & 0xFFu) / 10u, (w1 & 0xFFu) / 10u);
                    break;
                default:
                    dbg_trap_once(DBG_CAT_F3D, (g_n64.gfx_ucode << 8) | cmd, w0, w1, "Unimpl GFX Cmd");
                    break;
            }
        }
    }

end_dl:
    flush_tri_batch();

    if (do_dump) {
        FILE* dump_fp = fopen("dl_dump.txt", "w");
        if (dump_fp) {
            uint32_t start_i = (dump_total > 1024u) ? (dump_total - 1024u) : 0u;
            fprintf(dump_fp, "Ucode=%u Start=0x%08X TotalCmds=%u TailFrom=%u Tri=%u\n",
                g_n64.gfx_ucode, start_addr, dump_total, start_i, g_n64.f3d_tri_count);
            for (uint32_t i = start_i; i < dump_total; i++) {
                const DlDumpRec* r = &s_dl_tail[i & 1023u];
                fprintf(dump_fp, "%04u tri=%u op=0x%02X w0=0x%08X w1=0x%08X omH=0x%08X omL=0x%08X gm=0x%08X\n",
                    r->seq, r->tri, r->cmd, r->w0, r->w1, r->omH, r->omL, r->geom);
            }
            fclose(dump_fp);
        }
    }
    /*
    if (dump_fp) {
        fprintf(dump_fp, "End: Tri=%u\n", g_n64.f3d_tri_count);
        fclose(dump_fp);
    }*/
    glDisable(GL_SCISSOR_TEST);
    g_n64.frame_rendered = true;
}

void f3d_save_state(FILE* fp) {
    fwrite(s_segments, sizeof(s_segments), 1, fp);
    fwrite(&s_geom_mode, sizeof(s_geom_mode), 1, fp);
    fwrite(&s_other_mode_l, sizeof(s_other_mode_l), 1, fp);
    fwrite(&s_other_mode_h, sizeof(s_other_mode_h), 1, fp);
    fwrite(&s_combine_hi, sizeof(s_combine_hi), 1, fp);
    fwrite(&s_combine_lo, sizeof(s_combine_lo), 1, fp);
    fwrite(&s_fill_color, sizeof(s_fill_color), 1, fp);
    fwrite(&s_prim_r, sizeof(float), 1, fp); fwrite(&s_prim_g, sizeof(float), 1, fp);
    fwrite(&s_prim_b, sizeof(float), 1, fp); fwrite(&s_prim_a, sizeof(float), 1, fp);
    fwrite(&s_env_r, sizeof(float), 1, fp); fwrite(&s_env_g, sizeof(float), 1, fp);
    fwrite(&s_env_b, sizeof(float), 1, fp); fwrite(&s_env_a, sizeof(float), 1, fp);
    fwrite(&s_color_img_addr, sizeof(s_color_img_addr), 1, fp);
    fwrite(&s_color_img_width, sizeof(s_color_img_width), 1, fp);
    fwrite(&s_depth_img_addr, sizeof(s_depth_img_addr), 1, fp);
    fwrite(s_tiles, sizeof(s_tiles), 1, fp);
    fwrite(s_tmem, sizeof(s_tmem), 1, fp);
    fwrite(s_tmem_dxt, sizeof(s_tmem_dxt), 1, fp);
    fwrite(s_tlut_r, sizeof(s_tlut_r), 1, fp);
    fwrite(s_tlut_g, sizeof(s_tlut_g), 1, fp);
    fwrite(s_tlut_b, sizeof(s_tlut_b), 1, fp);
    fwrite(s_tlut_a, sizeof(s_tlut_a), 1, fp);
}

bool f3d_load_state(FILE* fp) {
    bool ok = true;
    ok = ok && fread(s_segments, sizeof(s_segments), 1, fp) == 1;
    ok = ok && fread(&s_geom_mode, sizeof(s_geom_mode), 1, fp) == 1;
    ok = ok && fread(&s_other_mode_l, sizeof(s_other_mode_l), 1, fp) == 1;
    ok = ok && fread(&s_other_mode_h, sizeof(s_other_mode_h), 1, fp) == 1;
    ok = ok && fread(&s_combine_hi, sizeof(s_combine_hi), 1, fp) == 1;
    ok = ok && fread(&s_combine_lo, sizeof(s_combine_lo), 1, fp) == 1;
    ok = ok && fread(&s_fill_color, sizeof(s_fill_color), 1, fp) == 1;
    ok = ok && fread(&s_prim_r, sizeof(float), 1, fp) == 1 && fread(&s_prim_g, sizeof(float), 1, fp) == 1;
    ok = ok && fread(&s_prim_b, sizeof(float), 1, fp) == 1 && fread(&s_prim_a, sizeof(float), 1, fp) == 1;
    ok = ok && fread(&s_env_r, sizeof(float), 1, fp) == 1 && fread(&s_env_g, sizeof(float), 1, fp) == 1;
    ok = ok && fread(&s_env_b, sizeof(float), 1, fp) == 1 && fread(&s_env_a, sizeof(float), 1, fp) == 1;
    ok = ok && fread(&s_color_img_addr, sizeof(s_color_img_addr), 1, fp) == 1;
    ok = ok && fread(&s_color_img_width, sizeof(s_color_img_width), 1, fp) == 1;
    ok = ok && fread(&s_depth_img_addr, sizeof(s_depth_img_addr), 1, fp) == 1;
    ok = ok && fread(s_tiles, sizeof(s_tiles), 1, fp) == 1;
    ok = ok && fread(s_tmem, sizeof(s_tmem), 1, fp) == 1;
    ok = ok && fread(s_tmem_dxt, sizeof(s_tmem_dxt), 1, fp) == 1;
    ok = ok && fread(s_tlut_r, sizeof(s_tlut_r), 1, fp) == 1;
    ok = ok && fread(s_tlut_g, sizeof(s_tlut_g), 1, fp) == 1;
    ok = ok && fread(s_tlut_b, sizeof(s_tlut_b), 1, fp) == 1;
    ok = ok && fread(s_tlut_a, sizeof(s_tlut_a), 1, fp) == 1;

    decode_combine();
    invalidate_all_tiles();
    s_in_tri_batch = false;
    s_gl_state_valid = false;
    s_gl_vp_valid = false;
    s_active_tex_id = 0;
    s_bg_last_addr = 0xFFFFFFFFu;
    return ok;
}