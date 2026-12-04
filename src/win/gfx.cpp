// The DirectX 11 renderer: see gfx.h.
#include "gfx.h"

#include <d3d11.h>
#include <d3dcompiler.h>
#include <dwrite.h>
#include <dxgi1_2.h>

#include <math.h>
#include <stdlib.h>
#include <string.h>

#include <algorithm>
#include <memory>
#include <unordered_map>

namespace gfx {

// A font at a size, and what has been made of it so far.
struct Font {
    struct Glyph {
        int ax = 0, ay = 0;      // where it is in the atlas
        int w = 0, h = 0;        // its size there (0: nothing to draw, as for a space)
        int left = 0, top = 0;   // from the pen on the baseline to its top left
    };
    std::wstring family;
    float px = 0;
    int weight = 400;
    bool italic = false;
    IDWriteFontFace* face = nullptr;
    float scale = 0;             // pixels per design unit
    float ascent = 0, descent = 0, line = 0;
    std::unordered_map<UINT32, UINT16> index;    // character -> glyph
    std::unordered_map<UINT16, float> advance;   // glyph -> how far the pen moves
    std::unordered_map<UINT16, Glyph> glyphs;
    std::unordered_map<UINT32, Font*> other;     // a character this font lacks -> the font that has it (null: none has)
};

struct Target {
    HWND hwnd = nullptr;
    IDXGISwapChain1* swap = nullptr;  // a window's; none for a picture in memory
    ID3D11Texture2D* tex = nullptr;
    ID3D11RenderTargetView* view = nullptr;
    int w = 0, h = 0;
};

struct Sheet {
    ID3D11Texture2D* tex = nullptr;
    ID3D11ShaderResourceView* view = nullptr;
    int w = 0, h = 0;
};

namespace {

// What a vertex is part of (Vertex::kind), and what u, v, p0, p1 mean for it:
const float kSolid = 0;    // a plain shape
const float kGlyph = 1;    // u, v: texels of the atlas, which hold how much of each colour channel is covered
const float kPicture = 2;  // u, v: texels of the atlas, which hold a picture
const float kRound = 3;    // u, v: pixels from the centre; p0: the radius; p1: the radius of the hole (below zero: none)
const float kLine = 4;     // u: pixels along the line, v: pixels from its middle; p0: half its width; p1: its length

struct Vertex {
    float x, y, u, v;
    unsigned char r, g, b, a;
    float kind, p0, p1;
};

template <class T>
void drop(T*& p) {
    if (p) {
        p->Release();
        p = nullptr;
    }
}

double nowMs() {
    LARGE_INTEGER f, c;
    QueryPerformanceFrequency(&f);
    QueryPerformanceCounter(&c);
    return (double)c.QuadPart * 1000.0 / (double)f.QuadPart;
}

std::wstring hex(HRESULT hr) {
    wchar_t b[32];
    swprintf(b, 32, L"0x%08X", (unsigned)hr);
    return b;
}

const int kAtlasSize = 2048;

struct State {
    bool ready = false;
    Info info;
    ID3D11Device* dev = nullptr;
    ID3D11DeviceContext* ctx = nullptr;
    IDXGIFactory2* factory = nullptr;
    ID3D11VertexShader* vs = nullptr;
    ID3D11PixelShader* ps = nullptr;
    ID3D11InputLayout* layout = nullptr;
    ID3D11Buffer* vb = nullptr;
    UINT vbCount = 0;  // how many vertices it holds
    ID3D11Buffer* cb = nullptr;
    ID3D11BlendState* blend = nullptr;
    ID3D11RasterizerState* raster = nullptr;
    ID3D11SamplerState* smooth = nullptr;
    struct Picture {
        int ax, ay, w, h;
    };
    std::vector<Picture> pictures;
    std::vector<Sheet*> sheets;  // all there are: their textures go with the device
    ID3D11Texture2D* atlas = nullptr;
    ID3D11ShaderResourceView* atlasView = nullptr;
    int shelfX = 1, shelfY = 1, shelfH = 0;  // the atlas fills in rows, left to right
    IDWriteFactory* dw = nullptr;
    std::vector<std::unique_ptr<Font>> fonts;
};
State S;

// One vertex shader and one pixel shader draw everything. A pixel has a colour
// and, per colour channel, how much of the pixel is covered: all of it for a
// plain rectangle, what the atlas says for a glyph (ClearType has a value per
// channel). The blend state takes the two as "source" and "source 1":
//   result = colour * cover + what was there * (1 - cover)
const char kShaders[] = R"(
cbuffer Frame : register(b0) { float2 toClip; float2 toAtlas; };
Texture2D atlas : register(t0);
SamplerState bilinear : register(s0);
struct VSIn { float2 pos : POSITION; float2 uv : TEXCOORD0; float4 color : COLOR0; float3 how : TEXCOORD1; };
struct VSOut { float4 pos : SV_Position; float2 uv : TEXCOORD0; float4 color : COLOR0; float3 how : TEXCOORD1; };
VSOut vsMain(VSIn i) {
    VSOut o;
    o.pos = float4(i.pos.x * toClip.x - 1.0, 1.0 - i.pos.y * toClip.y, 0.0, 1.0);
    o.uv = i.uv;
    o.color = i.color;
    o.how = i.how;
    return o;
}
struct PSOut { float4 color : SV_Target0; float4 cover : SV_Target1; };
PSOut psMain(VSOut i) {
    PSOut o;
    float3 rgb = i.color.rgb;
    float3 c = float3(1.0, 1.0, 1.0);
    if (i.how.x > 3.5) {         // a line: smooth across it and at its two ends
        float a = saturate(i.how.y - abs(i.uv.y) + 0.5) * saturate(min(i.uv.x, i.how.z - i.uv.x) + 0.5);
        c = float3(a, a, a);
    } else if (i.how.x > 2.5) {  // a circle, filled or with a hole
        float d = length(i.uv);
        float a = saturate(i.how.y - d + 0.5) * saturate(d - i.how.z + 0.5);
        c = float3(a, a, a);
    } else if (i.how.x > 1.5) {  // a picture (its colours are multiplied by its alpha)
        float4 t = atlas.SampleLevel(bilinear, i.uv * toAtlas, 0.0);
        rgb = t.rgb / max(t.a, 0.0001);
        c = float3(t.a, t.a, t.a);
    } else if (i.how.x > 0.5) {  // a glyph
        c = atlas.Load(int3(int2(i.uv), 0)).rgb;
    }
    o.color = float4(rgb, 1.0);
    o.cover = float4(c * i.color.a, i.color.a);
    return o;
}
)";

bool fail(std::wstring* err, const wchar_t* what, HRESULT hr) {
    if (err) *err = std::wstring(what) + L" failed: " + hex(hr);
    return false;
}

bool compile(const char* entry, const char* target, ID3DBlob** out, std::wstring* err) {
    ID3DBlob* errors = nullptr;
    const HRESULT hr = D3DCompile(kShaders, sizeof(kShaders) - 1, "gfx", nullptr, nullptr, entry, target, 0, 0, out, &errors);
    if (FAILED(hr)) {
        if (err) {
            *err = L"The shader " + std::wstring(entry, entry + strlen(entry)) + L" did not compile: " + hex(hr);
            if (errors) {
                const char* text = (const char*)errors->GetBufferPointer();
                const size_t n = errors->GetBufferSize();
                *err += L"\r\n" + std::wstring(text, text + n);
            }
        }
        drop(errors);
        return false;
    }
    drop(errors);
    return true;
}

// Room for a glyph of w x h in the atlas. False when it is full.
bool atlasPlace(int w, int h, int& x, int& y) {
    if (w + 2 > kAtlasSize || h + 2 > kAtlasSize) return false;
    if (S.shelfX + w + 1 > kAtlasSize) {  // the row is full: the next one
        S.shelfX = 1;
        S.shelfY += S.shelfH + 1;
        S.shelfH = 0;
    }
    if (S.shelfY + h + 1 > kAtlasSize) return false;
    x = S.shelfX;
    y = S.shelfY;
    S.shelfX += w + 1;
    S.shelfH = std::max(S.shelfH, h);
    return true;
}

UINT16 glyphIndex(Font* f, UINT32 cp) {
    const auto it = f->index.find(cp);
    if (it != f->index.end()) return it->second;
    UINT16 gi = 0;
    f->face->GetGlyphIndices(&cp, 1, &gi);
    f->index.emplace(cp, gi);
    return gi;
}

// The font to take a character from: `f` itself, or, when it lacks the
// character, the first of the usual others that has it (symbols, emoji, the
// scripts of East Asia), the way GDI finds one by itself. `gi`: the glyph there.
Font* faceFor(Font* f, UINT32 cp, UINT16& gi) {
    gi = glyphIndex(f, cp);
    if (gi != 0 || cp < 0x80) return f;
    const auto it = f->other.find(cp);
    if (it != f->other.end()) {
        if (!it->second) return f;
        gi = glyphIndex(it->second, cp);
        return it->second;
    }
    static const wchar_t* const kOthers[] = {L"Segoe UI",     L"Segoe UI Symbol", L"Segoe UI Emoji", L"Microsoft YaHei",
                                             L"Yu Gothic UI", L"Malgun Gothic",   L"Nirmala UI",     L"Cambria Math"};
    Font* got = nullptr;
    for (const wchar_t* name : kOthers) {
        if (lstrcmpiW(f->family.c_str(), name) == 0) continue;
        Font* o = font(name, f->px, f->weight, f->italic);
        if (o && o != f && o->face && glyphIndex(o, cp) != 0) {
            got = o;
            break;
        }
    }
    f->other.emplace(cp, got);
    if (!got) return f;
    gi = glyphIndex(got, cp);
    return got;
}

float advanceOf(Font* f, UINT16 gi) {
    const auto it = f->advance.find(gi);
    if (it != f->advance.end()) return it->second;
    DWRITE_GLYPH_METRICS m = {};
    float a = 0;
    // (As GDI measures: the width at this size, a whole number of pixels.)
    if (SUCCEEDED(f->face->GetGdiCompatibleGlyphMetrics(f->px, 1.0f, nullptr, FALSE, &gi, 1, &m, FALSE)))
        a = floorf((float)m.advanceWidth * f->scale + 0.5f);
    f->advance.emplace(gi, a);
    return a;
}

// The glyph as it is in the atlas; DirectWrite draws it the first time it is asked for.
const Font::Glyph* glyphOf(Font* f, UINT16 gi) {
    const auto it = f->glyphs.find(gi);
    if (it != f->glyphs.end()) return &it->second;
    Font::Glyph g;
    DWRITE_GLYPH_RUN run = {};
    FLOAT adv = 0;
    DWRITE_GLYPH_OFFSET off = {};
    run.fontFace = f->face;
    run.fontEmSize = f->px;
    run.glyphCount = 1;
    run.glyphIndices = &gi;
    run.glyphAdvances = &adv;
    run.glyphOffsets = &off;
    IDWriteGlyphRunAnalysis* an = nullptr;
    const HRESULT hr = S.dw->CreateGlyphRunAnalysis(&run, 1.0f, nullptr, DWRITE_RENDERING_MODE_GDI_CLASSIC, DWRITE_MEASURING_MODE_GDI_CLASSIC,
                                                    0.0f, 0.0f, &an);
    if (SUCCEEDED(hr) && an) {
        RECT b = {};
        if (SUCCEEDED(an->GetAlphaTextureBounds(DWRITE_TEXTURE_CLEARTYPE_3x1, &b)) && b.right > b.left && b.bottom > b.top) {
            const int w = (int)(b.right - b.left), h = (int)(b.bottom - b.top);
            std::vector<BYTE> rgb((size_t)w * (size_t)h * 3);
            int ax = 0, ay = 0;
            if (SUCCEEDED(an->CreateAlphaTexture(DWRITE_TEXTURE_CLEARTYPE_3x1, &b, rgb.data(), (UINT32)rgb.size())) && atlasPlace(w, h, ax, ay)) {
                std::vector<BYTE> px((size_t)w * (size_t)h * 4);
                for (size_t i = 0; i < (size_t)w * (size_t)h; i++) {
                    const BYTE r = rgb[i * 3], gr = rgb[i * 3 + 1], bl = rgb[i * 3 + 2];
                    px[i * 4] = r;
                    px[i * 4 + 1] = gr;
                    px[i * 4 + 2] = bl;
                    px[i * 4 + 3] = std::max(r, std::max(gr, bl));
                }
                D3D11_BOX box = {};
                box.left = (UINT)ax;
                box.top = (UINT)ay;
                box.front = 0;
                box.right = (UINT)(ax + w);
                box.bottom = (UINT)(ay + h);
                box.back = 1;
                S.ctx->UpdateSubresource(S.atlas, 0, &box, px.data(), (UINT)(w * 4), 0);
                g.ax = ax;
                g.ay = ay;
                g.w = w;
                g.h = h;
                g.left = (int)b.left;
                g.top = (int)b.top;
            }
        }
        an->Release();
    }
    return &f->glyphs.emplace(gi, g).first->second;
}

// Four corners (top left, top right, bottom left, bottom right) as two triangles.
void corners(std::vector<unsigned char>& data, const float xy[4][2], const float uv[4][2], COLORREF c, float alpha, float kind, float p0,
             float p1) {
    const unsigned char r = GetRValue(c), g = GetGValue(c), b = GetBValue(c);
    const unsigned char a = (unsigned char)(std::clamp(alpha, 0.0f, 1.0f) * 255.0f + 0.5f);
    const int order[6] = {0, 1, 2, 1, 3, 2};
    Vertex v[6];
    for (int i = 0; i < 6; i++) {
        const int k = order[i];
        v[i] = {xy[k][0], xy[k][1], uv[k][0], uv[k][1], r, g, b, a, kind, p0, p1};
    }
    const size_t at = data.size();
    data.resize(at + sizeof(v));
    memcpy(data.data() + at, v, sizeof(v));
}

void quad(std::vector<unsigned char>& data, float x0, float y0, float x1, float y1, float u0, float v0, float u1, float v1, COLORREF c,
          float alpha, float kind = kSolid, float p0 = 0, float p1 = 0) {
    const float xy[4][2] = {{x0, y0}, {x1, y0}, {x0, y1}, {x1, y1}};
    const float uv[4][2] = {{u0, v0}, {u1, v0}, {u0, v1}, {u1, v1}};
    corners(data, xy, uv, c, alpha, kind, p0, p1);
}

bool makeView(Target* t) {
    return t->tex && SUCCEEDED(S.dev->CreateRenderTargetView(t->tex, nullptr, &t->view));
}

// The pixels of a texture, as rows of four bytes in the order the texture has them.
bool readTexture(ID3D11Texture2D* tex, std::vector<unsigned char>& out, int& w, int& h) {
    if (!S.ready || !tex) return false;
    D3D11_TEXTURE2D_DESC d = {};
    tex->GetDesc(&d);
    d.Usage = D3D11_USAGE_STAGING;
    d.BindFlags = 0;
    d.CPUAccessFlags = D3D11_CPU_ACCESS_READ;
    d.MiscFlags = 0;
    ID3D11Texture2D* copy = nullptr;
    if (FAILED(S.dev->CreateTexture2D(&d, nullptr, &copy))) return false;
    S.ctx->CopyResource(copy, tex);
    D3D11_MAPPED_SUBRESOURCE m = {};
    const bool ok = SUCCEEDED(S.ctx->Map(copy, 0, D3D11_MAP_READ, 0, &m));
    if (ok) {
        w = (int)d.Width;
        h = (int)d.Height;
        out.resize((size_t)w * (size_t)h * 4);
        for (int y = 0; y < h; y++) memcpy(out.data() + (size_t)y * (size_t)w * 4, (const unsigned char*)m.pData + (size_t)y * m.RowPitch, (size_t)w * 4);
        S.ctx->Unmap(copy, 0);
    }
    copy->Release();
    return ok;
}

}  // namespace

const Info& info() { return S.info; }

bool init(std::wstring* err, bool software) {
    if (S.ready) return true;
    S.info = Info();

    // The device: the graphics card; without one that works, WARP (Windows' software renderer).
    double t0 = nowMs();
    const D3D_FEATURE_LEVEL levels[] = {D3D_FEATURE_LEVEL_11_0, D3D_FEATURE_LEVEL_10_1, D3D_FEATURE_LEVEL_10_0};
    D3D_FEATURE_LEVEL got = D3D_FEATURE_LEVEL_10_0;
    HRESULT hr = E_FAIL;
    if (!software)
        hr = D3D11CreateDevice(nullptr, D3D_DRIVER_TYPE_HARDWARE, nullptr, D3D11_CREATE_DEVICE_BGRA_SUPPORT, levels, 3, D3D11_SDK_VERSION, &S.dev,
                               &got, &S.ctx);
    if (FAILED(hr)) {
        S.info.software = true;
        hr = D3D11CreateDevice(nullptr, D3D_DRIVER_TYPE_WARP, nullptr, D3D11_CREATE_DEVICE_BGRA_SUPPORT, levels, 3, D3D11_SDK_VERSION, &S.dev, &got,
                               &S.ctx);
    }
    if (FAILED(hr)) {
        shutdown();
        return fail(err, L"D3D11CreateDevice", hr);
    }
    S.info.featureLevel = (int)got;
    IDXGIDevice* dxgi = nullptr;
    IDXGIAdapter* adapter = nullptr;
    if (SUCCEEDED(S.dev->QueryInterface(__uuidof(IDXGIDevice), (void**)&dxgi)) && SUCCEEDED(dxgi->GetAdapter(&adapter))) {
        DXGI_ADAPTER_DESC ad = {};
        if (SUCCEEDED(adapter->GetDesc(&ad))) S.info.adapter = ad.Description;
        adapter->GetParent(__uuidof(IDXGIFactory2), (void**)&S.factory);  // (none before Windows 8: no windows then, pictures still)
    }
    drop(adapter);
    drop(dxgi);
    S.info.msDevice = nowMs() - t0;

    // The shaders and what goes with them.
    t0 = nowMs();
    ID3DBlob* vsCode = nullptr;
    ID3DBlob* psCode = nullptr;
    if (!compile("vsMain", "vs_4_0", &vsCode, err) || !compile("psMain", "ps_4_0", &psCode, err)) {
        drop(vsCode);
        drop(psCode);
        shutdown();
        return false;
    }
    hr = S.dev->CreateVertexShader(vsCode->GetBufferPointer(), vsCode->GetBufferSize(), nullptr, &S.vs);
    if (SUCCEEDED(hr)) hr = S.dev->CreatePixelShader(psCode->GetBufferPointer(), psCode->GetBufferSize(), nullptr, &S.ps);
    if (SUCCEEDED(hr)) {
        const D3D11_INPUT_ELEMENT_DESC elements[] = {
            {"POSITION", 0, DXGI_FORMAT_R32G32_FLOAT, 0, 0, D3D11_INPUT_PER_VERTEX_DATA, 0},
            {"TEXCOORD", 0, DXGI_FORMAT_R32G32_FLOAT, 0, 8, D3D11_INPUT_PER_VERTEX_DATA, 0},
            {"COLOR", 0, DXGI_FORMAT_R8G8B8A8_UNORM, 0, 16, D3D11_INPUT_PER_VERTEX_DATA, 0},
            {"TEXCOORD", 1, DXGI_FORMAT_R32G32B32_FLOAT, 0, 20, D3D11_INPUT_PER_VERTEX_DATA, 0},
        };
        hr = S.dev->CreateInputLayout(elements, 4, vsCode->GetBufferPointer(), vsCode->GetBufferSize(), &S.layout);
    }
    drop(vsCode);
    drop(psCode);
    if (SUCCEEDED(hr)) {
        D3D11_BUFFER_DESC bd = {};
        bd.ByteWidth = 16;
        bd.Usage = D3D11_USAGE_DEFAULT;
        bd.BindFlags = D3D11_BIND_CONSTANT_BUFFER;
        hr = S.dev->CreateBuffer(&bd, nullptr, &S.cb);
    }
    if (SUCCEEDED(hr)) {
        D3D11_BLEND_DESC bd = {};
        bd.RenderTarget[0].BlendEnable = TRUE;
        bd.RenderTarget[0].SrcBlend = D3D11_BLEND_SRC1_COLOR;
        bd.RenderTarget[0].DestBlend = D3D11_BLEND_INV_SRC1_COLOR;
        bd.RenderTarget[0].BlendOp = D3D11_BLEND_OP_ADD;
        bd.RenderTarget[0].SrcBlendAlpha = D3D11_BLEND_ONE;
        bd.RenderTarget[0].DestBlendAlpha = D3D11_BLEND_ZERO;
        bd.RenderTarget[0].BlendOpAlpha = D3D11_BLEND_OP_ADD;
        bd.RenderTarget[0].RenderTargetWriteMask = D3D11_COLOR_WRITE_ENABLE_ALL;
        hr = S.dev->CreateBlendState(&bd, &S.blend);
    }
    if (SUCCEEDED(hr)) {
        D3D11_RASTERIZER_DESC rd = {};
        rd.FillMode = D3D11_FILL_SOLID;
        rd.CullMode = D3D11_CULL_NONE;
        rd.DepthClipEnable = TRUE;
        rd.ScissorEnable = TRUE;  // (clips: see DrawList::pushClip)
        hr = S.dev->CreateRasterizerState(&rd, &S.raster);
    }
    if (SUCCEEDED(hr)) {  // pictures may be drawn larger or smaller than they are
        D3D11_SAMPLER_DESC sd = {};
        sd.Filter = D3D11_FILTER_MIN_MAG_MIP_LINEAR;
        sd.AddressU = D3D11_TEXTURE_ADDRESS_CLAMP;
        sd.AddressV = D3D11_TEXTURE_ADDRESS_CLAMP;
        sd.AddressW = D3D11_TEXTURE_ADDRESS_CLAMP;
        sd.ComparisonFunc = D3D11_COMPARISON_NEVER;
        sd.MaxLOD = D3D11_FLOAT32_MAX;
        hr = S.dev->CreateSamplerState(&sd, &S.smooth);
    }
    if (SUCCEEDED(hr)) {
        D3D11_TEXTURE2D_DESC td = {};
        td.Width = kAtlasSize;
        td.Height = kAtlasSize;
        td.MipLevels = 1;
        td.ArraySize = 1;
        td.Format = DXGI_FORMAT_R8G8B8A8_UNORM;
        td.SampleDesc.Count = 1;
        td.Usage = D3D11_USAGE_DEFAULT;
        td.BindFlags = D3D11_BIND_SHADER_RESOURCE;
        // It starts empty (all zero): what is around a picture must not show at its edges.
        const std::vector<unsigned char> zero((size_t)kAtlasSize * kAtlasSize * 4, 0);
        D3D11_SUBRESOURCE_DATA empty = {};
        empty.pSysMem = zero.data();
        empty.SysMemPitch = kAtlasSize * 4;
        hr = S.dev->CreateTexture2D(&td, &empty, &S.atlas);
        if (SUCCEEDED(hr)) hr = S.dev->CreateShaderResourceView(S.atlas, nullptr, &S.atlasView);
    }
    if (FAILED(hr)) {
        shutdown();
        return fail(err, L"Setting up the shaders", hr);
    }
    S.shelfX = 1;
    S.shelfY = 1;
    S.shelfH = 0;
    S.pictures.clear();
    S.info.msShaders = nowMs() - t0;

    // DirectWrite, for the glyphs.
    t0 = nowMs();
    hr = DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED, __uuidof(IDWriteFactory), (IUnknown**)&S.dw);
    if (FAILED(hr)) {
        shutdown();
        return fail(err, L"DWriteCreateFactory", hr);
    }
    S.info.msText = nowMs() - t0;
    S.ready = true;
    return true;
}

void shutdown() {
    for (auto& f : S.fonts) drop(f->face);
    S.fonts.clear();
    if (S.ctx) S.ctx->ClearState();
    drop(S.dw);
    drop(S.atlasView);
    drop(S.atlas);
    S.pictures.clear();
    for (Sheet* s : S.sheets) {  // (the sheets themselves stay: their owners hold them, and fill them again)
        drop(s->view);
        drop(s->tex);
        s->w = s->h = 0;
    }
    drop(S.smooth);
    drop(S.raster);
    drop(S.blend);
    drop(S.cb);
    drop(S.vb);
    S.vbCount = 0;
    drop(S.layout);
    drop(S.ps);
    drop(S.vs);
    drop(S.factory);
    drop(S.ctx);
    drop(S.dev);
    S.ready = false;
}

Font* font(const wchar_t* family, float px, int weight, bool italic) {
    if (!S.ready) return nullptr;
    for (auto& f : S.fonts)
        if (f->px == px && f->weight == weight && f->italic == italic && lstrcmpiW(f->family.c_str(), family) == 0) return f.get();
    auto f = std::make_unique<Font>();
    f->family = family;
    f->px = px;
    f->weight = weight;
    f->italic = italic;
    IDWriteFontCollection* all = nullptr;
    IDWriteFontFamily* fam = nullptr;
    IDWriteFont* one = nullptr;
    UINT32 at = 0;
    BOOL found = FALSE;
    if (SUCCEEDED(S.dw->GetSystemFontCollection(&all, FALSE))) {
        if (FAILED(all->FindFamilyName(family, &at, &found)) || !found) all->FindFamilyName(L"Segoe UI", &at, &found);  // a font that is not there
        if (found && SUCCEEDED(all->GetFontFamily(at, &fam)) &&
            SUCCEEDED(fam->GetFirstMatchingFont((DWRITE_FONT_WEIGHT)weight, DWRITE_FONT_STRETCH_NORMAL,
                                                italic ? DWRITE_FONT_STYLE_ITALIC : DWRITE_FONT_STYLE_NORMAL, &one)))
            one->CreateFontFace(&f->face);
    }
    drop(one);
    drop(fam);
    drop(all);
    if (f->face) {
        DWRITE_FONT_METRICS m = {};
        f->face->GetMetrics(&m);
        f->scale = m.designUnitsPerEm ? px / (float)m.designUnitsPerEm : 0.0f;
        DWRITE_FONT_METRICS gm = {};  // as GDI has them at this size: whole pixels
        if (SUCCEEDED(f->face->GetGdiCompatibleMetrics(px, 1.0f, nullptr, &gm))) m = gm;
        f->ascent = floorf((float)m.ascent * f->scale + 0.5f);
        f->descent = floorf((float)m.descent * f->scale + 0.5f);
        f->line = f->ascent + f->descent + floorf((float)m.lineGap * f->scale + 0.5f);
    }
    S.fonts.push_back(std::move(f));
    return S.fonts.back().get();
}

float lineHeight(const Font* f) { return f ? f->line : 0.0f; }
float ascent(const Font* f) { return f ? f->ascent : 0.0f; }
float descent(const Font* f) { return f ? f->descent : 0.0f; }

// (So far a character is one glyph, placed by its own width: no shaping, no
// kerning, no other font for what this one lacks. That comes with the UI text.)
float textWidth(Font* f, const wchar_t* s, size_t n) {
    if (!f || !f->face) return 0;
    float w = 0;
    for (size_t i = 0; i < n; i++) {
        UINT32 cp = s[i];
        if (cp >= 0xD800 && cp < 0xDC00 && i + 1 < n && s[i + 1] >= 0xDC00 && s[i + 1] < 0xE000) {
            cp = 0x10000 + ((cp - 0xD800) << 10) + ((UINT32)s[i + 1] - 0xDC00);
            i++;
        }
        UINT16 gi = 0;
        Font* from = faceFor(f, cp, gi);
        w += advanceOf(from, gi);
    }
    return w;
}

void DrawList::rect(float x, float y, float w, float h, COLORREF c, float alpha) {
    if (w <= 0 || h <= 0) return;
    quad(data, x, y, x + w, y + h, 0, 0, 0, 0, c, alpha);
}

size_t DrawList::vertices() const { return data.size() / sizeof(Vertex); }

void DrawList::triangle(float x0, float y0, float x1, float y1, float x2, float y2, COLORREF c, float alpha) {
    const unsigned char r = GetRValue(c), g = GetGValue(c), b = GetBValue(c);
    const unsigned char a = (unsigned char)(std::clamp(alpha, 0.0f, 1.0f) * 255.0f + 0.5f);
    const Vertex v[3] = {{x0, y0, 0, 0, r, g, b, a, kSolid, 0, 0}, {x1, y1, 0, 0, r, g, b, a, kSolid, 0, 0}, {x2, y2, 0, 0, r, g, b, a, kSolid, 0, 0}};
    const size_t at = data.size();
    data.resize(at + sizeof(v));
    memcpy(data.data() + at, v, sizeof(v));
}

// The line's rectangle, a pixel wider all round than the line: the pixel shader fades the edges out.
void DrawList::line(float x0, float y0, float x1, float y1, float width, COLORREF c, float alpha) {
    const float dx = x1 - x0, dy = y1 - y0, len = sqrtf(dx * dx + dy * dy);
    if (len <= 0 || width <= 0) return;
    const float ux = dx / len, uy = dy / len;  // along
    const float nx = -uy, ny = ux;             // across
    const float hw = width / 2, m = hw + 1;
    const float xy[4][2] = {{x0 - ux + nx * m, y0 - uy + ny * m}, {x1 + ux + nx * m, y1 + uy + ny * m},
                            {x0 - ux - nx * m, y0 - uy - ny * m}, {x1 + ux - nx * m, y1 + uy - ny * m}};
    const float uv[4][2] = {{-1, m}, {len + 1, m}, {-1, -m}, {len + 1, -m}};
    corners(data, xy, uv, c, alpha, kLine, hw, len);
}

void DrawList::disc(float cx, float cy, float r, COLORREF c, float alpha) {
    if (r <= 0) return;
    const float m = r + 1;
    quad(data, cx - m, cy - m, cx + m, cy + m, -m, -m, m, m, c, alpha, kRound, r, -1.0f);
}

void DrawList::ring(float cx, float cy, float r, float width, COLORREF c, float alpha) {
    if (r <= 0 || width <= 0) return;
    const float m = r + 1;
    quad(data, cx - m, cy - m, cx + m, cy + m, -m, -m, m, m, c, alpha, kRound, r, std::max(0.0f, r - width));
}

void DrawList::image(int id, float x, float y, float w, float h, float alpha) {
    if (id < 0 || (size_t)id >= S.pictures.size() || w <= 0 || h <= 0) return;
    const State::Picture& p = S.pictures[(size_t)id];
    quad(data, x, y, x + w, y + h, (float)p.ax, (float)p.ay, (float)(p.ax + p.w), (float)(p.ay + p.h), RGB(255, 255, 255), alpha, kPicture);
}

void DrawList::sheet(const Sheet* s, float x, float y) {
    if (!s || !s->view || s->w <= 0 || s->h <= 0) return;
    // The shader turns texels of the atlas into places in a texture: here that has to come out as places in the sheet.
    const float ku = (float)kAtlasSize / (float)s->w, kv = (float)kAtlasSize / (float)s->h;
    skins.push_back({vertices(), s});
    quad(data, x, y, x + (float)s->w, y + (float)s->h, 0, 0, (float)s->w * ku, (float)s->h * kv, RGB(255, 255, 255), 1.0f, kPicture);
    skins.push_back({vertices(), nullptr});
}

float DrawList::text(Font* f, float x, float y, const wchar_t* s, size_t n, COLORREF c) {
    if (!S.ready || !f || !f->face) return 0;
    float pen = x;
    const float base = floorf(y + f->ascent + 0.5f);  // glyphs sit on whole pixels
    for (size_t i = 0; i < n; i++) {
        UINT32 cp = s[i];
        if (cp >= 0xD800 && cp < 0xDC00 && i + 1 < n && s[i + 1] >= 0xDC00 && s[i + 1] < 0xE000) {
            cp = 0x10000 + ((cp - 0xD800) << 10) + ((UINT32)s[i + 1] - 0xDC00);
            i++;
        }
        UINT16 gi = 0;
        Font* from = faceFor(f, cp, gi);
        const Font::Glyph* g = glyphOf(from, gi);
        if (g->w > 0) {
            const float gx = floorf(pen + 0.5f) + (float)g->left, gy = base + (float)g->top;
            quad(data, gx, gy, gx + (float)g->w, gy + (float)g->h, (float)g->ax, (float)g->ay, (float)(g->ax + g->w), (float)(g->ay + g->h), c, 1.0f,
                 kGlyph);
        }
        pen += advanceOf(from, gi);
    }
    return pen - x;
}

float DrawList::textFit(Font* f, float x, float y, float maxW, const std::wstring& s, COLORREF c) {
    if (maxW <= 0) return 0;
    if (textWidth(f, s.c_str(), s.size()) <= maxW) return text(f, x, y, s, c);
    const wchar_t dots = 0x2026;
    const float room = maxW - textWidth(f, &dots, 1);
    size_t n = 0;  // how many characters fit before the ellipsis
    float w = 0;
    while (n < s.size()) {
        size_t step = 1;
        if (s[n] >= 0xD800 && s[n] < 0xDC00 && n + 1 < s.size()) step = 2;
        const float cw = textWidth(f, s.c_str() + n, step);
        if (w + cw > room) break;
        w += cw;
        n += step;
    }
    while (n > 0 && s[n - 1] == L' ') n--;  // (no space before the dots)
    return text(f, x, y, s.substr(0, n) + dots, c);
}

void DrawList::textGrid(Font* f, float x, float y, float cell, const wchar_t* s, size_t n, COLORREF c) {
    if (!S.ready || !f || !f->face) return;
    const float base = floorf(y + f->ascent + 0.5f);
    size_t col = 0;
    for (size_t i = 0; i < n; i++, col++) {
        UINT32 cp = s[i];
        if (cp >= 0xD800 && cp < 0xDC00 && i + 1 < n && s[i + 1] >= 0xDC00 && s[i + 1] < 0xE000) {
            cp = 0x10000 + ((cp - 0xD800) << 10) + ((UINT32)s[i + 1] - 0xDC00);
            i++;
        }
        if (cp == L' ') continue;
        UINT16 gi = 0;
        Font* from = faceFor(f, cp, gi);
        const Font::Glyph* g = glyphOf(from, gi);
        if (g->w <= 0) continue;
        const float gx = floorf(x + (float)col * cell + 0.5f) + (float)g->left, gy = base + (float)g->top;
        quad(data, gx, gy, gx + (float)g->w, gy + (float)g->h, (float)g->ax, (float)g->ay, (float)(g->ax + g->w), (float)(g->ay + g->h), c, 1.0f,
             kGlyph);
    }
}

void DrawList::textDx(Font* f, float x, float y, const wchar_t* s, size_t n, const int* dx, COLORREF c) {
    if (!S.ready || !f || !f->face) return;
    const float base = floorf(y + f->ascent + 0.5f);
    float pen = floorf(x + 0.5f);
    for (size_t i = 0; i < n; i++) {
        UINT32 cp = s[i];
        float adv = dx ? (float)dx[i] : 0;
        const bool pair = cp >= 0xD800 && cp < 0xDC00 && i + 1 < n && s[i + 1] >= 0xDC00 && s[i + 1] < 0xE000;
        if (pair) {
            cp = 0x10000 + ((cp - 0xD800) << 10) + ((UINT32)s[i + 1] - 0xDC00);
            if (dx) adv += (float)dx[i + 1];
        }
        UINT16 gi = 0;
        Font* from = faceFor(f, cp, gi);
        if (cp != L' ') {
            const Font::Glyph* g = glyphOf(from, gi);
            if (g->w > 0) {
                const float gx = pen + (float)g->left, gy = base + (float)g->top;
                quad(data, gx, gy, gx + (float)g->w, gy + (float)g->h, (float)g->ax, (float)g->ay, (float)(g->ax + g->w), (float)(g->ay + g->h), c,
                     1.0f, kGlyph);
            }
        }
        pen += dx ? adv : advanceOf(from, gi);
        if (pair) i++;
    }
}

void DrawList::append(const DrawList& other, float dx, float dy) {
    const size_t base = vertices(), count = other.vertices();
    const bool outer = !clips.empty();
    const RECT out = outer ? clips.back() : RECT{};
    const size_t at = data.size();
    data.resize(at + other.data.size());
    if (!other.data.empty()) memcpy(data.data() + at, other.data.data(), other.data.size());
    Vertex* v = (Vertex*)(data.data() + at);
    for (size_t i = 0; i < count; i++) {
        v[i].x += dx;
        v[i].y += dy;
    }
    for (const Cut& c : other.cuts) {
        Cut k = c;
        k.at += base;
        if (k.on) {
            OffsetRect(&k.clip, (int)dx, (int)dy);
            if (outer) {
                k.clip.left = std::max(k.clip.left, out.left);
                k.clip.top = std::max(k.clip.top, out.top);
                k.clip.right = std::max(k.clip.left, std::min(k.clip.right, out.right));
                k.clip.bottom = std::max(k.clip.top, std::min(k.clip.bottom, out.bottom));
            }
        } else if (outer) {
            k.on = true;
            k.clip = out;
        }
        cuts.push_back(k);
    }
    if (!other.cuts.empty()) cuts.push_back({vertices(), outer, out});  // what follows is under this list's own clip again
    for (const Skin& k : other.skins) skins.push_back({k.at + base, k.sheet});
}

void DrawList::pushClip(const RECT& r) {
    RECT now = r;
    if (!clips.empty()) {
        const RECT& out = clips.back();
        now.left = std::max(now.left, out.left);
        now.top = std::max(now.top, out.top);
        now.right = std::max(now.left, std::min(now.right, out.right));
        now.bottom = std::max(now.top, std::min(now.bottom, out.bottom));
    }
    clips.push_back(now);
    cuts.push_back({vertices(), true, now});
}

void DrawList::popClip() {
    if (clips.empty()) return;
    clips.pop_back();
    if (clips.empty()) cuts.push_back({vertices(), false, RECT{}});
    else cuts.push_back({vertices(), true, clips.back()});
}

float cellWidth(Font* f) {
    if (!f || !f->face) return 0;
    return std::max(1.0f, floorf(advanceOf(f, glyphIndex(f, L'0')) + 0.5f));
}

int addImage(const unsigned char* bgra, int w, int h) {
    if (!S.ready || !bgra || w <= 0 || h <= 0) return -1;
    State::Picture p = {0, 0, w, h};
    if (!atlasPlace(w, h, p.ax, p.ay)) return -1;
    std::vector<unsigned char> rgba((size_t)w * (size_t)h * 4);
    for (size_t i = 0; i < (size_t)w * (size_t)h; i++) {
        rgba[i * 4] = bgra[i * 4 + 2];
        rgba[i * 4 + 1] = bgra[i * 4 + 1];
        rgba[i * 4 + 2] = bgra[i * 4];
        rgba[i * 4 + 3] = bgra[i * 4 + 3];
    }
    D3D11_BOX box = {};
    box.left = (UINT)p.ax;
    box.top = (UINT)p.ay;
    box.right = (UINT)(p.ax + w);
    box.bottom = (UINT)(p.ay + h);
    box.back = 1;
    S.ctx->UpdateSubresource(S.atlas, 0, &box, rgba.data(), (UINT)(w * 4), 0);
    S.pictures.push_back(p);
    return (int)S.pictures.size() - 1;
}

Sheet* sheetMake() {
    Sheet* s = new Sheet();
    S.sheets.push_back(s);
    return s;
}

void sheetSet(Sheet* s, const unsigned char* bgrx, int w, int h) {
    if (!S.ready || !s || !bgrx || w <= 0 || h <= 0) return;
    if (!s->tex || w != s->w || h != s->h) {
        drop(s->view);
        drop(s->tex);
        s->w = s->h = 0;
        D3D11_TEXTURE2D_DESC td = {};
        td.Width = (UINT)w;
        td.Height = (UINT)h;
        td.MipLevels = 1;
        td.ArraySize = 1;
        td.Format = DXGI_FORMAT_B8G8R8A8_UNORM;
        td.SampleDesc.Count = 1;
        td.Usage = D3D11_USAGE_DEFAULT;
        td.BindFlags = D3D11_BIND_SHADER_RESOURCE;
        if (FAILED(S.dev->CreateTexture2D(&td, nullptr, &s->tex))) return;
        if (FAILED(S.dev->CreateShaderResourceView(s->tex, nullptr, &s->view))) {
            drop(s->tex);
            return;
        }
        s->w = w;
        s->h = h;
    }
    // GDI leaves the fourth byte as it finds it: the picture is solid.
    std::vector<unsigned char> px(bgrx, bgrx + (size_t)w * (size_t)h * 4);
    for (size_t i = 3; i < px.size(); i += 4) px[i] = 255;
    S.ctx->UpdateSubresource(s->tex, 0, nullptr, px.data(), (UINT)(w * 4), 0);
}

void sheetFree(Sheet* s) {
    if (!s) return;
    S.sheets.erase(std::remove(S.sheets.begin(), S.sheets.end(), s), S.sheets.end());
    drop(s->view);
    drop(s->tex);
    delete s;
}

int addIcon(HICON icon, int size) {
    if (!S.ready || !icon || size <= 0) return -1;
    BITMAPINFO bi = {};
    bi.bmiHeader.biSize = sizeof(bi.bmiHeader);
    bi.bmiHeader.biWidth = size;
    bi.bmiHeader.biHeight = -size;
    bi.bmiHeader.biPlanes = 1;
    bi.bmiHeader.biBitCount = 32;
    bi.bmiHeader.biCompression = BI_RGB;
    void* bits = nullptr;
    HDC dc = CreateCompatibleDC(nullptr);
    HBITMAP bmp = CreateDIBSection(dc, &bi, DIB_RGB_COLORS, &bits, nullptr, 0);
    int id = -1;
    if (bmp && bits) {
        HGDIOBJ old = SelectObject(dc, bmp);
        const size_t count = (size_t)size * (size_t)size;
        memset(bits, 0, count * 4);
        DrawIconEx(dc, 0, 0, icon, size, size, 0, nullptr, DI_NORMAL);
        GdiFlush();
        unsigned char* px = (unsigned char*)bits;
        // An icon without an alpha channel leaves alpha at zero everywhere: what it drew is then solid.
        bool anyAlpha = false;
        for (size_t i = 0; i < count && !anyAlpha; i++) anyAlpha = px[i * 4 + 3] != 0;
        if (!anyAlpha)
            for (size_t i = 0; i < count; i++)
                if (px[i * 4] || px[i * 4 + 1] || px[i * 4 + 2]) px[i * 4 + 3] = 255;
        id = addImage(px, size, size);
        SelectObject(dc, old);
    }
    if (bmp) DeleteObject(bmp);
    DeleteDC(dc);
    return id;
}

Target* targetOffscreen(int w, int h) {
    if (!S.ready || w <= 0 || h <= 0) return nullptr;
    Target* t = new Target;
    t->w = w;
    t->h = h;
    D3D11_TEXTURE2D_DESC td = {};
    td.Width = (UINT)w;
    td.Height = (UINT)h;
    td.MipLevels = 1;
    td.ArraySize = 1;
    td.Format = DXGI_FORMAT_B8G8R8A8_UNORM;
    td.SampleDesc.Count = 1;
    td.Usage = D3D11_USAGE_DEFAULT;
    td.BindFlags = D3D11_BIND_RENDER_TARGET;
    if (FAILED(S.dev->CreateTexture2D(&td, nullptr, &t->tex)) || !makeView(t)) {
        release(t);
        return nullptr;
    }
    return t;
}

Target* targetForWindow(HWND hwnd) {
    if (!S.ready || !S.factory || !hwnd) return nullptr;
    RECT rc;
    GetClientRect(hwnd, &rc);
    Target* t = new Target;
    t->hwnd = hwnd;
    t->w = std::max(1, (int)rc.right);
    t->h = std::max(1, (int)rc.bottom);
    DXGI_SWAP_CHAIN_DESC1 sd = {};
    sd.Width = (UINT)t->w;
    sd.Height = (UINT)t->h;
    sd.Format = DXGI_FORMAT_B8G8R8A8_UNORM;
    sd.SampleDesc.Count = 1;
    sd.BufferUsage = DXGI_USAGE_RENDER_TARGET_OUTPUT;
    sd.BufferCount = 2;
    sd.Scaling = DXGI_SCALING_STRETCH;
    sd.AlphaMode = DXGI_ALPHA_MODE_IGNORE;
    // The flip model: Windows shows our buffer itself instead of copying it. (FLIP_DISCARD is Windows 10's.)
    const DXGI_SWAP_EFFECT effects[] = {DXGI_SWAP_EFFECT_FLIP_DISCARD, DXGI_SWAP_EFFECT_FLIP_SEQUENTIAL, DXGI_SWAP_EFFECT_DISCARD};
    HRESULT hr = E_FAIL;
    for (int i = 0; i < 3 && FAILED(hr); i++) {
        sd.SwapEffect = effects[i];
        hr = S.factory->CreateSwapChainForHwnd(S.dev, hwnd, &sd, nullptr, nullptr, &t->swap);
    }
    if (FAILED(hr) || FAILED(t->swap->GetBuffer(0, __uuidof(ID3D11Texture2D), (void**)&t->tex)) || !makeView(t)) {
        release(t);
        return nullptr;
    }
    S.factory->MakeWindowAssociation(hwnd, DXGI_MWA_NO_ALT_ENTER);  // (Alt+Enter is not ours to give to DXGI)
    return t;
}

void resize(Target* t, int w, int h) {
    if (!S.ready || !t || w <= 0 || h <= 0 || (w == t->w && h == t->h)) return;
    S.ctx->OMSetRenderTargets(0, nullptr, nullptr);
    drop(t->view);
    drop(t->tex);
    t->w = w;
    t->h = h;
    if (t->swap) {
        if (SUCCEEDED(t->swap->ResizeBuffers(0, (UINT)w, (UINT)h, DXGI_FORMAT_UNKNOWN, 0)) &&
            SUCCEEDED(t->swap->GetBuffer(0, __uuidof(ID3D11Texture2D), (void**)&t->tex)))
            makeView(t);
        return;
    }
    D3D11_TEXTURE2D_DESC td = {};
    td.Width = (UINT)w;
    td.Height = (UINT)h;
    td.MipLevels = 1;
    td.ArraySize = 1;
    td.Format = DXGI_FORMAT_B8G8R8A8_UNORM;
    td.SampleDesc.Count = 1;
    td.Usage = D3D11_USAGE_DEFAULT;
    td.BindFlags = D3D11_BIND_RENDER_TARGET;
    if (SUCCEEDED(S.dev->CreateTexture2D(&td, nullptr, &t->tex))) makeView(t);
}

void release(Target* t) {
    if (!t) return;
    if (S.ctx) S.ctx->OMSetRenderTargets(0, nullptr, nullptr);
    drop(t->view);
    drop(t->tex);
    drop(t->swap);
    delete t;
}

void render(Target* t, const DrawList& list, COLORREF clear, bool vsync) {
    if (!S.ready || !t || !t->view) return;
    const UINT count = (UINT)(list.data.size() / sizeof(Vertex));
    if (count > S.vbCount) {  // a bigger vertex buffer, with room to spare
        drop(S.vb);
        S.vbCount = std::max<UINT>(count + count / 2, 6 * 4096);
        D3D11_BUFFER_DESC bd = {};
        bd.ByteWidth = S.vbCount * (UINT)sizeof(Vertex);
        bd.Usage = D3D11_USAGE_DYNAMIC;
        bd.BindFlags = D3D11_BIND_VERTEX_BUFFER;
        bd.CPUAccessFlags = D3D11_CPU_ACCESS_WRITE;
        if (FAILED(S.dev->CreateBuffer(&bd, nullptr, &S.vb))) {
            S.vbCount = 0;
            return;
        }
    }
    bool have = false;
    if (count && S.vb) {
        D3D11_MAPPED_SUBRESOURCE m = {};
        if (SUCCEEDED(S.ctx->Map(S.vb, 0, D3D11_MAP_WRITE_DISCARD, 0, &m))) {
            memcpy(m.pData, list.data.data(), (size_t)count * sizeof(Vertex));
            S.ctx->Unmap(S.vb, 0);
            have = true;
        }
    }
    const float back[4] = {GetRValue(clear) / 255.0f, GetGValue(clear) / 255.0f, GetBValue(clear) / 255.0f, 1.0f};
    const float frame[4] = {2.0f / (float)t->w, 2.0f / (float)t->h, 1.0f / (float)kAtlasSize, 1.0f / (float)kAtlasSize};
    D3D11_VIEWPORT vp = {};
    vp.Width = (FLOAT)t->w;
    vp.Height = (FLOAT)t->h;
    vp.MaxDepth = 1.0f;
    S.ctx->OMSetRenderTargets(1, &t->view, nullptr);
    S.ctx->RSSetViewports(1, &vp);
    S.ctx->ClearRenderTargetView(t->view, back);
    if (have) {
        const UINT stride = (UINT)sizeof(Vertex), offset = 0;
        S.ctx->UpdateSubresource(S.cb, 0, nullptr, frame, 0, 0);
        S.ctx->IASetInputLayout(S.layout);
        S.ctx->IASetPrimitiveTopology(D3D11_PRIMITIVE_TOPOLOGY_TRIANGLELIST);
        S.ctx->IASetVertexBuffers(0, 1, &S.vb, &stride, &offset);
        S.ctx->VSSetShader(S.vs, nullptr, 0);
        S.ctx->VSSetConstantBuffers(0, 1, &S.cb);
        S.ctx->PSSetConstantBuffers(0, 1, &S.cb);  // (the pixel shader needs it too: where in the atlas a picture is)
        S.ctx->PSSetShader(S.ps, nullptr, 0);
        S.ctx->PSSetShaderResources(0, 1, &S.atlasView);
        S.ctx->PSSetSamplers(0, 1, &S.smooth);
        S.ctx->RSSetState(S.raster);
        S.ctx->OMSetBlendState(S.blend, nullptr, 0xFFFFFFFF);
        // In runs: from one change of the clip, or of where pictures come from, to the next.
        const RECT all = {0, 0, t->w, t->h};
        UINT from = 0;
        RECT clip = all;
        const Sheet* skin = nullptr;
        size_t ci = 0, si = 0;
        while (from < count) {
            for (; ci < list.cuts.size() && list.cuts[ci].at <= from; ci++) {
                clip = all;
                if (list.cuts[ci].on) {
                    const RECT& c = list.cuts[ci].clip;
                    clip.left = std::clamp((int)c.left, 0, t->w);
                    clip.top = std::clamp((int)c.top, 0, t->h);
                    clip.right = std::clamp((int)c.right, (int)clip.left, t->w);
                    clip.bottom = std::clamp((int)c.bottom, (int)clip.top, t->h);
                }
            }
            for (; si < list.skins.size() && list.skins[si].at <= from; si++) skin = list.skins[si].sheet;
            UINT to = count;
            if (ci < list.cuts.size()) to = std::min(to, (UINT)list.cuts[ci].at);
            if (si < list.skins.size()) to = std::min(to, (UINT)list.skins[si].at);
            if (to <= from) break;  // (cannot be: what is at or before `from` was taken above)
            // (A sheet may have been freed since the list was made: then nothing is taken from it.)
            const bool there = skin && std::find(S.sheets.begin(), S.sheets.end(), skin) != S.sheets.end() && skin->view;
            ID3D11ShaderResourceView* pictures = there ? skin->view : S.atlasView;
            S.ctx->PSSetShaderResources(0, 1, &pictures);
            S.ctx->RSSetScissorRects(1, &clip);
            S.ctx->Draw(to - from, from);
            from = to;
        }
    }
    if (t->swap) t->swap->Present(vsync ? 1 : 0, 0);
}

bool readPixels(Target* t, std::vector<unsigned char>& bgra, int& w, int& h) { return t && readTexture(t->tex, bgra, w, h); }

}  // namespace gfx

// ====================================================================== the self-test and the test window
//
// --gfxtest draws the same scenes twice, with the renderer above and with GDI
// (what the editor draws with today), and writes them as pictures beside a
// report of what took how long. The pictures are how the renderer is checked
// while nothing on screen uses it yet.

namespace {

std::string toUtf8(const std::wstring& w) {
    if (w.empty()) return std::string();
    const int n = WideCharToMultiByte(CP_UTF8, 0, w.data(), (int)w.size(), nullptr, 0, nullptr, nullptr);
    std::string s((size_t)std::max(n, 0), '\0');
    if (n > 0) WideCharToMultiByte(CP_UTF8, 0, w.data(), (int)w.size(), &s[0], n, nullptr, nullptr);
    return s;
}

bool writeFile(const std::wstring& path, const void* data, size_t size) {
    HANDLE h = CreateFileW(path.c_str(), GENERIC_WRITE, 0, nullptr, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, nullptr);
    if (h == INVALID_HANDLE_VALUE) return false;
    DWORD put = 0;
    const bool ok = WriteFile(h, data, (DWORD)size, &put, nullptr) && put == (DWORD)size;
    CloseHandle(h);
    return ok;
}

}  // namespace

// A .bmp of 32 bits a pixel, rows from the top: B, G, R, and a byte that is not used.
bool gfxWriteBmp(const std::wstring& path, const std::vector<unsigned char>& bgra, int w, int h) {
    if (w <= 0 || h <= 0 || bgra.size() < (size_t)w * (size_t)h * 4) return false;
    BITMAPFILEHEADER fh = {};
    BITMAPINFOHEADER ih = {};
    const DWORD bytes = (DWORD)w * (DWORD)h * 4;
    fh.bfType = 0x4D42;  // "BM"
    fh.bfOffBits = sizeof(fh) + sizeof(ih);
    fh.bfSize = fh.bfOffBits + bytes;
    ih.biSize = sizeof(ih);
    ih.biWidth = w;
    ih.biHeight = -h;  // from the top
    ih.biPlanes = 1;
    ih.biBitCount = 32;
    ih.biCompression = BI_RGB;
    ih.biSizeImage = bytes;
    std::vector<unsigned char> file(fh.bfSize);
    memcpy(file.data(), &fh, sizeof(fh));
    memcpy(file.data() + sizeof(fh), &ih, sizeof(ih));
    memcpy(file.data() + fh.bfOffBits, bgra.data(), bytes);
    return writeFile(path, file.data(), file.size());
}

namespace {

double clockMs() {
    LARGE_INTEGER f, c;
    QueryPerformanceFrequency(&f);
    QueryPerformanceCounter(&c);
    return (double)c.QuadPart * 1000.0 / (double)f.QuadPart;
}

std::wstring num(double v, int digits = 2) {
    wchar_t b[48];
    swprintf(b, 48, L"%.*f", digits, v);
    return b;
}

// What a scene is drawn with: the renderer, or GDI.
struct Painter {
    virtual ~Painter() {}
    virtual void rect(float x, float y, float w, float h, COLORREF c) = 0;
    // font: 0 the UI's (Segoe UI 9 pt), 1 the editor's (Consolas 11 pt), 2 the UI's, semibold
    virtual void text(int font, float x, float y, const std::wstring& s, COLORREF c) = 0;
    // The editor's font on its grid of character cells, and how wide a cell is.
    virtual void grid(float x, float y, const std::wstring& s, COLORREF c) = 0;
    virtual float cell() = 0;
};

const wchar_t* const kFaces[3] = {L"Segoe UI", L"Consolas", L"Segoe UI"};
const float kSizes[3] = {12.0f, 14.6667f, 12.0f};  // pixels at 100%: 9 pt and 11 pt
const int kWeights[3] = {400, 400, 600};

struct DxPainter : Painter {
    gfx::DrawList list;
    gfx::Font* fonts[3] = {};
    explicit DxPainter(float scale) {
        for (int i = 0; i < 3; i++) fonts[i] = gfx::font(kFaces[i], floorf(kSizes[i] * scale + 0.5f), kWeights[i]);
    }
    void rect(float x, float y, float w, float h, COLORREF c) override { list.rect(x, y, w, h, c); }
    void text(int font, float x, float y, const std::wstring& s, COLORREF c) override { list.text(fonts[font], x, y, s, c); }
    void grid(float x, float y, const std::wstring& s, COLORREF c) override { list.textGrid(fonts[1], x, y, cell(), s.c_str(), s.size(), c); }
    float cell() override { return gfx::cellWidth(fonts[1]); }
};

struct GdiPainter : Painter {
    HDC dc = nullptr;
    HBITMAP bmp = nullptr;
    HGDIOBJ oldBmp = nullptr;
    HFONT fonts[3] = {};
    unsigned char* bits = nullptr;
    int w = 0, h = 0;
    GdiPainter(int width, int height, float scale) : w(width), h(height) {
        dc = CreateCompatibleDC(nullptr);
        BITMAPINFO bi = {};
        bi.bmiHeader.biSize = sizeof(bi.bmiHeader);
        bi.bmiHeader.biWidth = w;
        bi.bmiHeader.biHeight = -h;
        bi.bmiHeader.biPlanes = 1;
        bi.bmiHeader.biBitCount = 32;
        bi.bmiHeader.biCompression = BI_RGB;
        void* p = nullptr;
        bmp = CreateDIBSection(dc, &bi, DIB_RGB_COLORS, &p, nullptr, 0);
        bits = (unsigned char*)p;
        oldBmp = SelectObject(dc, bmp);
        SetBkMode(dc, TRANSPARENT);
        for (int i = 0; i < 3; i++)
            fonts[i] = CreateFontW(-(int)floorf(kSizes[i] * scale + 0.5f), 0, 0, 0, kWeights[i], 0, 0, 0, DEFAULT_CHARSET, OUT_DEFAULT_PRECIS,
                                   CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY, DEFAULT_PITCH, kFaces[i]);
    }
    ~GdiPainter() override {
        SelectObject(dc, oldBmp);
        for (HFONT f : fonts) DeleteObject(f);
        DeleteObject(bmp);
        DeleteDC(dc);
    }
    void rect(float x, float y, float rw, float rh, COLORREF c) override {
        const RECT r = {(LONG)x, (LONG)y, (LONG)(x + rw), (LONG)(y + rh)};
        SetBkColor(dc, c);
        ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &r, L"", 0, nullptr);
    }
    void text(int font, float x, float y, const std::wstring& s, COLORREF c) override {
        HGDIOBJ old = SelectObject(dc, fonts[font]);
        SetTextColor(dc, c);
        ExtTextOutW(dc, (int)x, (int)y, 0, nullptr, s.c_str(), (UINT)s.size(), nullptr);
        SelectObject(dc, old);
    }
    void grid(float x, float y, const std::wstring& s, COLORREF c) override { text(1, x, y, s, c); }
    float cell() override {
        HGDIOBJ old = SelectObject(dc, fonts[1]);
        SIZE sz = {};
        GetTextExtentPoint32W(dc, L"0", 1, &sz);
        SelectObject(dc, old);
        return (float)sz.cx;
    }
    std::vector<unsigned char> pixels() {
        GdiFlush();
        return std::vector<unsigned char>(bits, bits + (size_t)w * (size_t)h * 4);
    }
};

const int kSceneW = 920, kSceneH = 520;  // at 100%

// A bit of everything the editor draws: a tab row, lines of code in their colours, a selection, a status bar.
void sceneHalf(Painter& p, float s, float x0, bool dark) {
    const COLORREF bg = dark ? RGB(30, 30, 30) : RGB(255, 255, 255), fg = dark ? RGB(212, 212, 212) : RGB(30, 30, 30);
    const COLORREF face = dark ? RGB(45, 45, 48) : RGB(243, 243, 243), dim = dark ? RGB(150, 150, 150) : RGB(110, 110, 110);
    const COLORREF accent = dark ? RGB(76, 160, 255) : RGB(0, 95, 184), border = dark ? RGB(62, 62, 66) : RGB(214, 214, 214);
    const COLORREF keyword = dark ? RGB(86, 156, 214) : RGB(0, 0, 255), comment = dark ? RGB(106, 153, 85) : RGB(0, 128, 0);
    const COLORREF number = dark ? RGB(181, 206, 168) : RGB(9, 134, 88), sel = dark ? RGB(38, 79, 120) : RGB(173, 214, 255);
    const float W = 460 * s, H = kSceneH * s;
    p.rect(x0, 0, W, H, bg);
    // the tab row
    p.rect(x0, 0, W, 32 * s, face);
    p.rect(x0, 31 * s, W, 1 * s, border);
    p.rect(x0, 0, 120 * s, 32 * s, bg);
    p.rect(x0, 0, 120 * s, 2 * s, accent);
    p.text(0, x0 + 12 * s, 9 * s, L"main.cpp", fg);
    p.text(0, x0 + 132 * s, 9 * s, L"theme.cpp", dim);
    p.text(0, x0 + 232 * s, 9 * s, L"README.md", dim);
    // lines of code
    const float lh = 19 * s, left = x0 + 52 * s, cw = p.cell();
    float y = 40 * s;
    const wchar_t* nums[8] = {L" 1", L" 2", L" 3", L" 4", L" 5", L" 6", L" 7", L" 8"};
    for (int i = 0; i < 8; i++) p.grid(x0 + 14 * s, y + lh * i, nums[i], dim);
    p.grid(left, y, L"// The quick brown fox jumps over the lazy dog", comment);
    y += lh;
    p.grid(left, y, L"int", keyword);
    p.grid(left + 4 * cw, y, L"main(", fg);
    p.grid(left + 9 * cw, y, L"int", keyword);
    p.grid(left + 13 * cw, y, L"argc) {", fg);
    y += lh;
    p.rect(left + 4 * cw, y, 22 * cw, lh, sel);
    p.grid(left, y, L"    fuzzyScore(path, name) >= 0;", fg);
    y += lh;
    p.grid(left, y, L"    return", keyword);
    p.grid(left + 11 * cw, y, L"0123456789", number);
    p.grid(left + 21 * cw, y, L";", fg);
    y += lh;
    p.grid(left, y, L"}", fg);
    y += lh;
    p.grid(left, y, L"iIl1| oO0 {}[]() <=> != -> :: && || #@$%", fg);
    y += lh;
    p.grid(left, y, L"ABCDEFGHIJKLMNOPQRSTUVWXYZ abcdefghijklmnopqrstuvwxyz", fg);
    y += lh;
    p.grid(left, y, L"mmmmmmmmmm iiiiiiiiii WWWWWWWWWW ..........", dim);
    // a panel: rows of a list
    y = 210 * s;
    p.rect(x0, y, W, 1 * s, border);
    p.text(2, x0 + 12 * s, y + 8 * s, L"Default changelist", fg);
    p.text(0, x0 + 360 * s, y + 8 * s, L"3 files", dim);
    p.rect(x0, y + 28 * s, W, 24 * s, sel);
    p.text(0, x0 + 32 * s, y + 32 * s, L"main.cpp", fg);
    p.text(0, x0 + 100 * s, y + 32 * s, L"//depot/JustNotepad/src/win", dim);
    p.text(0, x0 + 32 * s, y + 56 * s, L"Workspace Files   File History   Changelists   Terminal", fg);
    p.text(0, x0 + 32 * s, y + 80 * s, L"The layout in use is saved by itself whenever it changes.", dim);
    p.text(0, x0 + 32 * s, y + 104 * s, L"AVATAR Wave Typography To. fi fl ffi \x00E9\x00F1\x00FC\x00DF \x0416\x0434\x0448 \x03B1\x03B2\x03B3", fg);
    // the status bar
    p.rect(x0, H - 24 * s, W, 24 * s, face);
    p.rect(x0, H - 24 * s, W, 1 * s, border);
    p.text(0, x0 + 12 * s, H - 19 * s, L"Ln 12, Col 34     UTF-8     CRLF     main  +3 ~1", fg);
}

void scene(Painter& p, float s) {
    sceneHalf(p, s, 0, false);
    sceneHalf(p, s, 460 * s, true);
}

// Pictures for the test, made once for each start of the renderer (-1: not yet).
struct TestPictures {
    int gradient = -1, icon = -1, iconBig = -1;
};
TestPictures g_pics;

// What only the renderer draws so far (the band above the status bar): shapes
// with smooth edges, pictures, text that is clipped and text that is cut short.
void extrasHalf(DxPainter& p, float s, float x0, bool dark) {
    gfx::DrawList& l = p.list;
    const COLORREF bg = dark ? RGB(30, 30, 30) : RGB(255, 255, 255), fg = dark ? RGB(212, 212, 212) : RGB(30, 30, 30);
    const COLORREF dim = dark ? RGB(150, 150, 150) : RGB(110, 110, 110), accent = dark ? RGB(76, 160, 255) : RGB(0, 95, 184);
    const COLORREF border = dark ? RGB(62, 62, 66) : RGB(214, 214, 214);
    const COLORREF added = RGB(46, 160, 67), removed = RGB(218, 54, 51), changed = RGB(210, 153, 34), depot = RGB(56, 132, 244);
    if (g_pics.gradient < 0) {
        unsigned char px[16 * 16 * 4];
        for (int y = 0; y < 16; y++)
            for (int x = 0; x < 16; x++) {
                const int a = x * 17;  // clear on the left, solid on the right
                unsigned char* q = px + (y * 16 + x) * 4;
                q[0] = 0;
                q[1] = (unsigned char)(128 * a / 255);
                q[2] = (unsigned char)a;
                q[3] = (unsigned char)a;
            }
        g_pics.gradient = gfx::addImage(px, 16, 16);
        g_pics.icon = gfx::addIcon(LoadIconW(nullptr, IDI_INFORMATION), 16);
        g_pics.iconBig = gfx::addIcon(LoadIconW(nullptr, IDI_INFORMATION), 32);
    }
    const float u = s;  // icons are designed on 16 units; a unit is a pixel at 100%
    float x = x0 + 12 * s;
    float y = 345 * s;
    l.rect(x0, y - 5 * s, 460 * s, 1 * s, border);

    // The marks of a file's state: a disc at the bottom right of a 16-unit square, with a sign in it.
    const float k = 2.2f * u, w = 1.5f * u;
    for (int i = 0; i < 8; i++, x += 26 * s) {
        const float cx = x + 11 * u, cy = y + 11 * u, r = 4.5f * u;
        l.rect(x + 3 * u, y + 1.5f * u, 9.5f * u, 13 * u, border);  // (where the file's icon would be)
        l.disc(cx, cy, r + u, bg);
        switch (i) {
        case 0:  // checked out: a tick
            l.disc(cx, cy, r, accent);
            l.line(cx - k, cy + 0.1f * u, cx - 0.5f * u, cy + k * 0.8f, w, bg);
            l.line(cx - 0.5f * u, cy + k * 0.8f, cx + k, cy - k * 0.8f, w, bg);
            break;
        case 1:  // added: a plus
            l.disc(cx, cy, r, added);
            l.line(cx - k, cy, cx + k, cy, w, bg);
            l.line(cx, cy - k, cx, cy + k, w, bg);
            break;
        case 2:  // deleted: a minus
            l.disc(cx, cy, r, removed);
            l.line(cx - k, cy, cx + k, cy, w, bg);
            break;
        case 3:  // missing: a cross
            l.disc(cx, cy, r, removed);
            l.line(cx - k * 0.8f, cy - k * 0.8f, cx + k * 0.8f, cy + k * 0.8f, w, bg);
            l.line(cx + k * 0.8f, cy - k * 0.8f, cx - k * 0.8f, cy + k * 0.8f, w, bg);
            break;
        case 4:  // branched: an arrow
            l.disc(cx, cy, r, depot);
            l.line(cx - k, cy, cx + k, cy, w, bg);
            l.line(cx + 0.3f * u, cy - k * 0.8f, cx + k, cy, w, bg);
            l.line(cx + 0.3f * u, cy + k * 0.8f, cx + k, cy, w, bg);
            break;
        case 5:  // changed without being checked out: an exclamation mark
            l.disc(cx, cy, r, changed);
            l.line(cx, cy - k, cx, cy + 0.4f * u, w, bg);
            l.disc(cx, cy + 2.2f * u, 0.8f * u, bg);
            break;
        case 6:  // untracked: a dot
            l.disc(cx, cy, r, dim);
            l.disc(cx, cy, 1.3f * u, bg);
            break;
        default:  // writable: an open circle
            l.ring(cx, cy, r, 1.4f * u, dim);
            break;
        }
    }
    // fold marks, the close button's cross, a changelist's triangle, the spinner
    {
        const float cx = x + 8 * u, cy = y + 8 * u;
        l.line(cx - 1.5f * u, cy - 4.5f * u, cx + 2.5f * u, cy, 1.3f * u, dim);
        l.line(cx + 2.5f * u, cy, cx - 1.5f * u, cy + 4.5f * u, 1.3f * u, dim);
        x += 22 * s;
    }
    {
        const float cx = x + 8 * u, cy = y + 8 * u;
        l.line(cx - 4.5f * u, cy - 1.5f * u, cx, cy + 2.5f * u, 1.3f * u, dim);
        l.line(cx, cy + 2.5f * u, cx + 4.5f * u, cy - 1.5f * u, 1.3f * u, dim);
        x += 22 * s;
    }
    {
        const float cx = x + 8 * u, cy = y + 8 * u, e = 3.5f * u;
        l.line(cx - e, cy - e, cx + e, cy + e, 1.2f * u, fg);
        l.line(cx + e, cy - e, cx - e, cy + e, 1.2f * u, fg);
        x += 22 * s;
    }
    {
        const float ax = x + 8 * u, ay = y + 2.5f * u, bx = x + 14 * u, by = y + 13.5f * u, cx = x + 2 * u, cy = y + 13.5f * u;
        l.triangle(ax, ay, bx, by, cx, cy, depot, 0.3f);
        l.line(ax, ay, bx, by, 1.4f * u, depot);
        l.line(bx, by, cx, cy, 1.4f * u, depot);
        l.line(cx, cy, ax, ay, 1.4f * u, depot);
        x += 22 * s;
    }
    for (int i = 0; i < 8; i++) {
        const float a = (float)i * 0.785398f;
        l.disc(x + 8 * u + cosf(a) * 5.5f * u, y + 8 * u + sinf(a) * 5.5f * u, 1.4f * u, accent, (float)(i + 1) / 8.0f);
    }
    x += 26 * s;
    // pictures: as they are, larger, and half clear
    l.image(g_pics.icon, x, y, 16, 16);
    l.image(g_pics.icon, x + 22 * s, y, 16 * s * 1.5f, 16 * s * 1.5f);
    l.image(g_pics.iconBig, x + 54 * s, y - 2 * s, 32, 32);
    l.image(g_pics.gradient, x + 94 * s, y, 16, 16);
    l.image(g_pics.gradient, x + 116 * s, y, 48 * s, 16 * s, 0.5f);

    // Lines at every angle and a few widths, discs and rings of every size.
    y = 378 * s;
    for (int wi = 0; wi < 3; wi++) {
        const float ox = x0 + 14 * s + (float)wi * 62 * s, oy = y + 52 * s, lw = wi == 0 ? 1.0f : wi == 1 ? 1.5f * s : 3.0f * s;
        for (int i = 0; i <= 6; i++) {
            const float a = (float)i * 0.261799f;
            l.line(ox, oy, ox + cosf(a) * 50 * s, oy - sinf(a) * 50 * s, lw, fg);
        }
    }
    x = x0 + 206 * s;
    for (int i = 1; i <= 8; i++) {
        l.disc(x, y + 12 * s, (float)i * 0.5f * s + 0.5f, fg);
        l.ring(x, y + 38 * s, (float)i * s, 1.0f, accent);
        x += (float)(i * 2 + 6) * s;
    }
    // Half-clear rectangles over each other and over text.
    x = x0 + 330 * s;
    p.text(0, x, y + 6 * s, L"under the glass", fg);
    l.rect(x, y, 60 * s, 30 * s, accent, 0.35f);
    l.rect(x + 30 * s, y + 12 * s, 60 * s, 30 * s, removed, 0.35f);

    // Text behind a clip, and text cut short to fit.
    y = 448 * s;
    const RECT clip = {(LONG)(x0 + 12 * s), (LONG)y, (LONG)(x0 + 152 * s), (LONG)(y + 16 * s)};
    l.rect((float)clip.left - 1, (float)clip.top - 1, (float)(clip.right - clip.left) + 2, (float)(clip.bottom - clip.top) + 2, border);
    l.rect((float)clip.left, (float)clip.top, (float)(clip.right - clip.left), (float)(clip.bottom - clip.top), bg);
    l.pushClip(clip);
    p.text(0, x0 + 4 * s, y - 6 * s, L"Clipped on every side: this text is cut by a rectangle", fg);
    p.text(0, x0 + 4 * s, y + 7 * s, L"and so is the line below it, at its top", dim);
    l.popClip();
    const float fx = x0 + 170 * s, fw = 130 * s;
    l.rect(fx - 1, y - 1, fw + 2, 18 * s, border);
    l.rect(fx, y, fw, 18 * s - 2, bg);
    l.textFit(p.fonts[0], fx, y, fw, L"//depot/JustNotepad/src/win/main.cpp", fg);
    l.textFit(p.fonts[0], fx + 144 * s, y, fw, L"short enough", fg);
}

void extras(DxPainter& p, float s) {
    extrasHalf(p, s, 0, false);
    extrasHalf(p, s, 460 * s, true);
}

// A screen full of text, as a big editor window has: 60 lines of 200 characters.
const int kBenchRows = 60, kBenchCols = 200, kBenchW = 1920, kBenchH = 1200, kBenchFrames = 200;

std::vector<std::wstring> benchLines() {
    std::vector<std::wstring> v;
    const std::wstring src = L"for (size_t i = 0; i < rows.size(); i++) { const Row& r = rows[i]; paintRow(dc, r, y + (int)i * lineH); }  // ";
    for (int r = 0; r < kBenchRows; r++) {
        std::wstring s;
        while ((int)s.size() < kBenchCols) s += src.substr((size_t)r % 7);
        s.resize((size_t)kBenchCols);
        v.push_back(s);
    }
    return v;
}

struct BenchResult {
    double build = 0, draw = 0;  // milliseconds a frame
};

BenchResult benchDx() {
    BenchResult res;
    gfx::Font* f = gfx::font(kFaces[1], 15.0f, 400);
    gfx::Target* t = gfx::targetOffscreen(kBenchW, kBenchH);
    if (!f || !t) return res;
    const std::vector<std::wstring> lines = benchLines();
    gfx::DrawList list;
    const float cw = gfx::cellWidth(f);
    for (int r = 0; r < kBenchRows; r++) list.text(f, 8, 4 + 19.0f * r, lines[(size_t)r], RGB(30, 30, 30));  // (the glyphs get into the atlas)
    gfx::render(t, list, RGB(255, 255, 255));
    double build = 0;
    const double t0 = clockMs();
    for (int i = 0; i < kBenchFrames; i++) {
        const double b0 = clockMs();
        list.clear();
        for (int r = 0; r < kBenchRows; r++)
            list.textGrid(f, 8, 4 + 19.0f * r, cw, lines[(size_t)r].c_str(), lines[(size_t)r].size(), RGB(30, 30, 30));
        build += clockMs() - b0;
        gfx::render(t, list, RGB(255, 255, 255));
    }
    std::vector<unsigned char> px;  // reading the picture back waits for the graphics card to have finished
    int w = 0, h = 0;
    gfx::readPixels(t, px, w, h);
    const double total = clockMs() - t0;
    res.build = build / kBenchFrames;
    res.draw = (total - build) / kBenchFrames;
    gfx::release(t);
    return res;
}

double benchGdi() {
    GdiPainter p(kBenchW, kBenchH, 1.0f);
    const std::vector<std::wstring> lines = benchLines();
    HFONT f = CreateFontW(-15, 0, 0, 0, 400, 0, 0, 0, DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY, DEFAULT_PITCH,
                          kFaces[1]);
    HGDIOBJ old = SelectObject(p.dc, f);
    SetTextColor(p.dc, RGB(30, 30, 30));
    const double t0 = clockMs();
    for (int i = 0; i < kBenchFrames; i++) {
        p.rect(0, 0, (float)kBenchW, (float)kBenchH, RGB(255, 255, 255));
        for (int r = 0; r < kBenchRows; r++) ExtTextOutW(p.dc, 8, 4 + 19 * r, 0, nullptr, lines[(size_t)r].c_str(), (UINT)lines[(size_t)r].size(), nullptr);
    }
    GdiFlush();
    const double total = clockMs() - t0;
    SelectObject(p.dc, old);
    DeleteObject(f);
    return total / kBenchFrames;
}

int selfTest(const std::wstring& dir) {
    CreateDirectoryW(dir.c_str(), nullptr);
    std::wstring report = L"JustNotepad renderer self-test\r\n\r\n";
    const float scales[2] = {1.0f, 1.5f};
    int failures = 0;

    for (int pass = 0; pass < 2; pass++) {  // the graphics card, then Windows' software renderer
        const wchar_t* name = pass == 0 ? L"card" : L"warp";
        std::wstring err;
        const double t0 = clockMs();
        if (!gfx::init(&err, pass == 1)) {
            report += std::wstring(L"[") + name + L"] could not start: " + err + L"\r\n\r\n";
            failures++;
            continue;
        }
        g_pics = TestPictures();
        const double started = clockMs() - t0;
        const gfx::Info& made = gfx::info();
        wchar_t level[16];
        swprintf(level, 16, L"0x%04x", (unsigned)made.featureLevel);
        report += std::wstring(L"[") + name + L"]\r\n";
        report += L"adapter: " + made.adapter + (made.software ? L"  (software)" : L"") + L"\r\n";
        report += std::wstring(L"feature level: ") + level + L"\r\n";
        report += L"start: " + num(started) + L" ms  (device " + num(made.msDevice) + L", shaders " + num(made.msShaders) + L", DirectWrite " +
                  num(made.msText) + L")\r\n";
        for (float s : scales) {
            const int w = (int)(kSceneW * s), h = (int)(kSceneH * s);
            const double f0 = clockMs();
            DxPainter p(s);
            scene(p, s);
            extras(p, s);
            gfx::Target* t = gfx::targetOffscreen(w, h);
            std::vector<unsigned char> px;
            int pw = 0, ph = 0;
            bool ok = false;
            if (t) {
                gfx::render(t, p.list, RGB(255, 0, 255));  // (magenta would show where nothing was drawn)
                ok = gfx::readPixels(t, px, pw, ph);
                gfx::release(t);
            }
            const double first = clockMs() - f0;
            const std::wstring file = std::wstring(L"dx_") + name + (s == 1.0f ? L"_100.bmp" : L"_150.bmp");
            if (ok && gfxWriteBmp(dir + L"\\" + file, px, pw, ph)) {
                report += file + L": " + std::to_wstring(p.list.vertices() / 3) + L" triangles, " + num(first) +
                          L" ms with making the fonts and glyphs\r\n";
            } else {
                report += file + L": FAILED\r\n";
                failures++;
            }
        }
        const BenchResult b = benchDx();
        report += L"a screen of text (" + std::to_wstring(kBenchRows) + L" x " + std::to_wstring(kBenchCols) + L" characters, " +
                  std::to_wstring(kBenchW) + L" x " + std::to_wstring(kBenchH) + L"): building the frame " + num(b.build, 3) +
                  L" ms, drawing it " + num(b.draw, 3) + L" ms\r\n\r\n";
        gfx::shutdown();
    }

    report += L"[gdi]\r\n";
    for (float s : scales) {
        const int w = (int)(kSceneW * s), h = (int)(kSceneH * s);
        GdiPainter p(w, h, s);
        scene(p, s);
        const std::wstring file = s == 1.0f ? L"gdi_100.bmp" : L"gdi_150.bmp";
        if (gfxWriteBmp(dir + L"\\" + file, p.pixels(), w, h)) {
            report += file + L"\r\n";
        } else {
            report += file + L": FAILED\r\n";
            failures++;
        }
    }
    report += L"a screen of text, the same: " + num(benchGdi(), 3) + L" ms a frame\r\n";

    const std::string utf8 = "\xEF\xBB\xBF" + toUtf8(report);
    writeFile(dir + L"\\report.txt", utf8.data(), utf8.size());
    return failures;
}

// ---- the test window: frames at the display's rate, with what a frame costs

gfx::Target* g_winTarget = nullptr;

LRESULT CALLBACK testProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_SIZE:
        if (g_winTarget && wp != SIZE_MINIMIZED) gfx::resize(g_winTarget, (int)LOWORD(lp), (int)HIWORD(lp));
        return 0;
    case WM_ERASEBKGND: return 1;
    case WM_KEYDOWN:
        if (wp == VK_ESCAPE) DestroyWindow(hwnd);
        return 0;
    case WM_DESTROY:
        PostQuitMessage(0);
        return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

int testWindow() {
    std::wstring err;
    if (!gfx::init(&err)) {
        MessageBoxW(nullptr, err.c_str(), L"JustNotepad renderer", MB_OK | MB_ICONERROR);
        return 1;
    }
    WNDCLASSEXW wc = {};
    wc.cbSize = sizeof(wc);
    wc.lpfnWndProc = testProc;
    wc.hInstance = GetModuleHandleW(nullptr);
    wc.hCursor = LoadCursorW(nullptr, IDC_ARROW);
    wc.lpszClassName = L"JustNotepadGfxTest";
    RegisterClassExW(&wc);
    HWND hwnd = CreateWindowExW(0, wc.lpszClassName, L"JustNotepad renderer test (Esc closes)", WS_OVERLAPPEDWINDOW, CW_USEDEFAULT, CW_USEDEFAULT,
                                1100, 700, nullptr, nullptr, wc.hInstance, nullptr);
    if (!hwnd) return 1;
    g_winTarget = gfx::targetForWindow(hwnd);
    if (!g_winTarget) {
        MessageBoxW(nullptr, L"No swap chain could be made for the window.", L"JustNotepad renderer", MB_OK | MB_ICONERROR);
        return 1;
    }
    ShowWindow(hwnd, SW_SHOW);
    const gfx::Info made = gfx::info();
    double last = clockMs(), shownMs = 0, cpuMs = 0;
    int frames = 0;
    bool run = true;
    while (run) {
        MSG m;
        while (PeekMessageW(&m, nullptr, 0, 0, PM_REMOVE)) {
            if (m.message == WM_QUIT) run = false;
            TranslateMessage(&m);
            DispatchMessageW(&m);
        }
        if (!run) break;
        RECT rc;
        GetClientRect(hwnd, &rc);
        if (rc.right <= 0 || rc.bottom <= 0) {  // minimised
            Sleep(50);
            continue;
        }
        const float s = (float)GetDpiForWindow(hwnd) / 96.0f;
        const double b0 = clockMs();
        DxPainter p(s);
        scene(p, s);
        extras(p, s);
        gfx::Font* ui = p.fonts[0];
        const float y = (kSceneH + 16) * s;
        const double now = clockMs();
        p.list.rect(0, y - 8 * s, (float)rc.right, 1 * s, RGB(214, 214, 214));
        p.list.text(ui, 12 * s, y, made.adapter + (made.software ? L"  (software)" : L""), RGB(30, 30, 30));
        p.list.text(ui, 12 * s, y + 20 * s, L"frame: " + num(shownMs) + L" ms between frames, " + num(cpuMs, 3) + L" ms to build", RGB(30, 30, 30));
        p.list.text(ui, 12 * s, y + 40 * s, L"window: " + std::to_wstring(rc.right) + L" x " + std::to_wstring(rc.bottom) + L" at " +
                                                std::to_wstring((int)(s * 100 + 0.5f)) + L"%   frames: " + std::to_wstring(frames),
                    RGB(30, 30, 30));
        // Something that moves, to see that frames follow the display evenly.
        const float span = std::max(1.0f, (float)rc.right - 80 * s);
        const float bx = (float)fmod(now / 4.0, (double)span * 2.0);
        p.list.rect(bx < span ? bx : span * 2 - bx, y + 68 * s, 80 * s, 12 * s, RGB(0, 95, 184));
        cpuMs = clockMs() - b0;
        gfx::render(g_winTarget, p.list, RGB(255, 255, 255));
        const double t = clockMs();
        shownMs = t - last;
        last = t;
        frames++;
    }
    gfx::release(g_winTarget);
    g_winTarget = nullptr;
    gfx::shutdown();
    return 0;
}

}  // namespace

int gfxCommandLine() {
    for (int i = 1; i < __argc; i++) {
        if (lstrcmpiW(__wargv[i], L"--gfxtest") == 0) {
            wchar_t full[MAX_PATH] = L"";
            const wchar_t* dir = i + 1 < __argc ? __wargv[i + 1] : L"gfx";
            if (!GetFullPathNameW(dir, MAX_PATH, full, nullptr)) return 2;
            return 1 + selfTest(full);
        }
        if (lstrcmpiW(__wargv[i], L"--gfxwindow") == 0) return 1 + testWindow();
    }
    return 0;
}
