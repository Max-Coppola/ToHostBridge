#include "TextRender.h"
#include <d3dcompiler.h>
#include <windows.h>
#include <algorithm>
#include <cstring>
#include <vector>

namespace {
    ID3D11PixelShader* g_shader = nullptr;
    ID3D11BlendState* g_blend = nullptr;

    struct Glyph { int rect; wchar_t character; int originX; HFONT font; };
    std::vector<Glyph> g_glyphs;
    std::vector<HFONT> g_fonts;

    // Coverage per color channel: rgb * a covers both the letters from GDI (a = 1)
    // and everything else in ImGui's atlas (rgb = 1).
    const char SHADER[] = R"(
        struct Input { float4 pos : SV_POSITION; float4 col : COLOR0; float2 uv : TEXCOORD0; };
        struct Output { float4 color : SV_Target0; float4 coverage : SV_Target1; };
        sampler sampler0;
        Texture2D texture0;
        Output main(Input input) {
            float4 tex = texture0.Sample(sampler0, input.uv);
            Output o;
            o.coverage = float4(tex.rgb * tex.a, tex.a) * input.col.a;
            o.color = float4(input.col.rgb, 1) * o.coverage;
            return o;
        })";

    void UseTextShader(const ImDrawList*, const ImDrawCmd*) {
        ID3D11Device* device = nullptr;
        ID3D11DeviceContext* context = nullptr;
        g_shader->GetDevice(&device);
        device->GetImmediateContext(&context);
        const float factor[4] = {};
        context->PSSetShader(g_shader, nullptr, 0);
        context->OMSetBlendState(g_blend, factor, 0xffffffff);
        context->Release();
        device->Release();
    }
}

bool TextRender::Init(ID3D11Device* device) {
    if (device->GetFeatureLevel() < D3D_FEATURE_LEVEL_10_0) return false;

    ID3DBlob* code = nullptr;
    if (FAILED(D3DCompile(SHADER, sizeof(SHADER) - 1, nullptr, nullptr, nullptr, "main", "ps_4_0", 0, 0, &code, nullptr))) return false;
    device->CreatePixelShader(code->GetBufferPointer(), code->GetBufferSize(), nullptr, &g_shader);
    code->Release();

    D3D11_BLEND_DESC desc = {};
    auto& target = desc.RenderTarget[0];
    target.BlendEnable = TRUE;
    target.SrcBlend = target.SrcBlendAlpha = D3D11_BLEND_ONE;
    target.DestBlend = D3D11_BLEND_INV_SRC1_COLOR;
    target.DestBlendAlpha = D3D11_BLEND_INV_SRC1_ALPHA;
    target.BlendOp = target.BlendOpAlpha = D3D11_BLEND_OP_ADD;
    target.RenderTargetWriteMask = D3D11_COLOR_WRITE_ENABLE_ALL;
    device->CreateBlendState(&desc, &g_blend);

    if (!g_shader || !g_blend) Shutdown();
    return g_shader != nullptr;
}

void TextRender::UseWindowsGlyphs(ImFontAtlas* atlas, ImFont* font, int height, bool bold) {
    if (!g_shader) return;
    HFONT gdiFont = CreateFontW(height, 0, 0, 0, bold ? FW_BOLD : FW_NORMAL, FALSE, FALSE, FALSE, DEFAULT_CHARSET,
        OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, DEFAULT_QUALITY, DEFAULT_PITCH, L"Segoe UI");
    if (!gdiFont) return;
    g_fonts.push_back(gdiFont);

    HDC dc = CreateCompatibleDC(nullptr);
    HGDIOBJ previous = SelectObject(dc, gdiFont);
    TEXTMETRICW metrics = {};
    GetTextMetricsW(dc, &metrics);
    const float top = static_cast<float>((height - metrics.tmHeight) / 2);

    for (int c = 0x20; c <= 0xFF; ++c) {
        if (c >= 0x7F && c < 0xA0) continue; // control characters
        ABC abc = {};
        if (!GetCharABCWidthsW(dc, c, c, &abc)) continue;
        // ClearType spreads a little past the letter on both sides
        const int left = abc.abcA - 2;
        const int width = static_cast<int>(abc.abcB) + 4;
        const float advance = static_cast<float>(abc.abcA + static_cast<int>(abc.abcB) + abc.abcC);
        const int rect = atlas->AddCustomRectFontGlyph(font, static_cast<ImWchar>(c), width, metrics.tmHeight,
            advance, ImVec2(static_cast<float>(left), top));
        g_glyphs.push_back({ rect, static_cast<wchar_t>(c), -left, gdiFont });
    }
    SelectObject(dc, previous);
    DeleteDC(dc);
}

void TextRender::BuildAtlas(ImFontAtlas* atlas) {
    atlas->Build();
    if (g_glyphs.empty()) return;

    unsigned char* pixels = nullptr;
    int atlasWidth = 0, atlasHeight = 0;
    atlas->GetTexDataAsRGBA32(&pixels, &atlasWidth, &atlasHeight);

    int width = 0, height = 0;
    for (const Glyph& g : g_glyphs) {
        const ImFontAtlasCustomRect* rect = atlas->GetCustomRectByIndex(g.rect);
        width = (std::max)(width, static_cast<int>(rect->Width));
        height = (std::max)(height, static_cast<int>(rect->Height));
    }

    BITMAPINFO info = {};
    info.bmiHeader = { sizeof(BITMAPINFOHEADER), width, -height, 1, 32, BI_RGB };
    unsigned char* bits = nullptr;
    HDC dc = CreateCompatibleDC(nullptr);
    HBITMAP bitmap = CreateDIBSection(dc, &info, DIB_RGB_COLORS, reinterpret_cast<void**>(&bits), nullptr, 0);
    if (bitmap) {
        HGDIOBJ previousBitmap = SelectObject(dc, bitmap);
        HGDIOBJ previousFont = GetCurrentObject(dc, OBJ_FONT);
        SetTextColor(dc, RGB(255, 255, 255));
        SetBkMode(dc, TRANSPARENT);
        for (const Glyph& g : g_glyphs) {
            const ImFontAtlasCustomRect* rect = atlas->GetCustomRectByIndex(g.rect);
            memset(bits, 0, static_cast<size_t>(width) * height * 4);
            SelectObject(dc, g.font);
            TextOutW(dc, g.originX, 0, &g.character, 1);
            GdiFlush();
            for (int y = 0; y < rect->Height; ++y) {
                const unsigned char* from = bits + static_cast<size_t>(y) * width * 4;
                unsigned char* to = pixels + (static_cast<size_t>(rect->Y + y) * atlasWidth + rect->X) * 4;
                for (int x = 0; x < rect->Width; ++x, from += 4, to += 4) {
                    to[0] = from[2]; to[1] = from[1]; to[2] = from[0]; to[3] = 255; // BGR to RGB
                }
            }
        }
        SelectObject(dc, previousFont);
        SelectObject(dc, previousBitmap);
        DeleteObject(bitmap);
    }
    DeleteDC(dc);
    for (HFONT f : g_fonts) DeleteObject(f);
    g_fonts.clear();
    g_glyphs.clear();
}

void TextRender::BeginFrame() {
    // The background is drawn first, so this covers the whole frame
    if (g_shader) ImGui::GetBackgroundDrawList()->AddCallback(UseTextShader, nullptr);
}

bool TextRender::IsActive() { return g_shader != nullptr; }

void TextRender::Shutdown() {
    if (g_shader) { g_shader->Release(); g_shader = nullptr; }
    if (g_blend) { g_blend->Release(); g_blend = nullptr; }
}
