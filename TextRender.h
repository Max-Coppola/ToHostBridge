#pragma once
#include <d3d11.h>
#include "imgui.h"

// Draws ImGui's text the way Windows does. ImGui smooths letters in plain grey, without
// hinting, which looks soft at normal sizes. Here GDI draws them, so they follow the
// user's ClearType settings, and a small pixel shader blends red, green and blue apart.
namespace TextRender {
    // False when the graphics card cannot blend this way; ImGui's own text is used then.
    bool Init(ID3D11Device* device);
    // Replaces the Latin letters of a font that was added to the atlas.
    void UseWindowsGlyphs(ImFontAtlas* atlas, ImFont* font, int height, bool bold);
    // Builds the atlas, with the letters from UseWindowsGlyphs in it.
    void BuildAtlas(ImFontAtlas* atlas);
    // Call once per frame, after ImGui::NewFrame().
    void BeginFrame();
    bool IsActive();
    void Shutdown();
}
