// Printing without GDI: the pages are drawn with Direct2D (text with
// DirectWrite) into command lists, which Direct2D's print control turns into
// an XPS document for the printer's queue.
//
// (A file of its own: Direct2D's DrawText must not meet vgdi.h's names.)
#ifndef UNICODE
#define UNICODE
#endif
#define WIN32_LEAN_AND_MEAN
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>
#include <objbase.h>
#include <d3d11.h>
#include <d2d1_1.h>
#include <dwrite.h>
#include <wincodec.h>
#include <documenttarget.h>
#include <prntvpt.h>
#include <winspool.h>

#include <algorithm>
#include <string>
#include <vector>

#include "ui.h"

#pragma comment(lib, "d2d1.lib")
#pragma comment(lib, "d3d11.lib")
#pragma comment(lib, "dwrite.lib")
#pragma comment(lib, "windowscodecs.lib")
#pragma comment(lib, "prntvpt.lib")
#pragma comment(lib, "winspool.lib")
#pragma comment(lib, "ole32.lib")

namespace {

template <class T>
void drop(T*& p) {
    if (p) p->Release();
    p = nullptr;
}

std::wstring hexOf(HRESULT hr) {
    wchar_t b[16];
    swprintf_s(b, L"0x%08X", (unsigned)hr);
    return b;
}

// The paper the printer uses unless told otherwise, in DIPs (1/96 inch), and a print
// ticket for the job (its copies); null when the printer's settings cannot be read.
void printerSetup(const UiPrint& p, float& w, float& h, IStream** ticket) {
    // A4 where the metric system is used, Letter elsewhere, until the printer says.
    DWORD metric = 0;
    GetLocaleInfoEx(LOCALE_NAME_USER_DEFAULT, LOCALE_IMEASURE | LOCALE_RETURN_NUMBER, (LPWSTR)&metric, sizeof(metric) / sizeof(wchar_t));
    float mmW = metric == 0 ? 210.0f : 215.9f, mmH = metric == 0 ? 297.0f : 279.4f;
    *ticket = nullptr;
    HANDLE printer = nullptr;
    if (OpenPrinterW((LPWSTR)p.printer.c_str(), &printer, nullptr) && printer) {
        const LONG size = DocumentPropertiesW(nullptr, printer, (LPWSTR)p.printer.c_str(), nullptr, nullptr, 0);
        if (size > 0) {
            std::vector<BYTE> buf((size_t)size);
            DEVMODEW* dm = (DEVMODEW*)buf.data();
            if (DocumentPropertiesW(nullptr, printer, (LPWSTR)p.printer.c_str(), dm, nullptr, DM_OUT_BUFFER) == IDOK) {
                if ((dm->dmFields & DM_PAPERLENGTH) && (dm->dmFields & DM_PAPERWIDTH) && dm->dmPaperLength > 0 && dm->dmPaperWidth > 0) {
                    mmW = dm->dmPaperWidth / 10.0f;
                    mmH = dm->dmPaperLength / 10.0f;
                } else if (dm->dmFields & DM_PAPERSIZE) {
                    switch (dm->dmPaperSize) {
                    case DMPAPER_LETTER: mmW = 215.9f; mmH = 279.4f; break;
                    case DMPAPER_LEGAL: mmW = 215.9f; mmH = 355.6f; break;
                    case DMPAPER_A4: mmW = 210.0f; mmH = 297.0f; break;
                    case DMPAPER_A3: mmW = 297.0f; mmH = 420.0f; break;
                    case DMPAPER_A5: mmW = 148.0f; mmH = 210.0f; break;
                    default: break;
                    }
                }
                if ((dm->dmFields & DM_ORIENTATION) && dm->dmOrientation == DMORIENT_LANDSCAPE) std::swap(mmW, mmH);
                dm->dmCopies = (short)std::clamp(p.copies, 1, 999);
                dm->dmFields |= DM_COPIES;
                HPTPROVIDER prov = nullptr;
                if (SUCCEEDED(PTOpenProvider(p.printer.c_str(), 1, &prov)) && prov) {
                    IStream* s = nullptr;
                    if (SUCCEEDED(CreateStreamOnHGlobal(nullptr, TRUE, &s)) && s) {
                        if (SUCCEEDED(PTConvertDevModeToPrintTicket(prov, (ULONG)size, dm, kPTJobScope, s))) {
                            const LARGE_INTEGER zero = {};
                            s->Seek(zero, STREAM_SEEK_SET, nullptr);
                            *ticket = s;
                            s = nullptr;
                        }
                        drop(s);
                    }
                    PTCloseProvider(prov);
                }
            }
        }
        ClosePrinter(printer);
    }
    w = mmW / 25.4f * 96.0f;
    h = mmH / 25.4f * 96.0f;
}

// The text as the lines of the pages: tabs to spaces, cut where a line is wider than `cols`.
std::vector<std::wstring> pageLines(const std::wstring& text, int cols, int tabWidth) {
    std::vector<std::wstring> out;
    if (cols < 1) cols = 1;
    if (tabWidth < 1) tabWidth = 4;
    std::wstring line;
    auto flush = [&]() {
        if (line.empty()) {
            out.push_back(line);
            return;
        }
        for (size_t at = 0; at < line.size(); at += (size_t)cols) out.push_back(line.substr(at, (size_t)cols));
        line.clear();
    };
    for (size_t i = 0; i < text.size(); i++) {
        const wchar_t c = text[i];
        if (c == L'\r') {
            if (i + 1 < text.size() && text[i + 1] == L'\n') i++;
            flush();
        } else if (c == L'\n') {
            flush();
        } else if (c == L'\t') {
            const size_t n = (size_t)tabWidth - line.size() % (size_t)tabWidth;
            line.append(n, L' ');
        } else if (c != L'\f') {
            line += c;
        }
    }
    if (!line.empty() || out.empty()) flush();
    return out;
}

float layoutWidth(IDWriteFactory* dw, IDWriteTextFormat* f, const wchar_t* s) {
    IDWriteTextLayout* l = nullptr;
    float w = 0;
    if (SUCCEEDED(dw->CreateTextLayout(s, (UINT32)wcslen(s), f, 10000.0f, 1000.0f, &l)) && l) {
        DWRITE_TEXT_METRICS m = {};
        if (SUCCEEDED(l->GetMetrics(&m))) w = m.widthIncludingTrailingWhitespace;
        l->Release();
    }
    return w;
}

float lineHeight(IDWriteFactory* dw, IDWriteTextFormat* f) {
    IDWriteTextLayout* l = nullptr;
    float h = 0;
    if (SUCCEEDED(dw->CreateTextLayout(L"Ag", 2, f, 10000.0f, 1000.0f, &l)) && l) {
        DWRITE_TEXT_METRICS m = {};
        if (SUCCEEDED(l->GetMetrics(&m))) h = m.height;
        l->Release();
    }
    return h > 0 ? h : 14.0f;
}

}  // namespace

bool uiPrintText(const UiPrint& p, const std::wstring& title, const std::wstring& heading, const std::wstring& face, int points, int tabWidth,
                 const std::wstring& text, std::wstring* err) {
    auto fail = [&](const wchar_t* what, HRESULT hr) {
        if (err) *err = std::wstring(what) + L" (" + hexOf(hr) + L")";
        return false;
    };
    if (p.printer.empty()) return fail(L"No printer was chosen", E_INVALIDARG);
    const HRESULT co = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
    const bool coOurs = SUCCEEDED(co);
    bool ok = false;
    ID3D11Device* d3d = nullptr;
    IDXGIDevice* dxgi = nullptr;
    ID2D1Factory1* d2f = nullptr;
    ID2D1Device* d2dev = nullptr;
    ID2D1DeviceContext* dc = nullptr;
    IWICImagingFactory* wic = nullptr;
    IPrintDocumentPackageTargetFactory* tf = nullptr;
    IPrintDocumentPackageTarget* target = nullptr;
    ID2D1PrintControl* pc = nullptr;
    IDWriteFactory* dw = nullptr;
    IDWriteTextFormat* body = nullptr;
    IDWriteTextFormat* noteFmt = nullptr;
    IDWriteTextFormat* noteMid = nullptr;
    ID2D1SolidColorBrush* ink = nullptr;
    ID2D1SolidColorBrush* grey = nullptr;
    IStream* ticket = nullptr;
    HRESULT hr = S_OK;
    do {
        float pageW = 0, pageH = 0;
        printerSetup(p, pageW, pageH, &ticket);
        // A device of its own for printing (hardware, or software where there is none).
        const D3D_DRIVER_TYPE kinds[] = {D3D_DRIVER_TYPE_HARDWARE, D3D_DRIVER_TYPE_WARP};
        for (D3D_DRIVER_TYPE k : kinds) {
            hr = D3D11CreateDevice(nullptr, k, nullptr, D3D11_CREATE_DEVICE_BGRA_SUPPORT, nullptr, 0, D3D11_SDK_VERSION, &d3d, nullptr, nullptr);
            if (SUCCEEDED(hr)) break;
        }
        if (FAILED(hr)) {
            fail(L"Direct3D could not be started", hr);
            break;
        }
        if (FAILED(hr = d3d->QueryInterface(__uuidof(IDXGIDevice), (void**)&dxgi))) {
            fail(L"Direct3D could not be started", hr);
            break;
        }
        D2D1_FACTORY_OPTIONS fo = {};
        if (FAILED(hr = D2D1CreateFactory(D2D1_FACTORY_TYPE_SINGLE_THREADED, __uuidof(ID2D1Factory1), &fo, (void**)&d2f)) ||
            FAILED(hr = d2f->CreateDevice(dxgi, &d2dev)) || FAILED(hr = d2dev->CreateDeviceContext(D2D1_DEVICE_CONTEXT_OPTIONS_NONE, &dc))) {
            fail(L"Direct2D could not be started", hr);
            break;
        }
        if (FAILED(hr = CoCreateInstance(CLSID_WICImagingFactory, nullptr, CLSCTX_INPROC_SERVER, __uuidof(IWICImagingFactory), (void**)&wic))) {
            fail(L"The imaging component could not be started", hr);
            break;
        }
        if (FAILED(hr = CoCreateInstance(__uuidof(PrintDocumentPackageTargetFactory), nullptr, CLSCTX_INPROC_SERVER,
                                         __uuidof(IPrintDocumentPackageTargetFactory), (void**)&tf)) ||
            FAILED(hr = tf->CreateDocumentPackageTargetForPrintJob(p.printer.c_str(), title.c_str(), nullptr, ticket, &target))) {
            fail(L"The printer did not take the job", hr);
            break;
        }
        D2D1_PRINT_CONTROL_PROPERTIES props = {D2D1_PRINT_FONT_SUBSET_MODE_DEFAULT, 150.0f, D2D1_COLOR_SPACE_SRGB};
        if (FAILED(hr = d2dev->CreatePrintControl(wic, target, &props, &pc))) {
            fail(L"The pages could not be made", hr);
            break;
        }
        if (FAILED(hr = DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED, __uuidof(IDWriteFactory), (IUnknown**)&dw))) {
            fail(L"DirectWrite could not be started", hr);
            break;
        }
        const float em = (float)std::max(4, points) * 96.0f / 72.0f;
        if (FAILED(hr = dw->CreateTextFormat(face.empty() ? L"Consolas" : face.c_str(), nullptr, DWRITE_FONT_WEIGHT_NORMAL, DWRITE_FONT_STYLE_NORMAL,
                                             DWRITE_FONT_STRETCH_NORMAL, em, L"", &body)) ||
            FAILED(hr = dw->CreateTextFormat(L"Segoe UI", nullptr, DWRITE_FONT_WEIGHT_NORMAL, DWRITE_FONT_STYLE_NORMAL, DWRITE_FONT_STRETCH_NORMAL,
                                             8.5f * 96.0f / 72.0f, L"", &noteFmt)) ||
            FAILED(hr = dw->CreateTextFormat(L"Segoe UI", nullptr, DWRITE_FONT_WEIGHT_NORMAL, DWRITE_FONT_STYLE_NORMAL, DWRITE_FONT_STRETCH_NORMAL,
                                             8.5f * 96.0f / 72.0f, L"", &noteMid))) {
            fail(L"The font could not be used", hr);
            break;
        }
        body->SetWordWrapping(DWRITE_WORD_WRAPPING_NO_WRAP);
        noteFmt->SetWordWrapping(DWRITE_WORD_WRAPPING_NO_WRAP);
        noteMid->SetWordWrapping(DWRITE_WORD_WRAPPING_NO_WRAP);
        noteMid->SetTextAlignment(DWRITE_TEXT_ALIGNMENT_CENTER);
        // An ellipsis where the heading (a long path) does not fit.
        {
            IDWriteInlineObject* dots = nullptr;
            if (SUCCEEDED(dw->CreateEllipsisTrimmingSign(noteFmt, &dots)) && dots) {
                DWRITE_TRIMMING tr = {DWRITE_TRIMMING_GRANULARITY_CHARACTER, 0, 0};
                noteFmt->SetTrimming(&tr, dots);
                dots->Release();
            }
        }
        if (FAILED(hr = dc->CreateSolidColorBrush(D2D1_COLOR_F{0, 0, 0, 1}, &ink)) ||
            FAILED(hr = dc->CreateSolidColorBrush(D2D1_COLOR_F{0.45f, 0.45f, 0.45f, 1}, &grey))) {
            fail(L"The pages could not be made", hr);
            break;
        }
        // The page: margins of 15 mm, a heading and a rule at the top, the page's number at the bottom.
        const float margin = 15.0f / 25.4f * 96.0f;
        const float noteH = lineHeight(dw, noteFmt), bodyH = lineHeight(dw, body);
        const float left = margin, right = pageW - margin, top = margin, bottom = pageH - margin;
        const float bodyTop = top + noteH + 10.0f, bodyBottom = bottom - noteH - 8.0f;
        const float cell = layoutWidth(dw, body, L"0000000000") / 10.0f;
        const int cols = std::max(8, (int)((right - left) / std::max(1.0f, cell)));
        const int rows = std::max(1, (int)((bodyBottom - bodyTop) / bodyH));
        const std::vector<std::wstring> lines = pageLines(text, cols, tabWidth);
        const int pages = std::max(1, (int)((lines.size() + (size_t)rows - 1) / (size_t)rows));
        // With a print ticket the printer makes the copies; without, the pages are sent as often.
        const int sets = ticket ? 1 : std::clamp(p.copies, 1, 999);
        for (int copy = 0; copy < sets && SUCCEEDED(hr); copy++)
            for (int page = 0; page < pages && SUCCEEDED(hr); page++) {
                ID2D1CommandList* cl = nullptr;
                if (FAILED(hr = dc->CreateCommandList(&cl))) break;
                dc->SetTarget(cl);
                dc->BeginDraw();
                dc->SetTextAntialiasMode(D2D1_TEXT_ANTIALIAS_MODE_GRAYSCALE);
                const D2D1_RECT_F head = {left, top, right, top + noteH};
                dc->DrawText(heading.c_str(), (UINT32)heading.size(), noteFmt, head, grey, D2D1_DRAW_TEXT_OPTIONS_CLIP);
                dc->DrawLine(D2D1_POINT_2F{left, top + noteH + 4.0f}, D2D1_POINT_2F{right, top + noteH + 4.0f}, grey, 0.75f);
                for (int r = 0; r < rows; r++) {
                    const size_t i = (size_t)page * (size_t)rows + (size_t)r;
                    if (i >= lines.size()) break;
                    if (lines[i].empty()) continue;
                    const float y = bodyTop + (float)r * bodyH;
                    const D2D1_RECT_F at = {left, y, right + cell, y + bodyH};
                    dc->DrawText(lines[i].c_str(), (UINT32)lines[i].size(), body, at, ink, D2D1_DRAW_TEXT_OPTIONS_NONE);
                }
                const std::wstring num = std::to_wstring(page + 1) + L" / " + std::to_wstring(pages);
                const D2D1_RECT_F foot = {left, bottom - noteH, right, bottom};
                dc->DrawText(num.c_str(), (UINT32)num.size(), noteMid, foot, grey, D2D1_DRAW_TEXT_OPTIONS_NONE);
                hr = dc->EndDraw();
                if (SUCCEEDED(hr)) hr = cl->Close();
                dc->SetTarget(nullptr);
                if (SUCCEEDED(hr)) hr = pc->AddPage(cl, D2D1_SIZE_F{pageW, pageH}, nullptr, nullptr, nullptr);
                cl->Release();
            }
        if (FAILED(hr)) {
            fail(L"The pages could not be printed", hr);
            break;
        }
        if (FAILED(hr = pc->Close())) {
            fail(L"The printer did not take the job", hr);
            break;
        }
        ok = true;
    } while (false);
    drop(grey);
    drop(ink);
    drop(noteMid);
    drop(noteFmt);
    drop(body);
    drop(dw);
    drop(pc);
    drop(target);
    drop(tf);
    drop(wic);
    drop(dc);
    drop(d2dev);
    drop(d2f);
    drop(dxgi);
    drop(d3d);
    drop(ticket);
    if (coOurs) CoUninitialize();
    return ok;
}
