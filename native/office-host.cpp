// docpane-mcp: Native Windows host for embedding locally installed desktop document editors
// (.docx, .doc, .xlsx, .pptx) alongside an MCP App pane using documented Win32 & COM APIs.
//
// Architecture note (deadlock-free):
// The host frame is an OWNED top-level borderless popup (`GWLP_HWNDPARENT = hostHwnd`),
// NEVER cross-process `SetParent(frame, hostHwnd)` and NEVER synchronous UIA on the UI thread.
// Owned windows keep an independent Win32 input queue (so the host IDE can never deadlock),
// automatically track Z-order above the owner IDE (and behind unrelated apps), and follow
// owner window moves via an out-of-context `EVENT_OBJECT_LOCATIONCHANGE` hook.
//
// License: Apache-2.0
#define UNICODE
#define _UNICODE
#define NOMINMAX
#include <windows.h>
#include <ole2.h>
#include <oleacc.h>
#include <tlhelp32.h>
#include <docobj.h>
#include <wincodec.h>
#include <uiautomation.h>
#include <commdlg.h>

#include <algorithm>
#include <atomic>
#include <cctype>
#include <cmath>
#include <deque>
#include <fstream>
#include <map>
#include <memory>
#include <mutex>
#include <sstream>
#include <stdexcept>
#include <string>
#include <thread>
#include <vector>

// Zero-ATL lightweight COM smart pointers & VARIANT RAII wrapper (builds with plain MSVC + Windows SDK).
template <typename T>
class CComPtr {
    T* p = nullptr;
public:
    CComPtr() = default;
    CComPtr(T* ptr) : p(ptr) { if (p) p->AddRef(); }
    CComPtr(const CComPtr& o) : p(o.p) { if (p) p->AddRef(); }
    CComPtr(CComPtr&& o) noexcept : p(o.p) { o.p = nullptr; }
    ~CComPtr() { Release(); }
    CComPtr& operator=(T* ptr) {
        if (p != ptr) { if (ptr) ptr->AddRef(); Release(); p = ptr; }
        return *this;
    }
    CComPtr& operator=(const CComPtr& o) { return (*this = o.p); }
    CComPtr& operator=(CComPtr&& o) noexcept {
        if (this != std::addressof(o)) { Release(); p = o.p; o.p = nullptr; }
        return *this;
    }
    void Release() { if (p) { p->Release(); p = nullptr; } }
    operator T*() const { return p; }
    T* operator->() const { return p; }
    T** operator&() { Release(); return &p; }
    explicit operator bool() const { return p != nullptr; }
};

template <typename T>
class CComQIPtr : public CComPtr<T> {
public:
    explicit CComQIPtr(IUnknown* unk) {
        if (unk) {
            T* out = nullptr;
            if (SUCCEEDED(unk->QueryInterface(__uuidof(T), reinterpret_cast<void**>(&out)))) {
                CComPtr<T>::operator=(out);
                if (out) out->Release();
            }
        }
    }
};

struct CComVariant : VARIANT {
    CComVariant() { VariantInit(this); }
    ~CComVariant() { VariantClear(this); }
    CComVariant(const CComVariant& o) { VariantInit(this); VariantCopy(this, const_cast<VARIANT*>(static_cast<const VARIANT*>(&o))); }
    CComVariant& operator=(const CComVariant& o) {
        if (this != &o) { VariantClear(this); VariantCopy(this, const_cast<VARIANT*>(static_cast<const VARIANT*>(&o))); }
        return *this;
    }
    CComVariant(CComVariant&& o) noexcept { *static_cast<VARIANT*>(this) = *static_cast<VARIANT*>(&o); VariantInit(&o); }
    CComVariant& operator=(CComVariant&& o) noexcept {
        if (this != &o) { VariantClear(this); *static_cast<VARIANT*>(this) = *static_cast<VARIANT*>(&o); VariantInit(&o); }
        return *this;
    }
    explicit CComVariant(const wchar_t* s) { VariantInit(this); vt = VT_BSTR; bstrVal = SysAllocString(s ? s : L""); }
    explicit CComVariant(bool b) { VariantInit(this); vt = VT_BOOL; boolVal = b ? VARIANT_TRUE : VARIANT_FALSE; }
    explicit CComVariant(int v) { VariantInit(this); vt = VT_I4; lVal = v; }
    explicit CComVariant(long v) { VariantInit(this); vt = VT_I4; lVal = v; }
    explicit CComVariant(float v) { VariantInit(this); vt = VT_R4; fltVal = v; }
    explicit CComVariant(IDispatch* d) { VariantInit(this); vt = VT_DISPATCH; pdispVal = d; if (d) d->AddRef(); }
    CComVariant(SCODE sc, VARTYPE type) { VariantInit(this); vt = type; scode = sc; }
    void Clear() { VariantClear(this); }
    HRESULT ChangeType(VARTYPE target) { return VariantChangeType(this, this, 0, target); }
};

// Global state

enum class OfficeKind { Word, Excel, PowerPoint };
enum class HostMode { Hidden, Docked, Popout };

static OfficeKind kind = OfficeKind::Word;
static HostMode hostMode = HostMode::Hidden;
static int saveFormat = 16;

static HWND frame = nullptr;
static HWND agentOverlayWnd = nullptr;
static HWND agentStopPillWnd = nullptr;
static HWND ownerHostWindow = nullptr;
static DWORD ownerHostPid = 0;
static HWND documentWindow = nullptr;
static HWND officeRoot = nullptr;

// Live Agent Control Overlay state (Antigravity Browser-style: blue glow border + blue vector cursor + dark pill + floating red Stop pill)
static bool agentOverlayActive = false;
static std::wstring agentOverlayLabel;
static int agentCursorX = -1; // relative to officeRoot window
static int agentCursorY = -1;
static int agentRippleRadius = 0; // 0 = no ripple, >0 = expanding click ring
static int agentRippleAlpha = 0;
static bool stopPillHover = false;
static bool stopPillPressed = false;
static int stopPillWinW = 0;
static int stopPillWinH = 0;

// Docked geometry anchored to ownerHostWindow (supports smooth splitter resize without drifting left!).
static int dockedLeftInset = 0;
static int dockedRightInset = 0;
static int dockedIframeTopInset = 0;
static int dockedIframeBottomInset = 0;
static int dockedTopInIframe = 0;
static int dockedBottomInIframe = 0;
static int dockedWidth = 900;
static int dockedHeight = 700;
static double dockedCalibrationDpr = 0.0;
static double dockedBaseLeftCss = 0.0;
static double dockedBaseRightCss = 0.0;
static double dockedBaseTopCss = 0.0;
static double dockedBaseBottomCss = 0.0;
static bool hasBaseCssInsets = false;
static bool anchorRight = true;
static bool hasDockedGeometry = false;
static RECT lastDockedScreenRect = { 0, 0, 0, 0 };

// Original native Win32 window styles captured before applyBorderlessDockedStyle()
// so Popout restores the exact native Office 365 frame + Ribbon layout cleanly.
static LONG_PTR origOfficeStyle = 0;
static LONG_PTR origOfficeExStyle = 0;
static bool hasOrigOfficeStyle = false;

static void captureOriginalOfficeStyle(HWND hwnd) {
    if (!hwnd || !IsWindow(hwnd) || hasOrigOfficeStyle) return;
    LONG_PTR s = GetWindowLongPtrW(hwnd, GWL_STYLE);
    LONG_PTR ex = GetWindowLongPtrW(hwnd, GWL_EXSTYLE);
    origOfficeStyle = (s & ~(WS_CHILD | WS_POPUP | WS_MINIMIZE | WS_MAXIMIZE | WS_VISIBLE)) |
        WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN | WS_CLIPSIBLINGS;
    origOfficeExStyle = (ex & ~(WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE | WS_EX_LAYERED)) | WS_EX_APPWINDOW;
    hasOrigOfficeStyle = true;
}

// Background MTA modal dialog watcher (hides docked Office while IDE shows HTML modals like "Delete dialog")
static std::atomic<bool> ownerHasModalDialog{ false };
static std::atomic<bool> modalWatcherRunning{ false };
static std::atomic<bool> modalWatchEnabled{ false };
static std::atomic<HWND> modalWatchOwner{ nullptr };
static std::mutex modalRectMutex;
static RECT modalWatchOfficeRect = { 0, 0, 0, 0 };
static std::thread modalWatcherThread;

static DWORD officePid = 0;
static HANDLE officeProcess = nullptr;
static HANDLE officeJob = nullptr;
static HWINEVENTHOOK wordFileHook = nullptr;
static HWINEVENTHOOK ownerMoveHook = nullptr;
static HWINEVENTHOOK startupCloakHook = nullptr;
static std::atomic<bool> startupCloaking{ false };
static std::atomic<bool> bootstrapOffscreen{ false };
static std::atomic<DWORD> cloakTargetPid{ 0 };
static std::atomic<bool> cloakThreadActive{ false };
static std::thread cloakThread;

static void startCloakGuard(DWORD pid, bool offscreen) {
    cloakTargetPid.store(pid);
    bootstrapOffscreen.store(offscreen);
    startupCloaking.store(true);
    if (cloakThreadActive.exchange(true)) return;
    cloakThread = std::thread([]() {
        while (cloakThreadActive.load()) {
            const DWORD pid = cloakTargetPid.load();
            const bool off = bootstrapOffscreen.load();
            if (pid && startupCloaking.load()) {
                struct Ctx { DWORD pid; bool off; };
                Ctx ctx{ pid, off };
                EnumWindows([](HWND h, LPARAM lp) -> BOOL {
                    auto* c = reinterpret_cast<Ctx*>(lp);
                    DWORD p = 0;
                    GetWindowThreadProcessId(h, &p);
                    if (p != c->pid) return TRUE;
                    if (c->off) {
                        LONG_PTR ex = GetWindowLongPtrW(h, GWL_EXSTYLE);
                        if (!(ex & WS_EX_LAYERED) || !(ex & WS_EX_TOOLWINDOW) || (ex & WS_EX_APPWINDOW)) {
                            SetWindowLongPtrW(h, GWL_EXSTYLE, (ex & ~WS_EX_APPWINDOW) | WS_EX_TOOLWINDOW | WS_EX_LAYERED);
                        }
                        SetLayeredWindowAttributes(h, 0, 0, LWA_ALPHA);
                        // Disposable bootstrap window never needs a Ribbon: zero-pixel region + async hide guarantees
                        // 0 visible pixels even during the 100ms window when Word 365 strips WS_EX_LAYERED!
                        SetWindowRgn(h, CreateRectRgn(0, 0, 0, 0), FALSE);
                        SetWindowPos(h, HWND_BOTTOM, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS);
                    } else {
                        // CRITICAL for Word/Office 365: NEVER leave WS_EX_TOOLWINDOW before Application.Visible=true
                        // (Word refuses to mount MsoDockTop / Ribbon on a tool window and leaves docTop=31 forever!).
                        // Only cloak main frame windows (OpusApp / XLMAIN / PPTFrameClass) with pure WS_EX_LAYERED alpha=0.
                        wchar_t cls[64] = {};
                        GetClassNameW(h, cls, 64);
                        if (_wcsicmp(cls, L"OpusApp") != 0 && _wcsicmp(cls, L"XLMAIN") != 0 && _wcsicmp(cls, L"PPTFrameClass") != 0) {
                            return TRUE;
                        }
                        LONG_PTR ex = GetWindowLongPtrW(h, GWL_EXSTYLE);
                        if ((ex & WS_EX_TOOLWINDOW) || !(ex & WS_EX_LAYERED)) {
                            SetWindowLongPtrW(h, GWL_EXSTYLE, ((ex & ~WS_EX_TOOLWINDOW) | WS_EX_APPWINDOW | WS_EX_LAYERED));
                        }
                        SetLayeredWindowAttributes(h, 0, 0, LWA_ALPHA);
                        SetWindowPos(h, HWND_BOTTOM, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS);
                    }
                    return TRUE;
                }, reinterpret_cast<LPARAM>(&ctx));
            }
            Sleep(2);
        }
    });
}

static void stopCloakGuard() {
    startupCloaking.store(false);
    bootstrapOffscreen.store(false);
    if (cloakThreadActive.exchange(false)) {
        if (cloakThread.joinable()) cloakThread.join();
    }
}
static ULONGLONG lastUiHeartbeatTick = 0;
static bool hasReceivedHeartbeat = false;
static const ULONGLONG UI_HEARTBEAT_HIDE_MS = 1800;

static void setWindowCloak(HWND hwnd, bool cloak) {
    if (!hwnd || !IsWindow(hwnd)) return;
    // Cross-process WS_EX_LAYERED alpha=0 keeps the window 100% invisible (0ms flash) while
    // Office lays out its full Ribbon on-screen; removing WS_EX_LAYERED restores full GPU rendering.
    LONG_PTR ex = GetWindowLongPtrW(hwnd, GWL_EXSTYLE);
    if (cloak) {
        if (!(ex & WS_EX_LAYERED)) SetWindowLongPtrW(hwnd, GWL_EXSTYLE, ex | WS_EX_LAYERED);
        SetLayeredWindowAttributes(hwnd, 0, 0, LWA_ALPHA);
    } else if (ex & WS_EX_LAYERED) {
        SetLayeredWindowAttributes(hwnd, 0, 255, LWA_ALPHA);
        SetWindowLongPtrW(hwnd, GWL_EXSTYLE, ex & ~WS_EX_LAYERED);
    }
}

static std::wstring sessionRoot;
static std::wstring filesRoot;
static std::wstring hostExeName; // empty = auto-detect any MCP Apps host window (Antigravity, Claude Desktop, VS Code, Cursor, etc.)
static std::wstring activeInput;

static CComPtr<IDispatch> application;
static CComPtr<IDispatch> document;
static CComPtr<IDispatch> bootstrapDocument;
static CComPtr<IConnectionPoint> connection;
static DWORD connectionCookie = 0;

static bool closing = false;
static bool internalSave = false;
static bool frozen = false;
static bool lastDirty = false;
static bool showRequested = false;
static bool executingCommand = false;
static bool pendingClose = false;
static bool pendingSave = false;
static bool pendingSaveAs = false;
static DWORD lastPollTick = 0;

static std::deque<std::string*> pendingCommands;
static std::mutex outputMutex;
static std::ofstream logFile;

static const UINT CommandMessage = WM_APP + 10;
static const UINT SaveMessage = WM_APP + 11;
static const UINT RecoveryMessage = WM_APP + 12;
static const UINT CloseMessage = WM_APP + 13;
static const UINT WordFileMessage = WM_APP + 14;
static const UINT OwnerMovedMessage = WM_APP + 15;
static const UINT ModalStateMessage = WM_APP + 16;

// Kind helpers

static const wchar_t* executableName() {
    switch (kind) {
        case OfficeKind::Word: return L"WINWORD.EXE";
        case OfficeKind::Excel: return L"EXCEL.EXE";
        case OfficeKind::PowerPoint: return L"POWERPNT.EXE";
    }
    throw std::runtime_error("Unknown editor kind");
}

static const wchar_t* collectionName() {
    switch (kind) {
        case OfficeKind::Word: return L"Documents";
        case OfficeKind::Excel: return L"Workbooks";
        case OfficeKind::PowerPoint: return L"Presentations";
    }
    throw std::runtime_error("Unknown editor kind");
}

static const wchar_t* modelClass() {
    switch (kind) {
        case OfficeKind::Word: return L"_WwG";
        case OfficeKind::Excel: return L"EXCEL7";
        case OfficeKind::PowerPoint: return L"paneClassDC";
    }
    throw std::runtime_error("Unknown editor kind");
}

static const wchar_t* topClass() {
    switch (kind) {
        case OfficeKind::Word: return L"OpusApp";
        case OfficeKind::Excel: return L"XLMAIN";
        case OfficeKind::PowerPoint: return L"PPTFrameClass";
    }
    throw std::runtime_error("Unknown editor kind");
}

static const wchar_t* expectedExtension() {
    switch (saveFormat) {
        case 0: return L".doc";
        case 16: return L".docx";
        case 51: return L".xlsx";
        case 24: return L".pptx";
    }
    throw std::runtime_error("Unknown document format");
}

// String, JSON & Win32 helpers

static std::string utf8(const std::wstring& text) {
    if (text.empty()) return {};
    int n = WideCharToMultiByte(CP_UTF8, 0, text.data(), (int)text.size(), nullptr, 0, nullptr, nullptr);
    std::string out(n, 0);
    WideCharToMultiByte(CP_UTF8, 0, text.data(), (int)text.size(), out.data(), n, nullptr, nullptr);
    return out;
}

static std::string quote(const std::string& text) {
    std::string out = "\"";
    const char hexChars[] = "0123456789abcdef";
    for (unsigned char c : text) {
        if (c == '\\' || c == '\"') {
            out += '\\';
            out += (char)c;
        } else if (c == '\n') {
            out += "\\n";
        } else if (c == '\r') {
            out += "\\r";
        } else if (c == '\t') {
            out += "\\t";
        } else if (c < 32) {
            out += "\\u00";
            out += hexChars[c >> 4];
            out += hexChars[c & 15];
        } else {
            out += (char)c;
        }
    }
    return out + '\"';
}

static void emit(const std::string& json) {
    std::lock_guard<std::mutex> guard(outputMutex);
    std::string line = json + "\n";
    DWORD written = 0;
    WriteFile(GetStdHandle(STD_OUTPUT_HANDLE), line.data(), (DWORD)line.size(), &written, nullptr);
    if (logFile) {
        logFile << line;
        logFile.flush();
    }
}

static void emitEvent(const std::string& name, const std::string& details = "") {
    emit("{\"event\":" + quote(name) + (details.empty() ? "" : "," + details) + "}");
}

static void checkHr(HRESULT hr, const char* text) {
    if (FAILED(hr)) {
        std::ostringstream out;
        out << text << " (0x" << std::hex << (unsigned long)hr << ")";
        throw std::runtime_error(out.str());
    }
}

static void pump(DWORD duration) {
    ULONGLONG until = GetTickCount64() + duration;
    MSG m;
    while (GetTickCount64() < until) {
        while (PeekMessageW(&m, nullptr, 0, 0, PM_REMOVE)) {
            if (m.message == WM_QUIT) return;
            TranslateMessage(&m);
            DispatchMessageW(&m);
        }
        Sleep(10);
    }
}

static bool isComBusy(HRESULT hr) {
    return hr == RPC_E_CALL_REJECTED || hr == RPC_E_SERVERCALL_RETRYLATER;
}

static CComVariant callCom(IDispatch* d, const wchar_t* name, WORD flags, std::vector<CComVariant> args = {}) {
    if (!d) throw std::runtime_error("Document is not open");
    // Per Microsoft KB 320369, pass en-US LCID (1033) for Excel COM so standard English formulas
    // (=SUM, =IF) and number formats work reliably on non-English Windows locales (ru-RU, de-DE, etc.).
    const LCID lcid = (kind == OfficeKind::Excel)
        ? MAKELCID(MAKELANGID(LANG_ENGLISH, SUBLANG_ENGLISH_US), SORT_DEFAULT)
        : LOCALE_USER_DEFAULT;
    DISPID id = DISPID_UNKNOWN;
    LPOLESTR text = const_cast<LPOLESTR>(name);
    const auto deadline = GetTickCount64() + 5000;
    HRESULT lookup = d->GetIDsOfNames(IID_NULL, &text, 1, lcid, &id);
    while (isComBusy(lookup) && GetTickCount64() < deadline) {
        pump(100);
        lookup = d->GetIDsOfNames(IID_NULL, &text, 1, lcid, &id);
    }
    checkHr(lookup, (utf8(name) + " method lookup").c_str());

    std::vector<VARIANT> reverse;
    for (auto it = args.rbegin(); it != args.rend(); ++it) reverse.push_back(*it);
    DISPID put = DISPID_PROPERTYPUT;
    DISPPARAMS params = {
        reverse.empty() ? nullptr : reverse.data(),
        (flags & DISPATCH_PROPERTYPUT) ? &put : nullptr,
        (UINT)reverse.size(),
        (flags & DISPATCH_PROPERTYPUT) ? 1U : 0U
    };
    CComVariant result;
    EXCEPINFO exception = {};
    UINT bad = 0;
    auto freeExcep = [](EXCEPINFO& ex) {
        if (ex.bstrDescription) SysFreeString(ex.bstrDescription);
        if (ex.bstrSource) SysFreeString(ex.bstrSource);
        if (ex.bstrHelpFile) SysFreeString(ex.bstrHelpFile);
        ex = {};
    };
    HRESULT hr = d->Invoke(id, IID_NULL, lcid, flags, &params, &result, &exception, &bad);
    while (isComBusy(hr) && GetTickCount64() < deadline) {
        pump(100);
        result.Clear();
        freeExcep(exception);
        hr = d->Invoke(id, IID_NULL, lcid, flags, &params, &result, &exception, &bad);
    }
    std::string detail;
    if (hr == DISP_E_EXCEPTION && exception.pfnDeferredFillIn) exception.pfnDeferredFillIn(&exception);
    if (exception.bstrDescription) {
        detail = utf8(exception.bstrDescription);
    }
    SCODE exScode = exception.scode;
    freeExcep(exception);
    if (FAILED(hr)) {
        std::ostringstream out;
        out << utf8(name) << " argument " << bad << " (0x" << std::hex << (unsigned long)hr;
        if (exScode) out << ", COM 0x" << static_cast<unsigned long>(exScode);
        out << ")";
        if (!detail.empty()) out << ": " << detail;
        throw std::runtime_error(out.str());
    }
    return result;
}

static CComPtr<IDispatch> toDispatch(const CComVariant& v) {
    CComPtr<IDispatch> d;
    if (v.vt == VT_DISPATCH) d = v.pdispVal;
    else if (v.vt == VT_UNKNOWN && v.punkVal) v.punkVal->QueryInterface(IID_PPV_ARGS(&d));
    if (!d) throw std::runtime_error("Missing COM object");
    return d;
}

static long toLong(const CComVariant& value) {
    CComVariant v(value);
    checkHr(v.ChangeType(VT_I4), "Number conversion");
    return v.lVal;
}

static bool toBool(const CComVariant& value) {
    CComVariant v(value);
    checkHr(v.ChangeType(VT_BOOL), "Boolean conversion");
    return v.boolVal != VARIANT_FALSE;
}

static std::wstring toWString(const CComVariant& value) {
    if (value.vt == VT_BSTR && value.bstrVal) {
        return std::wstring(value.bstrVal, SysStringLen(value.bstrVal));
    }
    CComVariant v(value);
    if (SUCCEEDED(v.ChangeType(VT_BSTR)) && v.bstrVal) {
        return std::wstring(v.bstrVal, SysStringLen(v.bstrVal));
    }
    return L"";
}

static bool sameObject(IDispatch* a, IDispatch* b) {
    if (!a || !b) return false;
    CComPtr<IUnknown> aa, bb;
    a->QueryInterface(IID_PPV_ARGS(&aa));
    b->QueryInterface(IID_PPV_ARGS(&bb));
    return aa == bb;
}

static std::wstring getEnvOptional(const wchar_t* key) {
    wchar_t value[32768];
    DWORD n = GetEnvironmentVariableW(key, value, 32768);
    if (!n || n >= 32768) return L"";
    return std::wstring(value, n);
}

static std::wstring unhex(const std::string& value) {
    if (value.size() % 4 || value.size() > 2000000) throw std::runtime_error("Invalid UTF-16 hex string");
    std::wstring out;
    out.reserve(value.size() / 4);
    auto nibble = [](char c) -> unsigned {
        if (c >= '0' && c <= '9') return (unsigned)(c - '0');
        if (c >= 'a' && c <= 'f') return (unsigned)(c - 'a' + 10);
        if (c >= 'A' && c <= 'F') return (unsigned)(c - 'A' + 10);
        throw std::runtime_error("Invalid hex character");
    };
    for (size_t i = 0; i < value.size(); i += 4) {
        wchar_t c = (wchar_t)(
            (nibble(value[i]) << 4) |
            nibble(value[i + 1]) |
            (nibble(value[i + 2]) << 12) |
            (nibble(value[i + 3]) << 8)
        );
        if (!c) throw std::runtime_error("NUL in UTF-16 payload");
        out += c;
    }
    return out;
}

static std::wstring canonicalPath(const std::wstring& raw) {
    wchar_t buf[32768];
    DWORD n = GetFullPathNameW(raw.c_str(), 32768, buf, nullptr);
    if (!n || n >= 32768) throw std::runtime_error("Invalid path");
    return std::wstring(buf, n);
}

static bool startsWithInsensitive(const std::wstring& text, const std::wstring& prefix) {
    if (text.size() < prefix.size()) return false;
    return _wcsnicmp(text.c_str(), prefix.c_str(), prefix.size()) == 0;
}

static std::wstring scopedPath(const std::string& hexPath) {
    auto p = canonicalPath(unhex(hexPath));
    if (!startsWithInsensitive(p, filesRoot + L"\\") ||
        p.find(L"..") != std::wstring::npos ||
        p.find(L':', 3) != std::wstring::npos) {
        throw std::runtime_error("Path outside the editor session root");
    }
    return p;
}

static std::vector<std::string> splitTabs(const std::string& text) {
    std::vector<std::string> values;
    size_t start = 0;
    for (size_t i = 0; i <= text.size(); ++i) {
        if (i == text.size() || text[i] == '\t') {
            values.push_back(text.substr(start, i - start));
            start = i + 1;
        }
    }
    return values;
}

static long long parseSignedInt(const std::string& s) {
    if (s.empty() || s.size() > 20) throw std::runtime_error("Invalid integer");
    size_t idx = 0;
    long long v = std::stoll(s, &idx, 10);
    if (idx != s.size()) throw std::runtime_error("Invalid integer");
    return v;
}

static unsigned long long parseUnsignedInt(const std::string& s) {
    if (s.empty() || s.size() > 20 || s.find_first_not_of("0123456789") != std::string::npos) {
        throw std::runtime_error("Invalid unsigned integer");
    }
    return std::stoull(s);
}

// Dynamic desktop editor discovery (Registry + fallback)

static std::wstring readRegDefaultString(HKEY rootKey, const std::wstring& subkey) {
    HKEY key = nullptr;
    if (RegOpenKeyExW(rootKey, subkey.c_str(), 0, KEY_READ | KEY_WOW64_64KEY, &key) != ERROR_SUCCESS) {
        if (RegOpenKeyExW(rootKey, subkey.c_str(), 0, KEY_READ | KEY_WOW64_32KEY, &key) != ERROR_SUCCESS) {
            return L"";
        }
    }
    wchar_t buf[32768] = {};
    DWORD size = sizeof(buf);
    DWORD type = 0;
    LONG rc = RegQueryValueExW(key, nullptr, nullptr, &type, reinterpret_cast<LPBYTE>(buf), &size);
    RegCloseKey(key);
    if (rc != ERROR_SUCCESS || (type != REG_SZ && type != REG_EXPAND_SZ)) return L"";
    std::wstring val(buf);
    if (type == REG_EXPAND_SZ) {
        wchar_t expanded[32768] = {};
        DWORD n = ExpandEnvironmentStringsW(val.c_str(), expanded, 32768);
        if (n > 0 && n < 32768) val = expanded;
    }
    if (val.size() >= 2 && val.front() == L'"' && val.back() == L'"') {
        val = val.substr(1, val.size() - 2);
    }
    return val;
}

static bool fileExists(const std::wstring& p) {
    if (p.empty()) return false;
    DWORD attr = GetFileAttributesW(p.c_str());
    return attr != INVALID_FILE_ATTRIBUTES && !(attr & FILE_ATTRIBUTE_DIRECTORY);
}

static std::wstring resolveOfficeExecutable(const wchar_t* exeName) {
    const std::wstring subkey = std::wstring(L"SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\") + exeName;
    for (HKEY rootKey : { HKEY_LOCAL_MACHINE, HKEY_CURRENT_USER }) {
        auto candidate = readRegDefaultString(rootKey, subkey);
        if (fileExists(candidate)) return candidate;
    }
    const std::vector<std::wstring> roots = {
        L"C:\\Program Files\\Microsoft Office\\root\\Office16\\",
        L"C:\\Program Files (x86)\\Microsoft Office\\root\\Office16\\",
        L"C:\\Program Files\\Microsoft Office\\Office16\\",
        L"C:\\Program Files (x86)\\Microsoft Office\\Office16\\",
        L"C:\\Program Files\\Microsoft Office\\Office15\\",
        L"C:\\Program Files (x86)\\Microsoft Office\\Office15\\",
    };
    for (const auto& dir : roots) {
        auto candidate = dir + exeName;
        if (fileExists(candidate)) return candidate;
    }
    return L"";
}

// Host IDE window discovery (non-blocking, zero UIA)

static std::wstring processBaseName(DWORD pid) {
    HANDLE proc = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, FALSE, pid);
    if (!proc) return L"";
    wchar_t image[32768] = {};
    DWORD len = 32768;
    BOOL ok = QueryFullProcessImageNameW(proc, 0, image, &len);
    CloseHandle(proc);
    if (!ok || !len) return L"";
    std::wstring path(image, len);
    auto slash = path.find_last_of(L"\\/");
    return slash == std::wstring::npos ? path : path.substr(slash + 1);
}

struct HostWindowSearch {
    std::wstring targetExe; // empty = universal auto-detect (works with Antigravity, Claude Desktop, VS Code, Cursor, Windsurf, etc.)
    DWORD selfPid = 0;
    DWORD ignoredOfficePid = 0;
    HWND foreground = nullptr;
    HWND best = nullptr;
    long long bestArea = 0;
    POINT preferPoint = { 0, 0 };
    bool usePoint = false;
};

static bool isShellOrSystemClass(const wchar_t* cls) {
    return _wcsicmp(cls, L"Progman") == 0 ||
        _wcsicmp(cls, L"WorkerW") == 0 ||
        _wcsicmp(cls, L"Shell_TrayWnd") == 0 ||
        _wcsicmp(cls, L"Shell_SecondaryTrayWnd") == 0 ||
        _wcsicmp(cls, L"Windows.UI.Core.CoreWindow") == 0 ||
        _wcsicmp(cls, L"ApplicationFrameWindow") == 0;
}

static BOOL CALLBACK enumHostWindows(HWND hwnd, LPARAM lparam) {
    auto* ctx = reinterpret_cast<HostWindowSearch*>(lparam);
    if (!IsWindowVisible(hwnd) || IsIconic(hwnd)) return TRUE;
    if (GetWindow(hwnd, GW_OWNER) != nullptr) return TRUE; // skip owned popups / overlays
    LONG_PTR ex = GetWindowLongPtrW(hwnd, GWL_EXSTYLE);
    if (ex & WS_EX_TOOLWINDOW) return TRUE;

    DWORD pid = 0;
    GetWindowThreadProcessId(hwnd, &pid);
    if (!pid || pid == ctx->selfPid || (ctx->ignoredOfficePid && pid == ctx->ignoredOfficePid)) return TRUE;

    wchar_t cls[128] = {};
    if (!GetClassNameW(hwnd, cls, 128)) return TRUE;
    if (isShellOrSystemClass(cls)) return TRUE;

    if (!ctx->targetExe.empty()) {
        auto base = processBaseName(pid);
        if (_wcsicmp(base.c_str(), ctx->targetExe.c_str()) != 0) return TRUE;
    }

    RECT r = {};
    if (!GetWindowRect(hwnd, &r)) return TRUE;
    long long w = (long long)r.right - r.left;
    long long h = (long long)r.bottom - r.top;
    if (w < 300 || h < 200) return TRUE;

    // EnumWindows walks in top-to-bottom Z-order, so the first matching top-level window
    // containing the MCP App viewport center point is the exact host IDE / MCP client window!
    if (ctx->usePoint && PtInRect(&r, ctx->preferPoint)) {
        ctx->best = hwnd;
        return FALSE;
    }
    if (hwnd == ctx->foreground) {
        ctx->best = hwnd;
        ctx->bestArea = (1LL << 60);
        return TRUE;
    }
    long long area = w * h;
    if (area > ctx->bestArea) {
        ctx->bestArea = area;
        ctx->best = hwnd;
    }
    return TRUE;
}

static HWND findHostWindow(bool usePoint = false, POINT pt = { 0, 0 }) {
    HostWindowSearch ctx;
    ctx.targetExe = hostExeName;
    ctx.selfPid = GetCurrentProcessId();
    ctx.ignoredOfficePid = officePid;
    ctx.foreground = GetForegroundWindow();
    ctx.usePoint = usePoint;
    ctx.preferPoint = pt;
    EnumWindows(enumHostWindows, reinterpret_cast<LPARAM>(&ctx));
    return ctx.best;
}

static void CALLBACK onOwnerWindowMoved(HWINEVENTHOOK, DWORD eventId, HWND hwnd, LONG object, LONG child, DWORD, DWORD) {
    if (hwnd == ownerHostWindow && object == OBJID_WINDOW && child == CHILDID_SELF &&
        (eventId == EVENT_OBJECT_LOCATIONCHANGE || eventId == EVENT_SYSTEM_MINIMIZESTART || eventId == EVENT_SYSTEM_MINIMIZEEND)) {
        PostMessageW(frame, OwnerMovedMessage, 0, 0);
    }
}

static void unhookOwnerMove() {
    if (ownerMoveHook) {
        UnhookWinEvent(ownerMoveHook);
        ownerMoveHook = nullptr;
    }
    ownerHostPid = 0;
}

static void hookOwnerMove(HWND targetOwner) {
    DWORD pid = 0;
    GetWindowThreadProcessId(targetOwner, &pid);
    if (!pid || pid == ownerHostPid) return;
    unhookOwnerMove();
    ownerHostPid = pid;
    ownerMoveHook = SetWinEventHook(
        EVENT_SYSTEM_MINIMIZESTART,
        EVENT_OBJECT_LOCATIONCHANGE,
        nullptr,
        onOwnerWindowMoved,
        pid,
        0,
        WINEVENT_OUTOFCONTEXT
    );
}

// Direct Owned Borderless Overlay layout & lifecycle (zero SetParent!)
//
// IMPORTANT: Never set WS_CHILD / SetParent on modern Office (Word/Excel/PowerPoint 2016+/365).
// Setting WS_CHILD makes Word think it is an OLE in-place control and hide its entire Ribbon
// (`MsoCommandBarDock`) + status bar, AND couples Win32 input queues across processes.
// Keeping `officeRoot` as a top-level borderless `WS_POPUP` owned by the IDE (`GWLP_HWNDPARENT`)
// preserves 100% of the native Ribbon, status bar, Backstage File menu, dialogs, and typing,
// with zero cross-process input-queue coupling (impossible to deadlock the IDE!).

static bool applyBorderlessDockedStyle(HWND targetOwner) {
    if (!officeRoot || !IsWindow(officeRoot)) return false;
    bool changed = false;
    if (GetAncestor(officeRoot, GA_PARENT) != GetDesktopWindow() && GetParent(officeRoot) != nullptr) {
        SetParent(officeRoot, nullptr);
        changed = true;
    }
    LONG_PTR style = GetWindowLongPtrW(officeRoot, GWL_STYLE);
    LONG_PTR desiredStyle =
        (style & ~(WS_CHILD | WS_CAPTION | WS_THICKFRAME | WS_MINIMIZEBOX | WS_MAXIMIZEBOX | WS_SYSMENU | WS_MAXIMIZE | WS_MINIMIZE)) |
        WS_POPUP | WS_CLIPCHILDREN | WS_CLIPSIBLINGS;
    if (style != desiredStyle) {
        SetWindowLongPtrW(officeRoot, GWL_STYLE, desiredStyle);
        changed = true;
    }
    // WS_EX_TOOLWINDOW avoids a duplicate taskbar button; NEVER set WS_EX_NOACTIVATE (clicks must work!).
    LONG_PTR ex = GetWindowLongPtrW(officeRoot, GWL_EXSTYLE);
    LONG_PTR desiredEx = (ex & ~(WS_EX_APPWINDOW | WS_EX_NOACTIVATE)) | WS_EX_TOOLWINDOW;
    if (ex != desiredEx) {
        SetWindowLongPtrW(officeRoot, GWL_EXSTYLE, desiredEx);
        changed = true;
    }
    if (targetOwner && IsWindow(targetOwner) && ownerHostWindow != targetOwner) {
        SetWindowLongPtrW(officeRoot, GWLP_HWNDPARENT, reinterpret_cast<LONG_PTR>(targetOwner));
        ownerHostWindow = targetOwner;
        hookOwnerMove(targetOwner);
        changed = true;
    }
    return changed;
}

static void hideOfficeOverlay();
static void renderAgentOverlay();
static void renderStopPill();

static void hideAgentOverlay() {
    stopPillHover = false;
    stopPillPressed = false;
    if (agentStopPillWnd && IsWindow(agentStopPillWnd)) {
        ShowWindow(agentStopPillWnd, SW_HIDE);
    }
    if (agentOverlayWnd && IsWindow(agentOverlayWnd)) {
        ShowWindow(agentOverlayWnd, SW_HIDE);
    }
}

// Shared premultiplied BGRA pixel blender for crisp 32-bit layered overlays
static inline void blendPixelBgra(uint32_t* px, int w, int h, int x, int y, uint8_t r, uint8_t g, uint8_t b, uint8_t a) {
    if (x < 0 || y < 0 || x >= w || y >= h || a == 0) return;
    uint32_t& dst = px[(size_t)y * (size_t)w + (size_t)x];
    uint32_t da = (dst >> 24) & 0xFF;
    uint32_t dr = (dst >> 16) & 0xFF;
    uint32_t dg = (dst >> 8) & 0xFF;
    uint32_t db = dst & 0xFF;
    uint32_t sa = a;
    uint32_t sr = (uint32_t)r * sa / 255U;
    uint32_t sg = (uint32_t)g * sa / 255U;
    uint32_t sb = (uint32_t)b * sa / 255U;
    uint32_t inv = 255U - sa;
    uint32_t oa = sa + (da * inv) / 255U;
    uint32_t orr = std::min(255U, sr + (dr * inv) / 255U);
    uint32_t og = std::min(255U, sg + (dg * inv) / 255U);
    uint32_t ob = std::min(255U, sb + (db * inv) / 255U);
    dst = (oa << 24) | (orr << 16) | (og << 8) | ob;
}

static inline double sdRoundedRect(double px, double py, double cx, double cy, double hw, double hh, double r) {
    double qx = std::fabs(px - cx) - (hw - r);
    double qy = std::fabs(py - cy) - (hh - r);
    double ox = std::max(qx, 0.0);
    double oy = std::max(qy, 0.0);
    return std::sqrt(ox * ox + oy * oy) + std::min(std::max(qx, qy), 0.0) - r;
}

static void drawRoundedRectSdf(
    uint32_t* px, int w, int h,
    double x0, double y0, double x1, double y1, double radius,
    uint8_t r, uint8_t g, uint8_t b, uint8_t a,
    double borderPx = 0.0, uint8_t br = 255, uint8_t bg = 255, uint8_t bb = 255, uint8_t ba = 0,
    double shadowBlur = 0.0, double shadowDy = 0.0, uint8_t shadowAlpha = 0
) {
    const double cx = (x0 + x1) * 0.5;
    const double cy = (y0 + y1) * 0.5;
    const double hw = std::max(0.5, (x1 - x0) * 0.5);
    const double hh = std::max(0.5, (y1 - y0) * 0.5);
    const double rad = std::min(radius, std::min(hw, hh));

    const int pad = (int)std::ceil(shadowBlur + std::fabs(shadowDy) + 2.0);
    const int minX = std::max(0, (int)std::floor(x0) - pad);
    const int maxX = std::min(w - 1, (int)std::ceil(x1) + pad);
    const int minY = std::max(0, (int)std::floor(y0) - pad);
    const int maxY = std::min(h - 1, (int)std::ceil(y1) + pad);

    for (int y = minY; y <= maxY; ++y) {
        for (int x = minX; x <= maxX; ++x) {
            const double fx = x + 0.5;
            const double fy = y + 0.5;
            if (shadowAlpha > 0 && shadowBlur > 0.1) {
                double ds = sdRoundedRect(fx, fy - shadowDy, cx, cy, hw, hh, rad);
                if (ds < shadowBlur) {
                    double t = std::clamp(1.0 - std::max(0.0, ds) / shadowBlur, 0.0, 1.0);
                    double sa = (double)shadowAlpha * t * t;
                    if (sa >= 1.0) blendPixelBgra(px, w, h, x, y, 0, 0, 0, (uint8_t)sa);
                }
            }
            double d = sdRoundedRect(fx, fy, cx, cy, hw, hh, rad);
            if (d < 0.75) {
                double cov = std::clamp(0.75 - d, 0.0, 1.0);
                uint8_t fa = (uint8_t)(a * cov);
                if (fa > 0) blendPixelBgra(px, w, h, x, y, r, g, b, fa);
                if (borderPx > 0.0 && ba > 0 && d > -borderPx - 0.75) {
                    double innerCov = std::clamp((d + borderPx + 0.75), 0.0, 1.0);
                    double bCov = cov * innerCov;
                    uint8_t bfa = (uint8_t)(ba * bCov);
                    if (bfa > 0) blendPixelBgra(px, w, h, x, y, br, bg, bb, bfa);
                }
            }
        }
    }
}

// Renders crisp antialiased white text onto a premultiplied 32-bit BGRA buffer without GDI alpha corruption!
static void drawCleanWhiteText(
    HDC screenDC, uint32_t* px, int dstW, int dstH,
    int x, int y, int boxW, int boxH,
    const std::wstring& text, HFONT font, uint8_t alpha = 255
) {
    if (boxW <= 0 || boxH <= 0 || text.empty()) return;
    HDC tmpDC = CreateCompatibleDC(screenDC);
    BITMAPINFO bmi = {};
    bmi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    bmi.bmiHeader.biWidth = boxW;
    bmi.bmiHeader.biHeight = -boxH;
    bmi.bmiHeader.biPlanes = 1;
    bmi.bmiHeader.biBitCount = 32;
    bmi.bmiHeader.biCompression = BI_RGB;
    void* tbits = nullptr;
    HBITMAP tbmp = CreateDIBSection(tmpDC, &bmi, DIB_RGB_COLORS, &tbits, nullptr, 0);
    if (!tbmp || !tbits) {
        DeleteDC(tmpDC);
        return;
    }
    HGDIOBJ oldB = SelectObject(tmpDC, tbmp);
    HGDIOBJ oldF = SelectObject(tmpDC, font);
    auto* tpx = reinterpret_cast<uint32_t*>(tbits);
    std::fill_n(tpx, (size_t)boxW * (size_t)boxH, 0U);
    SetBkMode(tmpDC, TRANSPARENT);
    SetTextColor(tmpDC, RGB(255, 255, 255));
    RECT tr = { 0, 0, boxW, boxH };
    DrawTextW(tmpDC, text.c_str(), (int)text.size(), &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);
    for (int ty = 0; ty < boxH; ++ty) {
        int dy = y + ty;
        if (dy < 0 || dy >= dstH) continue;
        for (int tx = 0; tx < boxW; ++tx) {
            int dx = x + tx;
            if (dx < 0 || dx >= dstW) continue;
            uint32_t c = tpx[(size_t)ty * (size_t)boxW + (size_t)tx];
            uint32_t lum = (((c >> 16) & 0xFF) + ((c >> 8) & 0xFF) + (c & 0xFF)) / 3U;
            if (lum > 0) {
                uint8_t ga = (uint8_t)((lum * alpha) / 255U);
                if (ga > 0) blendPixelBgra(px, dstW, dstH, dx, dy, 255, 255, 255, ga);
            }
        }
    }
    SelectObject(tmpDC, oldF);
    SelectObject(tmpDC, oldB);
    DeleteObject(tbmp);
    DeleteDC(tmpDC);
}

// Antialiased vector blue arrow cursor (tip sits cleanly at (tipX, tipY) like Antigravity's native AI cursor!)
static void drawBlueVectorCursor(uint32_t* px, int w, int h, int tipX, int tipY) {
    struct Pt { double x, y; };
    static const Pt poly[7] = {
        { 0.0,  0.0 },
        { 0.0, 21.0 },
        { 5.4, 16.2 },
        { 9.2, 24.0 },
        { 12.6, 22.3 },
        { 8.8, 14.6 },
        { 15.6, 14.2 }
    };
    auto signedDistPoly = [&](double qx, double qy) -> double {
        double minD2 = 1e18;
        bool inside = false;
        for (int i = 0, j = 6; i < 7; j = i++) {
            double ax = poly[j].x, ay = poly[j].y;
            double bx = poly[i].x, by = poly[i].y;
            if (((ay > qy) != (by > qy)) && (qx < (bx - ax) * (qy - ay) / (by - ay) + ax)) {
                inside = !inside;
            }
            double vx = bx - ax, vy = by - ay;
            double wx = qx - ax, wy = qy - ay;
            double denom = vx * vx + vy * vy;
            double t = denom > 1e-9 ? std::clamp((wx * vx + wy * vy) / denom, 0.0, 1.0) : 0.0;
            double dx = wx - t * vx, dy = wy - t * vy;
            double d2 = dx * dx + dy * dy;
            if (d2 < minD2) minD2 = d2;
        }
        double d = std::sqrt(minD2);
        return inside ? -d : d;
    };

    const int minX = std::max(0, tipX - 6);
    const int maxX = std::min(w - 1, tipX + 24);
    const int minY = std::max(0, tipY - 6);
    const int maxY = std::min(h - 1, tipY + 32);

    for (int y = minY; y <= maxY; ++y) {
        for (int x = minX; x <= maxX; ++x) {
            double lx = (x + 0.5) - tipX;
            double ly = (y + 0.5) - tipY;
            // Soft drop shadow
            double ds = signedDistPoly(lx - 1.2, ly - 2.2);
            if (ds < 4.0) {
                double st = std::clamp(1.0 - std::max(0.0, ds) / 4.0, 0.0, 1.0);
                uint8_t sa = (uint8_t)(72.0 * st * st);
                if (sa > 0) blendPixelBgra(px, w, h, x, y, 0, 0, 0, sa);
            }
            double d = signedDistPoly(lx, ly);
            // White crisp outer stroke (1.7px)
            if (d < 2.2) {
                double wCov = std::clamp(2.2 - d, 0.0, 1.0);
                if (wCov > 0.01) {
                    blendPixelBgra(px, w, h, x, y, 255, 255, 255, (uint8_t)(250.0 * wCov));
                }
            }
            // Vivid blue cursor body (subtle vertical gradient #3B82F6 -> #2563EB)
            if (d < 0.65) {
                double bCov = std::clamp(0.65 - d, 0.0, 1.0);
                double gT = std::clamp(ly / 24.0, 0.0, 1.0);
                uint8_t cr = (uint8_t)(59.0 + (37.0 - 59.0) * gT);
                uint8_t cg = (uint8_t)(130.0 + (99.0 - 130.0) * gT);
                uint8_t cb = (uint8_t)(246.0 + (235.0 - 246.0) * gT);
                blendPixelBgra(px, w, h, x, y, cr, cg, cb, (uint8_t)(255.0 * bCov));
            }
        }
    }
}

static void renderStopPill() {
    if (!agentStopPillWnd || !IsWindow(agentStopPillWnd)) return;
    if (!agentOverlayActive || !officeRoot || !IsWindow(officeRoot) || !IsWindowVisible(officeRoot)) {
        ShowWindow(agentStopPillWnd, SW_HIDE);
        return;
    }
    RECT rc = {};
    if (!GetWindowRect(officeRoot, &rc)) return;
    const int ow = (int)(rc.right - rc.left);
    const int oh = (int)(rc.bottom - rc.top);
    if (ow < 160 || oh < 120) {
        ShowWindow(agentStopPillWnd, SW_HIDE);
        return;
    }

    if (reinterpret_cast<HWND>(GetWindowLongPtrW(agentStopPillWnd, GWLP_HWNDPARENT)) != officeRoot) {
        SetWindowLongPtrW(agentStopPillWnd, GWLP_HWNDPARENT, reinterpret_cast<LONG_PTR>(officeRoot));
    }

    const bool isRu = (PRIMARYLANGID(GetUserDefaultUILanguage()) == LANG_RUSSIAN);
    const std::wstring label = isRu ? L"Остановить" : L"Stop";

    HDC screenDC = GetDC(nullptr);
    HDC memDC = CreateCompatibleDC(screenDC);
    HFONT font = CreateFontW(-13, 0, 0, 0, FW_SEMIBOLD, FALSE, FALSE, FALSE, DEFAULT_CHARSET,
        OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, ANTIALIASED_QUALITY, DEFAULT_PITCH | FF_SWISS, L"Segoe UI");
    HGDIOBJ oldMeasureFont = SelectObject(memDC, font);
    SIZE textSz = {};
    GetTextExtentPoint32W(memDC, label.c_str(), (int)label.size(), &textSz);
    SelectObject(memDC, oldMeasureFont);

    const int iconSz = 9;
    const int gap = 8;
    const int padX = 16;
    const int capW = padX + iconSz + gap + (int)textSz.cx + padX;
    const int capH = 34;
    const int padSide = 10;
    const int padTop = 6;
    const int padBot = 12;
    const int w = capW + padSide * 2;
    const int h = capH + padTop + padBot;
    stopPillWinW = w;
    stopPillWinH = h;

    BITMAPINFO bmi = {};
    bmi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    bmi.bmiHeader.biWidth = w;
    bmi.bmiHeader.biHeight = -h;
    bmi.bmiHeader.biPlanes = 1;
    bmi.bmiHeader.biBitCount = 32;
    bmi.bmiHeader.biCompression = BI_RGB;
    void* bits = nullptr;
    HBITMAP bmp = CreateDIBSection(memDC, &bmi, DIB_RGB_COLORS, &bits, nullptr, 0);
    if (!bmp || !bits) {
        DeleteObject(font);
        DeleteDC(memDC);
        ReleaseDC(nullptr, screenDC);
        return;
    }
    HGDIOBJ oldBmp = SelectObject(memDC, bmp);
    auto* px = reinterpret_cast<uint32_t*>(bits);
    std::fill_n(px, (size_t)w * (size_t)h, 0U);

    // Native Antigravity coral-red rounded pill button (#DC544E -> hover #C9413B -> pressed #B2332D)
    uint8_t br = stopPillPressed ? 178 : (stopPillHover ? 201 : 220);
    uint8_t bg = stopPillPressed ? 51  : (stopPillHover ? 65  : 84);
    uint8_t bb = stopPillPressed ? 45  : (stopPillHover ? 59  : 78);
    drawRoundedRectSdf(
        px, w, h,
        (double)padSide, (double)padTop, (double)(padSide + capW), (double)(padTop + capH),
        capH * 0.5,
        br, bg, bb, 248,
        1.0, 255, 255, 255, 38,
        7.5, 3.0, 62
    );

    // Crisp rounded white stop square icon
    const double ix0 = (double)(padSide + padX);
    const double iy0 = (double)padTop + (capH - iconSz) * 0.5;
    drawRoundedRectSdf(px, w, h, ix0, iy0, ix0 + iconSz, iy0 + iconSz, 1.8, 255, 255, 255, 250);

    // Clean antialiased white label
    drawCleanWhiteText(
        screenDC, px, w, h,
        padSide + padX + iconSz + gap,
        padTop,
        (int)textSz.cx + 4,
        capH,
        label,
        font,
        255
    );

    // Position neatly centered near the bottom INSIDE the document window (right above Office status bar!)
    const int dstX = (int)rc.left + (ow - w) / 2;
    const int dstY = std::max((int)rc.top + 8, (int)rc.bottom - h - 28);

    POINT ptSrc = { 0, 0 };
    POINT ptDst = { dstX, dstY };
    SIZE sz = { w, h };
    BLENDFUNCTION bf = {};
    bf.BlendOp = AC_SRC_OVER;
    bf.SourceConstantAlpha = 255;
    bf.AlphaFormat = AC_SRC_ALPHA;
    if (!IsWindowVisible(agentStopPillWnd)) ShowWindow(agentStopPillWnd, SW_SHOWNOACTIVATE);
    UpdateLayeredWindow(agentStopPillWnd, screenDC, &ptDst, &sz, memDC, &ptSrc, 0, &bf, ULW_ALPHA);
    SetWindowPos(agentStopPillWnd, HWND_TOP, dstX, dstY, w, h, SWP_NOACTIVATE);

    SelectObject(memDC, oldBmp);
    DeleteObject(bmp);
    DeleteObject(font);
    DeleteDC(memDC);
    ReleaseDC(nullptr, screenDC);
}

static LRESULT CALLBACK stopPillWndProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg == WM_MOUSEACTIVATE) {
        return MA_NOACTIVATE;
    }
    if (msg == WM_SETCURSOR) {
        SetCursor(LoadCursorW(nullptr, IDC_HAND));
        return TRUE;
    }
    if (msg == WM_MOUSEMOVE) {
        if (!stopPillHover) {
            stopPillHover = true;
            TRACKMOUSEEVENT tme = {};
            tme.cbSize = sizeof(tme);
            tme.dwFlags = TME_LEAVE;
            tme.hwndTrack = hwnd;
            TrackMouseEvent(&tme);
            renderStopPill();
        }
        return 0;
    }
    if (msg == WM_MOUSELEAVE) {
        if (stopPillHover || stopPillPressed) {
            stopPillHover = false;
            stopPillPressed = false;
            renderStopPill();
        }
        return 0;
    }
    if (msg == WM_LBUTTONDOWN) {
        stopPillPressed = true;
        SetCapture(hwnd);
        renderStopPill();
        return 0;
    }
    if (msg == WM_LBUTTONUP) {
        const bool wasPressed = stopPillPressed;
        stopPillPressed = false;
        stopPillHover = false;
        if (GetCapture() == hwnd) ReleaseCapture();
        int x = (int)(short)LOWORD(lp);
        int y = (int)(short)HIWORD(lp);
        if (wasPressed && x >= 0 && y >= 0 && x < stopPillWinW && y < stopPillWinH) {
            // Instant 0ms stop: hide overlay + pill right away and notify Node broker!
            agentOverlayActive = false;
            agentCursorX = -1;
            agentCursorY = -1;
            hideAgentOverlay();
            emitEvent("agent_stop_requested");
        } else {
            renderStopPill();
        }
        return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

static void renderAgentOverlay() {
    if (!agentOverlayWnd || !IsWindow(agentOverlayWnd)) return;
    if (!agentOverlayActive || !officeRoot || !IsWindow(officeRoot) || !IsWindowVisible(officeRoot)) {
        hideAgentOverlay();
        return;
    }
    RECT rc = {};
    if (!GetWindowRect(officeRoot, &rc)) return;
    const int w = (int)(rc.right - rc.left);
    const int h = (int)(rc.bottom - rc.top);
    if (w < 60 || h < 60) {
        hideAgentOverlay();
        return;
    }

    // Keep overlay owned by officeRoot so it always floats cleanly right above the document window
    // (and stays completely click-through via WS_EX_TRANSPARENT!).
    if (reinterpret_cast<HWND>(GetWindowLongPtrW(agentOverlayWnd, GWLP_HWNDPARENT)) != officeRoot) {
        SetWindowLongPtrW(agentOverlayWnd, GWLP_HWNDPARENT, reinterpret_cast<LONG_PTR>(officeRoot));
    }

    HDC screenDC = GetDC(nullptr);
    HDC memDC = CreateCompatibleDC(screenDC);
    BITMAPINFO bmi = {};
    bmi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    bmi.bmiHeader.biWidth = w;
    bmi.bmiHeader.biHeight = -h; // top-down DIB
    bmi.bmiHeader.biPlanes = 1;
    bmi.bmiHeader.biBitCount = 32;
    bmi.bmiHeader.biCompression = BI_RGB;
    void* bits = nullptr;
    HBITMAP bmp = CreateDIBSection(memDC, &bmi, DIB_RGB_COLORS, &bits, nullptr, 0);
    if (!bmp || !bits) {
        DeleteDC(memDC);
        ReleaseDC(nullptr, screenDC);
        return;
    }
    HGDIOBJ oldBmp = SelectObject(memDC, bmp);
    auto* px = reinterpret_cast<uint32_t*>(bits);
    std::fill_n(px, (size_t)w * (size_t)h, 0U);

    auto fillRectAlpha = [&](int x0, int y0, int x1, int y1, uint8_t r, uint8_t g, uint8_t b, uint8_t a) {
        x0 = std::max(0, x0); y0 = std::max(0, y0);
        x1 = std::min(w, x1); y1 = std::min(h, y1);
        for (int y = y0; y < y1; ++y) {
            for (int x = x0; x < x1; ++x) blendPixelBgra(px, w, h, x, y, r, g, b, a);
        }
    };

    // 1. Subtle Antigravity-style glowing blue border (2px crisp edge + smooth 5px inner gradient glow)
    const int bw = 2;
    fillRectAlpha(0, 0, w, bw, 59, 130, 246, 220);
    fillRectAlpha(0, h - bw, w, h, 59, 130, 246, 220);
    fillRectAlpha(0, bw, bw, h - bw, 59, 130, 246, 220);
    fillRectAlpha(w - bw, bw, w, h - bw, 59, 130, 246, 220);
    static const uint8_t glowA[5] = { 56, 36, 20, 10, 4 };
    for (int g = 0; g < 5; ++g) {
        int off = bw + g;
        fillRectAlpha(off, off, w - off, off + 1, 59, 130, 246, glowA[g]);
        fillRectAlpha(off, h - off - 1, w - off, h - off, 59, 130, 246, glowA[g]);
        fillRectAlpha(off, off + 1, off + 1, h - off - 1, 59, 130, 246, glowA[g]);
        fillRectAlpha(w - off - 1, off + 1, w - off, h - off - 1, 59, 130, 246, glowA[g]);
    }

    // 2. Expanding click ripple ring + antialiased blue vector arrow cursor (clean, zero text clutter!)
    const bool hasCursor = (agentCursorX >= 0 && agentCursorY >= 0 && agentCursorX < w && agentCursorY < h);
    if (hasCursor) {
        if (agentRippleRadius > 0 && agentRippleAlpha > 0) {
            const int rOut = agentRippleRadius;
            const int rIn = std::max(0, rOut - 2);
            for (int dy = -rOut - 1; dy <= rOut + 1; ++dy) {
                for (int dx = -rOut - 1; dx <= rOut + 1; ++dx) {
                    double d = std::sqrt((double)(dx * dx + dy * dy));
                    if (d <= rOut + 0.5 && d >= rIn - 0.5) {
                        double edge = std::clamp(1.0 - std::fabs(d - (rIn + rOut) * 0.5) / 1.5, 0.0, 1.0);
                        blendPixelBgra(px, w, h, agentCursorX + dx, agentCursorY + dy, 59, 130, 246, (uint8_t)(agentRippleAlpha * edge));
                    } else if (d < rIn) {
                        blendPixelBgra(px, w, h, agentCursorX + dx, agentCursorY + dy, 59, 130, 246, (uint8_t)(agentRippleAlpha / 6));
                    }
                }
            }
        }
        drawBlueVectorCursor(px, w, h, agentCursorX, agentCursorY);
    }

    POINT ptSrc = { 0, 0 };
    POINT ptDst = { rc.left, rc.top };
    SIZE sz = { w, h };
    BLENDFUNCTION bf = {};
    bf.BlendOp = AC_SRC_OVER;
    bf.SourceConstantAlpha = 255;
    bf.AlphaFormat = AC_SRC_ALPHA;
    if (!IsWindowVisible(agentOverlayWnd)) ShowWindow(agentOverlayWnd, SW_SHOWNOACTIVATE);
    UpdateLayeredWindow(agentOverlayWnd, screenDC, &ptDst, &sz, memDC, &ptSrc, 0, &bf, ULW_ALPHA);
    SetWindowPos(agentOverlayWnd, HWND_TOP, rc.left, rc.top, w, h, SWP_NOACTIVATE);

    SelectObject(memDC, oldBmp);
    DeleteObject(bmp);
    DeleteDC(memDC);
    ReleaseDC(nullptr, screenDC);

    // Always place the clickable red Stop pill cleanly on top inside the bottom-center of the document window!
    renderStopPill();
}

static void animateAgentCursorTo(int targetRelX, int targetRelY, const std::wstring& label, bool clickRipple) {
    agentOverlayActive = true;
    agentOverlayLabel = label;
    if (!officeRoot || !IsWindow(officeRoot) || !IsWindowVisible(officeRoot)) {
        agentCursorX = targetRelX;
        agentCursorY = targetRelY;
        return;
    }
    RECT rc = {};
    GetWindowRect(officeRoot, &rc);
    const int w = std::max(1, (int)(rc.right - rc.left));
    const int h = std::max(1, (int)(rc.bottom - rc.top));
    targetRelX = std::clamp(targetRelX, 8, w - 8);
    targetRelY = std::clamp(targetRelY, 8, h - 8);

    const int startX = (agentCursorX >= 0 && agentCursorX < w) ? agentCursorX : (w / 2);
    const int startY = (agentCursorY >= 0 && agentCursorY < h) ? agentCursorY : std::min(h / 2, 260);
    const int steps = 16;
    const double arcLift = std::clamp(std::hypot((double)(targetRelX - startX), (double)(targetRelY - startY)) * 0.08, 0.0, 22.0);
    agentRippleRadius = 0;
    agentRippleAlpha = 0;
    for (int i = 1; i <= steps; ++i) {
        if (!agentOverlayActive) return; // User clicked the floating red Stop pill mid-flight!
        double t = (double)i / (double)steps;
        double ease = (t < 0.5) ? (4.0 * t * t * t) : (1.0 - std::pow(-2.0 * t + 2.0, 3.0) / 2.0);
        double arc = std::sin(3.14159265358979323846 * t) * arcLift;
        agentCursorX = std::clamp(startX + (int)((targetRelX - startX) * ease), 4, w - 4);
        agentCursorY = std::clamp(startY + (int)((targetRelY - startY) * ease - arc), 4, h - 4);
        renderAgentOverlay();
        pump(15);
    }
    if (clickRipple && agentOverlayActive) {
        for (int f = 1; f <= 5; ++f) {
            if (!agentOverlayActive) return;
            agentRippleRadius = 6 + f * 5;
            agentRippleAlpha = 225 - f * 38;
            renderAgentOverlay();
            pump(20);
        }
        agentRippleRadius = 0;
        agentRippleAlpha = 0;
        if (agentOverlayActive) renderAgentOverlay();
    }
}

static bool isOfficeForeground() {
    if (!officePid) return false;
    HWND fg = GetForegroundWindow();
    if (!fg) return false;
    DWORD fgPid = 0;
    GetWindowThreadProcessId(fg, &fgPid);
    return fgPid == officePid;
}

static void positionDockedWindow(int x, int y, int w, int h, bool styleChanged, bool ensureVisible) {
    if (!officeRoot || !IsWindow(officeRoot)) return;
    {
        std::lock_guard<std::mutex> lk(modalRectMutex);
        modalWatchOfficeRect = { x, y, x + w, y + h };
    }
    lastDockedScreenRect = { x, y, x + w, y + h };
    // While the IDE is displaying a modal HTML dialog (e.g. "Delete conversation"), keep Office hidden!
    if (ownerHasModalDialog.load()) {
        if (IsWindowVisible(officeRoot)) {
            hideAgentOverlay();
            ShowWindow(officeRoot, SW_HIDE);
        }
        return;
    }
    const bool alreadyVisible = IsWindowVisible(officeRoot) != FALSE;
    RECT cur = {};
    const bool sameRect = GetWindowRect(officeRoot, &cur) &&
        std::abs(cur.left - x) <= 1 &&
        std::abs(cur.top - y) <= 1 &&
        std::abs((cur.right - cur.left) - w) <= 1 &&
        std::abs((cur.bottom - cur.top) - h) <= 1;

    if (styleChanged || !sameRect || (ensureVisible && !alreadyVisible)) {
        UINT flags = SWP_NOACTIVATE;
        if (styleChanged) flags |= SWP_FRAMECHANGED;
        // Skip redundant Z-order churn during live splitter drags when already docked & visible.
        if (alreadyVisible && !styleChanged) flags |= SWP_NOZORDER;
        SetWindowPos(officeRoot, (flags & SWP_NOZORDER) ? nullptr : HWND_TOP, x, y, w, h, flags);
    }
    if (ensureVisible && !alreadyVisible) {
        SetWindowRgn(officeRoot, nullptr, FALSE);
        setWindowCloak(officeRoot, false);
        ShowWindow(officeRoot, SW_SHOWNA);
    }
    if (agentOverlayActive) renderAgentOverlay();
}

static void hideOfficeOverlay() {
    showRequested = false;
    modalWatchEnabled.store(false);
    ownerHasModalDialog.store(false);
    hideAgentOverlay();
    if (officeRoot && IsWindow(officeRoot)) {
        ShowWindow(officeRoot, SW_HIDE);
    }
}

static void layout() {
    if (!officeRoot || !IsWindow(officeRoot)) return;
    if (hostMode == HostMode::Docked && IsWindowVisible(officeRoot)) {
        // Guard against Office restoring WS_CAPTION / WS_MAXIMIZE after a double-click or dialog.
        LONG_PTR style = GetWindowLongPtrW(officeRoot, GWL_STYLE);
        if (style & (WS_CAPTION | WS_MAXIMIZE | WS_MINIMIZE | WS_CHILD)) {
            applyBorderlessDockedStyle(ownerHostWindow);
            SetWindowPos(officeRoot, nullptr, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED);
        }
    }
}

static bool getVisibleWindowRect(HWND hwnd, RECT* out) {
    if (!hwnd || !IsWindow(hwnd) || !out) return false;
    using DwmGetAttrFn = HRESULT (WINAPI *)(HWND, DWORD, PVOID, DWORD);
    static DwmGetAttrFn fn = []() -> DwmGetAttrFn {
        HMODULE mod = LoadLibraryW(L"dwmapi.dll");
        return mod ? reinterpret_cast<DwmGetAttrFn>(GetProcAddress(mod, "DwmGetWindowAttribute")) : nullptr;
    }();
    if (fn && SUCCEEDED(fn(hwnd, 9 /* DWMWA_EXTENDED_FRAME_BOUNDS */, out, sizeof(RECT)))) {
        if ((out->right - out->left) > 50 && (out->bottom - out->top) > 50) return true;
    }
    return GetWindowRect(hwnd, out) != FALSE;
}

static double getWindowOsScale(HWND hwnd) {
    using GetDpiForWindowFn = UINT (WINAPI *)(HWND);
    static GetDpiForWindowFn fn = []() -> GetDpiForWindowFn {
        HMODULE mod = GetModuleHandleW(L"user32.dll");
        return mod ? reinterpret_cast<GetDpiForWindowFn>(GetProcAddress(mod, "GetDpiForWindow")) : nullptr;
    }();
    UINT dpi = (fn && hwnd && IsWindow(hwnd)) ? fn(hwnd) : 96;
    if (dpi < 48 || dpi > 480) dpi = 96;
    return static_cast<double>(dpi) / 96.0;
}

static void repositionOwnedFrame() {
    if (!officeRoot || !IsWindow(officeRoot)) return;
    if (hostMode != HostMode::Docked || !hasDockedGeometry || !ownerHostWindow || !IsWindow(ownerHostWindow)) return;
    if (IsIconic(ownerHostWindow) || !IsWindowVisible(ownerHostWindow)) {
        if (IsWindowVisible(officeRoot)) ShowWindow(officeRoot, SW_HIDE);
        return;
    }
    RECT ownerRect = {};
    if (!getVisibleWindowRect(ownerHostWindow, &ownerRect)) return;
    const int ownerW = std::max(100, (int)(ownerRect.right - ownerRect.left));

    int w = std::min(dockedWidth, ownerW);
    int x = anchorRight
        ? (ownerRect.right - dockedRightInset - w)
        : (ownerRect.left + dockedLeftInset);
    if (x + w > ownerRect.right) x = ownerRect.right - w;
    if (x < ownerRect.left) { x = ownerRect.left; w = std::min(w, ownerW); }

    const double osScale = getWindowOsScale(ownerHostWindow);
    int maxBottom = ownerRect.bottom - std::max(0, dockedIframeBottomInset) - std::max(0, dockedBottomInIframe);
    if (maxBottom < ownerRect.top + 80) maxBottom = ownerRect.bottom;
    const int minSafeTop = static_cast<int>(ownerRect.top) + static_cast<int>(std::lround(34.0 * osScale));
    // Bottom-anchored vertical layout uses Chromium's exact post-reflow slot height (`dockedHeight`),
    // so the top edge stays pixel-aligned below Antigravity's tab bar across any Ctrl+/Ctrl- zoom!
    const int desiredTop = maxBottom - dockedHeight;
    int y = std::clamp(desiredTop, minSafeTop, std::max(minSafeTop, maxBottom - 80));
    int h = std::max<int>(80, maxBottom - y);

    bool styleChanged = applyBorderlessDockedStyle(ownerHostWindow);
    positionDockedWindow(x, y, w, h, styleChanged, showRequested);
}

static bool isDirty() {
    return document && !toBool(callCom(document, L"Saved", DISPATCH_PROPERTYGET));
}

static void setSavedFlag(IDispatch* item, bool saved) {
    if (kind == OfficeKind::PowerPoint) {
        callCom(item, L"Saved", DISPATCH_PROPERTYPUT, { CComVariant(saved ? -1L : 0L) });
    } else {
        callCom(item, L"Saved", DISPATCH_PROPERTYPUT, { CComVariant(saved) });
    }
}

static void markDirty(bool value) {
    if (document) setSavedFlag(document, !value);
    lastDirty = value;
}

static void saveCopy(const std::wstring& target) {
    if (kind == OfficeKind::Excel) {
        callCom(document, L"SaveCopyAs", DISPATCH_METHOD, { CComVariant(target.c_str()) });
    } else if (kind == OfficeKind::PowerPoint) {
        callCom(document, L"SaveCopyAs", DISPATCH_METHOD, { CComVariant(target.c_str()), CComVariant(saveFormat) });
    } else {
        CComVariant missing(DISP_E_PARAMNOTFOUND, VT_ERROR);
        callCom(document, L"SaveAs2", DISPATCH_METHOD, {
            CComVariant(target.c_str()),
            CComVariant(saveFormat),
            missing,
            missing,
            CComVariant(false)
        });
    }
}

static void closeOfficeDocument(IDispatch* item) {
    if (kind == OfficeKind::Word) {
        callCom(item, L"Close", DISPATCH_METHOD, { CComVariant(0) });
    } else if (kind == OfficeKind::Excel) {
        callCom(item, L"Close", DISPATCH_METHOD, { CComVariant(false) });
    } else {
        setSavedFlag(item, true);
        callCom(item, L"Close", DISPATCH_METHOD);
    }
}

static void freezeFrame(bool value) {
    frozen = value;
    if (officeRoot && IsWindow(officeRoot)) EnableWindow(officeRoot, !value);
}

// COM event sink (Save / Close interception)

class OfficeEventSink final : public IDispatch {
    ULONG refs = 1;
    IID iid;
    std::map<DISPID, std::wstring> names;
public:
    OfficeEventSink(REFIID value, ITypeInfo* info) : iid(value) {
        TYPEATTR* attr = nullptr;
        checkHr(info->GetTypeAttr(&attr), "Event attributes");
        for (UINT i = 0; i < attr->cFuncs; ++i) {
            FUNCDESC* f = nullptr;
            if (SUCCEEDED(info->GetFuncDesc(i, &f))) {
                BSTR name = nullptr;
                info->GetDocumentation(f->memid, &name, nullptr, nullptr, nullptr);
                if (name) {
                    names[f->memid] = name;
                    SysFreeString(name);
                }
                info->ReleaseFuncDesc(f);
            }
        }
        info->ReleaseTypeAttr(attr);
    }
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID value, void** out) override {
        *out = nullptr;
        if (value != IID_IUnknown && value != IID_IDispatch && value != iid) return E_NOINTERFACE;
        *out = static_cast<IDispatch*>(this);
        AddRef();
        return S_OK;
    }
    ULONG STDMETHODCALLTYPE AddRef() override { return ++refs; }
    ULONG STDMETHODCALLTYPE Release() override {
        ULONG n = --refs;
        if (!n) delete this;
        return n;
    }
    HRESULT STDMETHODCALLTYPE GetTypeInfoCount(UINT* n) override { *n = 0; return S_OK; }
    HRESULT STDMETHODCALLTYPE GetTypeInfo(UINT, LCID, ITypeInfo**) override { return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetIDsOfNames(REFIID, LPOLESTR*, UINT, LCID, DISPID*) override { return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE Invoke(DISPID id, REFIID, LCID, WORD, DISPPARAMS* p, VARIANT*, EXCEPINFO*, UINT*) override {
        auto it = names.find(id);
        if (it == names.end() || !p || !document) return S_OK;
        bool ours = false;
        for (UINT i = 0; i < p->cArgs; ++i) {
            if (p->rgvarg[i].vt == VT_DISPATCH && sameObject(document, p->rgvarg[i].pdispVal)) ours = true;
        }
        if (!ours) return S_OK;

        const UINT cancelIndex = (p->cArgs && p->rgvarg[0].vt == VT_DISPATCH) ? (p->cArgs - 1) : 0;
        const auto& op = it->second;
        if ((op == L"DocumentBeforeSave" || op == L"WorkbookBeforeSave" || op == L"PresentationBeforeSave") && !internalSave) {
            bool saveAs = false;
            if (p->cArgs == 3) {
                const auto& req = p->rgvarg[1];
                if (req.vt == VT_BOOL) saveAs = req.boolVal != VARIANT_FALSE;
                if (req.vt == (VT_BOOL | VT_BYREF) && req.pboolVal) saveAs = *req.pboolVal != VARIANT_FALSE;
            }
            if (p->cArgs && p->rgvarg[cancelIndex].vt == (VT_BOOL | VT_BYREF)) {
                *p->rgvarg[cancelIndex].pboolVal = VARIANT_TRUE;
            } else {
                return E_INVALIDARG;
            }
            PostMessageW(frame, SaveMessage, saveAs ? 1 : 0, 0);
        }
        if ((op == L"DocumentBeforeClose" || op == L"WorkbookBeforeClose" || op == L"PresentationBeforeClose") && !closing) {
            if (p->cArgs && p->rgvarg[cancelIndex].vt == (VT_BOOL | VT_BYREF)) {
                *p->rgvarg[cancelIndex].pboolVal = VARIANT_TRUE;
            } else {
                return E_INVALIDARG;
            }
            PostMessageW(frame, CloseMessage, 0, 0);
        }
        return S_OK;
    }
};

static void connectEvents() {
    CComPtr<ITypeInfo> info;
    checkHr(application->GetTypeInfo(0, LOCALE_USER_DEFAULT, &info), "Application type");
    CComPtr<ITypeLib> lib;
    UINT index = 0;
    checkHr(info->GetContainingTypeLib(&lib, &index), "Application typelib");
    CComQIPtr<IConnectionPointContainer> source(application);
    if (!source) throw std::runtime_error("COM events unavailable");
    CComPtr<IEnumConnectionPoints> points;
    checkHr(source->EnumConnectionPoints(&points), "COM connection points");
    CComPtr<IConnectionPoint> point;
    ULONG fetched = 0;
    const std::wstring expected = (kind == OfficeKind::Word) ? L"ApplicationEvents4"
        : (kind == OfficeKind::Excel) ? L"AppEvents"
        : L"EApplication";
    while (points->Next(1, &point, &fetched) == S_OK) {
        IID iid;
        point->GetConnectionInterface(&iid);
        CComPtr<ITypeInfo> type;
        if (SUCCEEDED(lib->GetTypeInfoOfGuid(iid, &type))) {
            BSTR name = nullptr;
            type->GetDocumentation(MEMBERID_NIL, &name, nullptr, nullptr, nullptr);
            bool selected = name && std::wstring(name) == expected;
            if (name) SysFreeString(name);
            if (selected) {
                auto* sink = new OfficeEventSink(iid, type);
                HRESULT hr = point->Advise(sink, &connectionCookie);
                sink->Release();
                checkHr(hr, "Subscribe COM events");
                connection = point;
                emitEvent("office_events_connected", "\"interface\":" + quote(utf8(expected)));
                return;
            }
        }
        point.Release();
    }
    throw std::runtime_error("Required COM save/close events are unavailable");
}

// Desktop process & window startup

struct WindowSearch {
    DWORD pid = 0;
    HWND found = nullptr;
    HWND top = nullptr;
};

static bool exposesApplication(HWND hwnd) {
    CComPtr<IDispatch> object;
    if (FAILED(AccessibleObjectFromWindow(hwnd, static_cast<DWORD>(OBJID_NATIVEOM), IID_PPV_ARGS(&object))) || !object) {
        return false;
    }
    LPOLESTR name = const_cast<LPOLESTR>(L"Application");
    DISPID id = DISPID_UNKNOWN;
    return SUCCEEDED(object->GetIDsOfNames(IID_NULL, &name, 1, LOCALE_USER_DEFAULT, &id));
}

static BOOL CALLBACK findDocumentChild(HWND hwnd, LPARAM data) {
    auto* s = reinterpret_cast<WindowSearch*>(data);
    wchar_t name[128] = {};
    GetClassNameW(hwnd, name, 128);
    DWORD pid = 0;
    GetWindowThreadProcessId(hwnd, &pid);
    if (pid != s->pid) return TRUE;
    const std::wstring type(name);
    if (type == modelClass()) {
        s->found = hwnd;
        return FALSE;
    }
    if (kind == OfficeKind::PowerPoint &&
        (type == L"MsoCommandBar" || type == L"mdiClass" || type == L"NetUIHWND") &&
        exposesApplication(hwnd)) {
        s->found = hwnd;
        return FALSE;
    }
    return TRUE;
}

static void CALLBACK onOfficeStartupWindow(HWINEVENTHOOK, DWORD eventId, HWND hwnd, LONG object, LONG child, DWORD, DWORD) {
    if (!startupCloaking.load() || object != OBJID_WINDOW || child != CHILDID_SELF || !hwnd) return;
    if (eventId != EVENT_OBJECT_CREATE && eventId != EVENT_OBJECT_SHOW) return;
    DWORD pid = 0;
    GetWindowThreadProcessId(hwnd, &pid);
    if (!officePid || pid != officePid) return;
    if (GetAncestor(hwnd, GA_ROOT) != hwnd) return;
    if (bootstrapOffscreen.load()) {
        setWindowCloak(hwnd, true);
        LONG_PTR ex = GetWindowLongPtrW(hwnd, GWL_EXSTYLE);
        if (!(ex & WS_EX_TOOLWINDOW) || (ex & WS_EX_APPWINDOW)) {
            SetWindowLongPtrW(hwnd, GWL_EXSTYLE, (ex & ~WS_EX_APPWINDOW) | WS_EX_TOOLWINDOW);
        }
        SetWindowRgn(hwnd, CreateRectRgn(0, 0, 0, 0), FALSE);
        SetWindowPos(hwnd, HWND_BOTTOM, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS);
    } else {
        wchar_t cls[64] = {};
        GetClassNameW(hwnd, cls, 64);
        if (_wcsicmp(cls, L"OpusApp") == 0 || _wcsicmp(cls, L"XLMAIN") == 0 || _wcsicmp(cls, L"PPTFrameClass") == 0) {
            LONG_PTR ex = GetWindowLongPtrW(hwnd, GWL_EXSTYLE);
            if (ex & WS_EX_TOOLWINDOW) {
                SetWindowLongPtrW(hwnd, GWL_EXSTYLE, (ex & ~WS_EX_TOOLWINDOW) | WS_EX_APPWINDOW);
            }
            setWindowCloak(hwnd, true);
            SetWindowPos(hwnd, HWND_BOTTOM, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS);
        }
    }
}

static BOOL CALLBACK findOfficeTop(HWND hwnd, LPARAM data) {
    auto* s = reinterpret_cast<WindowSearch*>(data);
    DWORD pid = 0;
    GetWindowThreadProcessId(hwnd, &pid);
    if (pid != s->pid) return TRUE;
    wchar_t name[128] = {};
    GetClassNameW(hwnd, name, 128);
    if (std::wstring(name) != topClass()) return TRUE;
    if (startupCloaking) setWindowCloak(hwnd, true);
    EnumChildWindows(hwnd, findDocumentChild, data);
    if (!s->found && kind == OfficeKind::PowerPoint && exposesApplication(hwnd)) s->found = hwnd;
    if (!s->found) return TRUE;
    s->top = hwnd;
    return FALSE;
}

static WindowSearch findOwnedWindow(DWORD timeoutMs) {
    WindowSearch search;
    search.pid = officePid;
    const auto until = GetTickCount64() + timeoutMs;
    while (!search.found && GetTickCount64() < until && WaitForSingleObject(officeProcess, 0) == WAIT_TIMEOUT) {
        EnumDesktopWindows(GetThreadDesktop(GetCurrentThreadId()), findOfficeTop, reinterpret_cast<LPARAM>(&search));
        if (!search.found) pump(50);
    }
    if (!search.found) {
        throw std::runtime_error("Owned desktop editor window did not open in time");
    }
    return search;
}

static CComPtr<IDispatch> nativeObjectModel(HWND hwnd) {
    CComPtr<IDispatch> model;
    checkHr(AccessibleObjectFromWindow(hwnd, static_cast<DWORD>(OBJID_NATIVEOM), IID_PPV_ARGS(&model)), "Native object model");
    return model;
}

static void requireUnusedPowerPoint() {
    HANDLE snap = CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0);
    if (snap == INVALID_HANDLE_VALUE) return;
    PROCESSENTRY32W proc = { sizeof(proc) };
    DWORD curSession = 0;
    ProcessIdToSessionId(GetCurrentProcessId(), &curSession);
    if (Process32FirstW(snap, &proc)) {
        do {
            if (_wcsicmp(proc.szExeFile, L"POWERPNT.EXE") != 0) continue;
            DWORD s = 0;
            if (!ProcessIdToSessionId(proc.th32ProcessID, &s) || s == curSession) {
                CloseHandle(snap);
                throw std::runtime_error(
                    "PowerPoint is single-instance on Windows: please close your standalone PowerPoint window before embedding a .pptx file."
                );
            }
        } while (Process32NextW(snap, &proc));
    }
    CloseHandle(snap);
}

static void closeBootstrap() {
    if (!bootstrapDocument) return;
    auto b = bootstrapDocument;
    bootstrapDocument.Release();
    if (kind != OfficeKind::PowerPoint) {
        closeOfficeDocument(b);
        return;
    }
    auto decks = toDispatch(callCom(application, L"Presentations", DISPATCH_PROPERTYGET));
    const auto count = toLong(callCom(decks, L"Count", DISPATCH_PROPERTYGET));
    for (long i = 1; i <= count; ++i) {
        auto cand = toDispatch(callCom(decks, L"Item", DISPATCH_METHOD, { CComVariant(i) }));
        if (sameObject(cand, b) && !sameObject(cand, document)) {
            closeOfficeDocument(cand);
            return;
        }
    }
}

static CComPtr<IDispatch> findWordRecent(const std::wstring& filename) {
    const auto slash = filename.find_last_of(L'\\');
    auto recents = toDispatch(callCom(application, L"RecentFiles", DISPATCH_PROPERTYGET));
    const auto count = toLong(callCom(recents, L"Count", DISPATCH_PROPERTYGET));
    for (long i = 1; i <= count; ++i) {
        auto recent = toDispatch(callCom(recents, L"Item", DISPATCH_METHOD, { CComVariant(i) }));
        const auto name = toWString(callCom(recent, L"Name", DISPATCH_PROPERTYGET));
        if (!_wcsicmp(name.c_str(), filename.c_str())) return recent;
        if (slash != std::wstring::npos && _wcsicmp(name.c_str(), filename.c_str() + slash + 1) != 0) continue;
        const auto dir = toWString(callCom(recent, L"Path", DISPATCH_PROPERTYGET));
        const auto full = dir + (dir.empty() || dir.back() == L'\\' ? L"" : L"\\") + name;
        if (!_wcsicmp(full.c_str(), filename.c_str())) return recent;
    }
    return nullptr;
}

static void stopOffice() {
    unhookOwnerMove();
    stopCloakGuard();
    if (startupCloakHook) {
        UnhookWinEvent(startupCloakHook);
        startupCloakHook = nullptr;
    }
    if (wordFileHook) {
        UnhookWinEvent(wordFileHook);
        wordFileHook = nullptr;
    }
    if (connection && connectionCookie) connection->Unadvise(connectionCookie);
    connection.Release();
    connectionCookie = 0;

    try {
        if (application && officeProcess && WaitForSingleObject(officeProcess, 0) == WAIT_TIMEOUT) {
            closeBootstrap();
            auto docs = toDispatch(callCom(application, collectionName(), DISPATCH_PROPERTYGET));
            const auto count = toLong(callCom(docs, L"Count", DISPATCH_PROPERTYGET));
            if (count == 0) {
                if (kind == OfficeKind::Word) callCom(application, L"Quit", DISPATCH_METHOD, { CComVariant(0) });
                else callCom(application, L"Quit", DISPATCH_METHOD);
            }
        }
    } catch (...) {
        emitEvent("cleanup_error");
    }
    bootstrapDocument.Release();
    application.Release();

    if (officeProcess) {
        ULONGLONG until = GetTickCount64() + 6000;
        while (WaitForSingleObject(officeProcess, 0) == WAIT_TIMEOUT && GetTickCount64() < until) pump(50);
        if (officeJob) {
            CloseHandle(officeJob);
            officeJob = nullptr;
        }
        WaitForSingleObject(officeProcess, 4000);
        CloseHandle(officeProcess);
        officeProcess = nullptr;
        officePid = 0;
    }
    emitEvent("office_stopped");
}

static void startOffice() {
    if (kind == OfficeKind::PowerPoint) requireUnusedPowerPoint();

    const auto exe = resolveOfficeExecutable(executableName());
    if (exe.empty()) {
        throw std::runtime_error(std::string("Installed desktop editor not found: ") + utf8(executableName()));
    }

    STARTUPINFOW si = { sizeof(si) };
    PROCESS_INFORMATION pi = {};
    si.dwFlags = STARTF_USESHOWWINDOW;
    si.wShowWindow = SW_HIDE;

    const auto suffix = (kind == OfficeKind::Word) ? L".docx" : expectedExtension();
    std::wstring command = L"\"" + exe + L"\"";
    if (kind == OfficeKind::PowerPoint) {
        command += L" /B";
    } else if (kind == OfficeKind::Word) {
        command += L" /a /q \"" + sessionRoot + L"\\bootstrap.docx\"";
    } else {
        command += L" /x /e \"" + sessionRoot + L"\\bootstrap" + suffix + L"\"";
    }

    if (!CreateProcessW(
            exe.c_str(),
            command.data(),
            nullptr,
            nullptr,
            FALSE,
            CREATE_NO_WINDOW | CREATE_SUSPENDED,
            nullptr,
            sessionRoot.c_str(),
            &si,
            &pi)) {
        throw std::runtime_error("Unable to launch isolated desktop editor process");
    }

    officePid = pi.dwProcessId;
    officeProcess = pi.hProcess;
    officeJob = CreateJobObjectW(nullptr, nullptr);
    JOBOBJECT_EXTENDED_LIMIT_INFORMATION limits = {};
    limits.BasicLimitInformation.LimitFlags =
        JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE |
        JOB_OBJECT_LIMIT_PROCESS_MEMORY |
        JOB_OBJECT_LIMIT_JOB_MEMORY |
        JOB_OBJECT_LIMIT_ACTIVE_PROCESS;
    limits.BasicLimitInformation.ActiveProcessLimit = 12;
    limits.ProcessMemoryLimit = 1536ULL * 1024 * 1024;
    limits.JobMemoryLimit = 2048ULL * 1024 * 1024;
    if (!officeJob ||
        !SetInformationJobObject(officeJob, JobObjectExtendedLimitInformation, &limits, sizeof(limits)) ||
        !AssignProcessToJobObject(officeJob, pi.hProcess)) {
        TerminateProcess(pi.hProcess, 121);
        CloseHandle(pi.hThread);
        throw std::runtime_error("Failed to attach editor process to isolation Job Object");
    }

    startCloakGuard(officePid, true);
    startupCloakHook = SetWinEventHook(
        EVENT_OBJECT_CREATE, EVENT_OBJECT_SHOW, nullptr, onOfficeStartupWindow, officePid, 0, WINEVENT_OUTOFCONTEXT
    );

    ResumeThread(pi.hThread);
    CloseHandle(pi.hThread);
    emitEvent("office_started", "\"pid\":" + std::to_string(officePid) + ",\"executable\":" + quote(utf8(executableName())));

    const auto search = findOwnedWindow(30000);
    // Keep the initial desktop window cloaked & hidden immediately to prevent any startup flash.
    if (search.top && IsWindow(search.top)) {
        setWindowCloak(search.top, true);
        ShowWindow(search.top, SW_HIDE);
    }
    auto win = nativeObjectModel(search.found);
    application = toDispatch(callCom(win, L"Application", DISPATCH_PROPERTYGET));
    callCom(application, L"AutomationSecurity", DISPATCH_PROPERTYPUT, { CComVariant(3) });

    if (kind == OfficeKind::Word) {
        callCom(application, L"Visible", DISPATCH_PROPERTYPUT, { CComVariant(false) });
        callCom(application, L"DisplayAlerts", DISPATCH_PROPERTYPUT, { CComVariant(0) });
        auto options = toDispatch(callCom(application, L"Options", DISPATCH_PROPERTYGET));
        callCom(options, L"UpdateLinksAtOpen", DISPATCH_PROPERTYPUT, { CComVariant(false) });
        callCom(options, L"SaveNormalPrompt", DISPATCH_PROPERTYPUT, { CComVariant(false) });
        try {
            if (auto b = findWordRecent(sessionRoot + L"\\bootstrap.docx")) {
                callCom(b, L"Delete", DISPATCH_METHOD);
            }
        } catch (...) {}
        closeOfficeDocument(toDispatch(callCom(win, L"Document", DISPATCH_PROPERTYGET)));
    } else if (kind == OfficeKind::Excel) {
        callCom(application, L"Visible", DISPATCH_PROPERTYPUT, { CComVariant(false) });
        callCom(application, L"DisplayAlerts", DISPATCH_PROPERTYPUT, { CComVariant(false) });
        bootstrapDocument = toDispatch(callCom(application, L"ActiveWorkbook", DISPATCH_PROPERTYGET));
    } else {
        callCom(application, L"DisplayAlerts", DISPATCH_PROPERTYPUT, { CComVariant(1) });
        bootstrapDocument = toDispatch(callCom(application, L"ActivePresentation", DISPATCH_PROPERTYGET));
    }
    stopCloakGuard();
    if (search.top && IsWindow(search.top)) {
        SetWindowRgn(search.top, nullptr, FALSE);
        LONG_PTR ex = GetWindowLongPtrW(search.top, GWL_EXSTYLE);
        SetWindowLongPtrW(search.top, GWL_EXSTYLE, (ex & ~WS_EX_TOOLWINDOW) | WS_EX_APPWINDOW);
    }
    connectEvents();
}

static void closeDocument(bool permitDiscard) {
    if (document && !permitDiscard && isDirty()) {
        throw std::runtime_error("Unsaved changes: close refused");
    }
    closing = true;
    freezeFrame(false);
    hideOfficeOverlay();
    hostMode = HostMode::Hidden;
    if (officeRoot && IsWindow(officeRoot)) {
        SetWindowLongPtrW(officeRoot, GWLP_HWNDPARENT, 0);
        ownerHostWindow = nullptr;
        unhookOwnerMove();
    }
    if (document) {
        if (kind != OfficeKind::PowerPoint) {
            callCom(application, L"Visible", DISPATCH_PROPERTYPUT, { CComVariant(false) });
        }
        closeOfficeDocument(document);
    }
    document.Release();
    if (officeRoot && IsWindow(officeRoot)) {
        ShowWindow(officeRoot, SW_HIDE);
        SetWindowLongPtrW(
            officeRoot,
            GWL_STYLE,
            (GetWindowLongPtrW(officeRoot, GWL_STYLE) & ~(WS_CHILD | WS_POPUP)) | WS_OVERLAPPEDWINDOW
        );
        SetWindowLongPtrW(
            officeRoot,
            GWL_EXSTYLE,
            (GetWindowLongPtrW(officeRoot, GWL_EXSTYLE) & ~WS_EX_TOOLWINDOW) | WS_EX_APPWINDOW
        );
    }
    documentWindow = nullptr;
    officeRoot = nullptr;
    hasOrigOfficeStyle = false;
    origOfficeStyle = 0;
    origOfficeExStyle = 0;
    activeInput.clear();
    lastDirty = false;
    closing = false;
}

static void switchToPopout(bool visible);
static RECT computePopoutRect();

static BOOL CALLBACK countVisibleRibbonWindows(HWND hwnd, LPARAM data) {
    wchar_t name[128] = {};
    GetClassNameW(hwnd, name, 128);
    if (IsWindowVisible(hwnd) && std::wstring(name) == L"NetUIHWND") {
        RECT r = {};
        if (GetWindowRect(hwnd, &r) && (r.bottom - r.top) > 50 && (r.right - r.left) > 200) {
            ++(*reinterpret_cast<int*>(data));
        }
    }
    return TRUE;
}

static int getVisibleRibbonCount() {
    int count = 0;
    if (officeRoot && IsWindow(officeRoot)) {
        EnumChildWindows(officeRoot, countVisibleRibbonWindows, reinterpret_cast<LPARAM>(&count));
    }
    return count;
}

static int getDocumentTopOffset() {
    if (!officeRoot || !IsWindow(officeRoot) || !documentWindow || !IsWindow(documentWindow)) return -1;
    RECT rr = {}, dr = {};
    if (!GetWindowRect(officeRoot, &rr) || !GetWindowRect(documentWindow, &dr)) return -1;
    return static_cast<int>(dr.top - rr.top);
}

static bool isRibbonActuallyVisible() {
    if (!officeRoot || !IsWindow(officeRoot) || !IsWindowVisible(officeRoot)) return false;
    const int ribCount = getVisibleRibbonCount();
    if (kind == OfficeKind::Word) {
        return ribCount >= 1 && getDocumentTopOffset() > 80;
    }
    return ribCount >= 1;
}

static BOOL CALLBACK unhideRibbonChildCallback(HWND hwnd, LPARAM) {
    wchar_t cls[128] = {};
    GetClassNameW(hwnd, cls, 128);
    const std::wstring className(cls);
    if (className == L"MsoCommandBarDock") {
        wchar_t title[128] = {};
        GetWindowTextW(hwnd, title, 128);
        const std::wstring titleStr(title);
        if (titleStr.empty() || titleStr == L"MsoDockTop" || titleStr == L"MsoDockBottom") {
            if (!IsWindowVisible(hwnd)) ShowWindow(hwnd, SW_SHOWNA);
        }
        return TRUE;
    }
    if (className == L"MsoCommandBar" || className == L"NetUIHWND" || className == L"NUIPane") {
        bool insideWorkPane = false;
        bool insideDock = false;
        for (HWND p = GetParent(hwnd); p && p != officeRoot; p = GetParent(p)) {
            wchar_t pcls[128] = {};
            GetClassNameW(p, pcls, 128);
            std::wstring ps(pcls);
            if (ps == L"MsoWorkPane") { insideWorkPane = true; break; }
            if (ps == L"MsoCommandBarDock" || ps == L"MsoCommandBar") insideDock = true;
        }
        if (!insideWorkPane && (insideDock || className == L"NetUIHWND")) {
            if (!IsWindowVisible(hwnd)) ShowWindow(hwnd, SW_SHOWNA);
        }
    }
    return TRUE;
}

static void unhideRibbonChildWindows(HWND root) {
    if (!root || !IsWindow(root)) return;
    EnumChildWindows(root, unhideRibbonChildCallback, 0);
}

static void forceOfficeRelayout(HWND root) {
    if (!root || !IsWindow(root)) return;
    RECT rc = {};
    if (GetWindowRect(root, &rc)) {
        const int w = static_cast<int>(rc.right - rc.left);
        const int h = static_cast<int>(rc.bottom - rc.top);
        if (w > 100 && h > 100) {
            SetWindowPos(root, nullptr, rc.left, rc.top, w + 1, h, SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED);
            pump(45);
            SetWindowPos(root, nullptr, rc.left, rc.top, w, h, SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED);
            pump(45);
        }
    }
    RedrawWindow(root, nullptr, nullptr, RDW_INVALIDATE | RDW_UPDATENOW | RDW_ALLCHILDREN | RDW_FRAME);
}

static void ensureRibbonVisibleInPopout() {
    if (!officeRoot || !IsWindow(officeRoot) || !document) return;
    bool wasDirty = false;
    try { wasDirty = isDirty(); } catch (...) {}

    const ULONGLONG initialWait = GetTickCount64() + 600;
    while (GetTickCount64() < initialWait) {
        if (isRibbonActuallyVisible()) return;
        pump(30);
    }

    // Step 1: Ensure non-fullscreen Print View / Normal state, unhide docked Ribbon children, force relayout.
    try {
        unhideRibbonChildWindows(officeRoot);
        if (kind == OfficeKind::Word) {
            auto win = toDispatch(callCom(document, L"ActiveWindow", DISPATCH_PROPERTYGET));
            auto docView = toDispatch(callCom(win, L"View", DISPATCH_PROPERTYGET));
            callCom(docView, L"Type", DISPATCH_PROPERTYPUT, { CComVariant(3) }); // wdPrintView
            callCom(docView, L"FullScreen", DISPATCH_PROPERTYPUT, { CComVariant(false) });
            callCom(win, L"WindowState", DISPATCH_PROPERTYPUT, { CComVariant(0) });
            callCom(application, L"Visible", DISPATCH_PROPERTYPUT, { CComVariant(true) });
            callCom(win, L"Visible", DISPATCH_PROPERTYPUT, { CComVariant(true) });
        } else if (kind == OfficeKind::Excel) {
            callCom(application, L"Visible", DISPATCH_PROPERTYPUT, { CComVariant(true) });
            try { callCom(application, L"DisplayFullScreen", DISPATCH_PROPERTYPUT, { CComVariant(false) }); } catch (...) {}
        }
    } catch (...) {}
    forceOfficeRelayout(officeRoot);
    pump(120);

    // Step 2: If Ribbon is collapsed or NetUIHWND hidden, expand Ribbon safely (never collapse a 178px Ribbon!).
    if (!isRibbonActuallyVisible() && kind == OfficeKind::Word) {
        try {
            auto win = toDispatch(callCom(document, L"ActiveWindow", DISPATCH_PROPERTYGET));
            auto bars = toDispatch(callCom(application, L"CommandBars", DISPATCH_PROPERTYGET));
            auto ribbon = toDispatch(callCom(bars, L"Item", DISPATCH_PROPERTYGET, { CComVariant(L"Ribbon") }));
            long rh = toLong(callCom(ribbon, L"Height", DISPATCH_PROPERTYGET));
            if (rh < 100) {
                callCom(win, L"ToggleRibbon", DISPATCH_METHOD);
                pump(200);
                unhideRibbonChildWindows(officeRoot);
                forceOfficeRelayout(officeRoot);
            }
            if (!isRibbonActuallyVisible()) {
                // Double-toggle forces Word 365 NetUIHWND Ribbon to rebuild when COM reports Height>=100 but child window is hidden.
                callCom(win, L"ToggleRibbon", DISPATCH_METHOD);
                pump(180);
                if (!isRibbonActuallyVisible()) {
                    callCom(win, L"ToggleRibbon", DISPATCH_METHOD);
                    pump(200);
                }
                unhideRibbonChildWindows(officeRoot);
                forceOfficeRelayout(officeRoot);
            }
            rh = toLong(callCom(ribbon, L"Height", DISPATCH_PROPERTYGET));
            if (rh < 100) {
                callCom(win, L"ToggleRibbon", DISPATCH_METHOD);
                pump(200);
                unhideRibbonChildWindows(officeRoot);
                forceOfficeRelayout(officeRoot);
            }
            if (!isRibbonActuallyVisible()) {
                callCom(bars, L"ExecuteMso", DISPATCH_METHOD, { CComVariant(L"MinimizeRibbon") });
                pump(200);
                if (!isRibbonActuallyVisible()) {
                    callCom(bars, L"ExecuteMso", DISPATCH_METHOD, { CComVariant(L"MinimizeRibbon") });
                    pump(200);
                }
                unhideRibbonChildWindows(officeRoot);
                forceOfficeRelayout(officeRoot);
            }
            rh = toLong(callCom(ribbon, L"Height", DISPATCH_PROPERTYGET));
            if (rh < 100) {
                callCom(bars, L"ExecuteMso", DISPATCH_METHOD, { CComVariant(L"MinimizeRibbon") });
                pump(200);
                unhideRibbonChildWindows(officeRoot);
                forceOfficeRelayout(officeRoot);
            }
        } catch (...) {}
    } else if (!isRibbonActuallyVisible() && kind == OfficeKind::Excel) {
        try {
            auto bars = toDispatch(callCom(application, L"CommandBars", DISPATCH_PROPERTYGET));
            callCom(bars, L"ExecuteMso", DISPATCH_METHOD, { CComVariant(L"MinimizeRibbon") });
            pump(200);
            if (!isRibbonActuallyVisible()) {
                callCom(bars, L"ExecuteMso", DISPATCH_METHOD, { CComVariant(L"MinimizeRibbon") });
                pump(200);
            }
            unhideRibbonChildWindows(officeRoot);
            forceOfficeRelayout(officeRoot);
        } catch (...) {}
    }

    // Step 3: Last-resort Maximize -> Restore cycle to force Office 365 DirectUI non-client frame recalculation.
    if (!isRibbonActuallyVisible() && kind == OfficeKind::Word) {
        const RECT pr = computePopoutRect();
        const int popW = std::max(800, static_cast<int>(pr.right - pr.left));
        const int popH = std::max(500, static_cast<int>(pr.bottom - pr.top));
        ShowWindow(officeRoot, SW_MAXIMIZE);
        pump(150);
        ShowWindow(officeRoot, SW_RESTORE);
        SetWindowPos(officeRoot, HWND_TOP, pr.left, pr.top, popW, popH, SWP_FRAMECHANGED | SWP_SHOWWINDOW);
        unhideRibbonChildWindows(officeRoot);
        forceOfficeRelayout(officeRoot);
        pump(160);
    }

    try {
        if (!wasDirty && isDirty()) markDirty(false);
    } catch (...) {}
}

static void openSheetOrDeck(const std::wstring& input, CComPtr<IDispatch> docs, bool startAsPopout = false) {
    if (kind == OfficeKind::Excel) {
        CComVariant missing(DISP_E_PARAMNOTFOUND, VT_ERROR);
        callCom(application, L"Visible", DISPATCH_PROPERTYPUT, { CComVariant(false) });
        document = toDispatch(callCom(docs, L"Open", DISPATCH_METHOD, {
            CComVariant(input.c_str()), CComVariant(0), CComVariant(false),
            missing, missing, missing, CComVariant(true),
            missing, missing, missing, missing, missing, CComVariant(false)
        }));
    } else {
        document = toDispatch(callCom(docs, L"Open", DISPATCH_METHOD, {
            CComVariant(input.c_str()), CComVariant(0L), CComVariant(0L), CComVariant(-1L)
        }));
    }
    auto owner = toDispatch(callCom(document, L"Application", DISPATCH_PROPERTYGET));
    if (!sameObject(owner, application)) throw std::runtime_error("Foreign editor application identity");
    closeBootstrap();

    const auto search = findOwnedWindow(8000);
    auto model = nativeObjectModel(search.found);
    officeRoot = search.top;
    documentWindow = search.found;
    captureOriginalOfficeStyle(officeRoot);
    setWindowCloak(officeRoot, true);
    if (kind == OfficeKind::Excel) {
        callCom(model, L"WindowState", DISPATCH_PROPERTYPUT, { CComVariant(-4143L) });
        callCom(application, L"Visible", DISPATCH_PROPERTYPUT, { CComVariant(true) });
        ShowWindow(officeRoot, SW_SHOWNOACTIVATE);
    }
    pump(300);
    if (startAsPopout) {
        setWindowCloak(officeRoot, false);
        switchToPopout(true);
    } else {
        // Keep top-level borderless (no WS_CHILD!) so Excel/PowerPoint Ribbon stays 100% intact.
        applyBorderlessDockedStyle(ownerHostWindow);
        ShowWindow(officeRoot, SW_HIDE);
        setWindowCloak(officeRoot, false);
    }
    markDirty(false);
    emitEvent("document_opened", "\"officePid\":" + std::to_string(officePid));
}

static void openDocument(const std::wstring& input, bool startAsPopout = false) {
    if (document) throw std::runtime_error("Close the active document first");
    activeInput = input;
    const auto ext = expectedExtension();
    if (input.size() <= wcslen(ext) || _wcsicmp(input.c_str() + input.size() - wcslen(ext), ext) != 0) {
        throw std::runtime_error("File extension does not match the selected editor");
    }
    auto docs = toDispatch(callCom(application, collectionName(), DISPATCH_PROPERTYGET));
    if (kind != OfficeKind::Word) {
        openSheetOrDeck(input, docs, startAsPopout);
        return;
    }

    CComVariant missing(DISP_E_PARAMNOTFOUND, VT_ERROR);
    callCom(application, L"Visible", DISPATCH_PROPERTYPUT, { CComVariant(false) });
    // 12th arg (Visible) MUST be true (while Application.Visible is false + DWM-cloaked):
    // opening with Visible:=false creates a ribbonless headless Word window with docTop=0!
    document = toDispatch(callCom(docs, L"Open", DISPATCH_METHOD, {
        CComVariant(input.c_str()), CComVariant(false), CComVariant(false), CComVariant(false),
        missing, missing, missing, missing, missing, missing, missing, CComVariant(true)
    }));
    auto win = toDispatch(callCom(document, L"ActiveWindow", DISPATCH_PROPERTYGET));
    auto app = toDispatch(callCom(document, L"Application", DISPATCH_PROPERTYGET));
    if (!sameObject(application, app)) throw std::runtime_error("Foreign Word application identity");

    HWND docFrame = reinterpret_cast<HWND>(static_cast<LONG_PTR>(toLong(callCom(win, L"Hwnd", DISPATCH_PROPERTYGET))));
    DWORD pid = 0;
    GetWindowThreadProcessId(docFrame, &pid);
    if (pid != officePid) throw std::runtime_error("Foreign Word window PID");
    officeRoot = docFrame;
    for (HWND cand = GetParent(officeRoot); cand; cand = GetParent(officeRoot)) {
        GetWindowThreadProcessId(cand, &pid);
        if (pid != officePid) break;
        officeRoot = cand;
    }

    WindowSearch search;
    search.pid = officePid;
    EnumChildWindows(officeRoot, findDocumentChild, reinterpret_cast<LPARAM>(&search));
    if (!search.found) throw std::runtime_error("Owned Word document window missing");
    documentWindow = search.found;
    captureOriginalOfficeStyle(officeRoot);

    // Ensure non-tool overlapped window style + full window region BEFORE Application.Visible=true
    // so Word 365 always mounts MsoDockTop / Ribbon cleanly even if bootstrap HWND was reused.
    SetWindowRgn(officeRoot, nullptr, FALSE);
    SetWindowLongPtrW(officeRoot, GWL_STYLE, origOfficeStyle);
    SetWindowLongPtrW(officeRoot, GWL_EXSTYLE, origOfficeExStyle | WS_EX_LAYERED);
    startCloakGuard(officePid, false);
    setWindowCloak(officeRoot, true);
    // Keep on primary monitor (0,0,1000,820) for proper DPI/Ribbon layout, strictly at HWND_BOTTOM + alpha=0!
    SetWindowPos(officeRoot, HWND_BOTTOM, 0, 0, 1000, 820, SWP_FRAMECHANGED | SWP_NOACTIVATE);

    auto docView = toDispatch(callCom(win, L"View", DISPATCH_PROPERTYGET));
    callCom(docView, L"Type", DISPATCH_PROPERTYPUT, { CComVariant(3) }); // wdPrintView
    callCom(docView, L"FullScreen", DISPATCH_PROPERTYPUT, { CComVariant(false) });
    callCom(win, L"WindowState", DISPATCH_PROPERTYPUT, { CComVariant(0) });
    callCom(application, L"Visible", DISPATCH_PROPERTYPUT, { CComVariant(true) });
    callCom(win, L"Visible", DISPATCH_PROPERTYPUT, { CComVariant(true) });
    // Wait deterministically until Word finishes laying out its Ribbon (docTop > 80 & visible NetUIHWND) instead of a blind sleep!
    {
        ULONGLONG ribbonDeadline = GetTickCount64() + 2500;
        while (GetTickCount64() < ribbonDeadline) {
            if (getDocumentTopOffset() > 80 && getVisibleRibbonCount() >= 1) {
                break;
            }
            pump(30);
        }
    }

    try {
        auto bars = toDispatch(callCom(application, L"CommandBars", DISPATCH_PROPERTYGET));
        auto ribbon = toDispatch(callCom(bars, L"Item", DISPATCH_PROPERTYGET, { CComVariant(L"Ribbon") }));
        long ribbonHeight = toLong(callCom(ribbon, L"Height", DISPATCH_PROPERTYGET));
        if (ribbonHeight < 100) {
            callCom(win, L"ToggleRibbon", DISPATCH_METHOD);
            pump(200);
            ribbonHeight = toLong(callCom(ribbon, L"Height", DISPATCH_PROPERTYGET));
        }
        if (ribbonHeight < 100) {
            callCom(bars, L"ExecuteMso", DISPATCH_METHOD, { CComVariant(L"MinimizeRibbon") });
            pump(200);
        }
        if (getDocumentTopOffset() <= 80 || getVisibleRibbonCount() == 0) {
            unhideRibbonChildWindows(officeRoot);
            forceOfficeRelayout(officeRoot);
            pump(80);
        }
    } catch (...) {}

    if (startAsPopout) {
        // Direct popout: skip WS_POPUP borderless conversion completely so Word 365 keeps native non-client/Ribbon layout!
        stopCloakGuard();
        setWindowCloak(officeRoot, false);
        switchToPopout(true);
    } else {
        // Convert to borderless top-level WS_POPUP (never WS_CHILD, preserves Ribbon), hide, then stop cloakGuard.
        applyBorderlessDockedStyle(ownerHostWindow);
        ShowWindow(officeRoot, SW_HIDE);
        stopCloakGuard();
        setWindowCloak(officeRoot, false);
    }
    markDirty(false);
    emitEvent("document_opened", "\"officePid\":" + std::to_string(officePid));
}

// Deadlock-free Owned Borderless Docking & Pop-out

static RECT lastScreenRect = { 0, 0, 0, 0 };
static bool hasLastScreenRect = false;

static void dockAsOwnedOverlay(
    HWND targetOwner,
    const RECT& rawScreenRect,
    bool visible,
    int topInIframe = 0,
    int bottomInIframe = 0
) {
    if (!officeRoot || !IsWindow(officeRoot)) return;
    RECT screenRect = rawScreenRect;
    int w = screenRect.right - screenRect.left;
    int h = screenRect.bottom - screenRect.top;
    if (w < 80 || h < 80) {
        hideOfficeOverlay();
        return;
    }

    bool styleChanged = applyBorderlessDockedStyle(targetOwner);

    if (targetOwner && IsWindow(targetOwner)) {
        RECT ownerRect = {};
        if (getVisibleWindowRect(targetOwner, &ownerRect)) {
            const int ownerW = std::max(100, (int)(ownerRect.right - ownerRect.left));
            // Clamp strictly inside the visible IDE frame (and above the bottom status bar) so
            // browser zoom or DPI mismatches can NEVER push the native window outside the IDE!
            w = std::min(w, ownerW);
            int maxBottom = ownerRect.bottom - std::max(0, bottomInIframe);
            if (maxBottom < ownerRect.top + 80) maxBottom = ownerRect.bottom;
            h = std::min(h, std::max<int>(80, (int)(maxBottom - ownerRect.top)));
            if (screenRect.left + w > ownerRect.right) screenRect.left = ownerRect.right - w;
            if (screenRect.left < ownerRect.left) screenRect.left = ownerRect.left;
            if (screenRect.top + h > maxBottom) screenRect.top = std::max<int>((int)ownerRect.top, maxBottom - h);
            if (screenRect.top < ownerRect.top) screenRect.top = ownerRect.top;
            screenRect.right = screenRect.left + w;
            screenRect.bottom = screenRect.top + h;

            dockedLeftInset = screenRect.left - ownerRect.left;
            dockedRightInset = std::max(0, (int)(ownerRect.right - screenRect.right));
            dockedIframeTopInset = std::max(0, (int)((screenRect.top - topInIframe) - ownerRect.top));
            dockedIframeBottomInset = std::max(0, (int)(ownerRect.bottom - (screenRect.bottom + bottomInIframe)));
            dockedTopInIframe = topInIframe;
            dockedBottomInIframe = bottomInIframe;
            dockedWidth = w;
            dockedHeight = h;
            const double effDpr = (dockedCalibrationDpr > 0.25 && dockedCalibrationDpr <= 6.0)
                ? dockedCalibrationDpr
                : getWindowOsScale(targetOwner);
            dockedCalibrationDpr = effDpr;
            dockedBaseLeftCss = static_cast<double>(dockedLeftInset) / effDpr;
            dockedBaseRightCss = static_cast<double>(dockedRightInset) / effDpr;
            dockedBaseTopCss = static_cast<double>(dockedIframeTopInset) / effDpr;
            dockedBaseBottomCss = static_cast<double>(dockedIframeBottomInset) / effDpr;
            hasBaseCssInsets = true;
            // Side panes hug the right edge of the IDE window; anchor right so splitter drags never drift left!
            anchorRight = (dockedRightInset <= 80);
            hasDockedGeometry = true;
        }
    }

    lastScreenRect = screenRect;
    hasLastScreenRect = true;

    hostMode = HostMode::Docked;
    showRequested = visible;
    modalWatchOwner.store(ownerHostWindow);
    modalWatchEnabled.store(visible && ownerHostWindow && IsWindow(ownerHostWindow));
    if (visible) {
        lastUiHeartbeatTick = GetTickCount64();
        startupCloaking = false;
    }

    bool ownerMinimized = ownerHostWindow && IsWindow(ownerHostWindow) && (IsIconic(ownerHostWindow) || !IsWindowVisible(ownerHostWindow));
    if (visible && !ownerMinimized) {
        positionDockedWindow(screenRect.left, screenRect.top, w, h, styleChanged, true);
    } else {
        ShowWindow(officeRoot, SW_HIDE);
    }
}

static bool resizeDockedOverlay(int w, int h, int topInIframe, int bottomInIframe, bool visible, double newDpr = 0.0) {
    if (!officeRoot || !IsWindow(officeRoot)) return false;
    if (w < 80 || h < 80 || !visible) {
        hideOfficeOverlay();
        return true;
    }
    if (hasDockedGeometry && ownerHostWindow && IsWindow(ownerHostWindow)) {
        // Recompute insets from floating-point base CSS insets (zero cumulative rounding drift across Ctrl+/Ctrl-!).
        if (newDpr > 0.25 && newDpr <= 6.0 && std::fabs(newDpr - dockedCalibrationDpr) > 0.005) {
            if (hasBaseCssInsets) {
                dockedIframeTopInset = std::max(0, (int)std::lround(dockedBaseTopCss * newDpr));
                dockedIframeBottomInset = std::max(0, (int)std::lround(dockedBaseBottomCss * newDpr));
                dockedRightInset = std::max(0, (int)std::lround(dockedBaseRightCss * newDpr));
                dockedLeftInset = std::max(0, (int)std::lround(dockedBaseLeftCss * newDpr));
            } else if (dockedCalibrationDpr > 0.25) {
                double ratio = newDpr / dockedCalibrationDpr;
                dockedIframeTopInset = std::max(0, (int)std::lround(dockedIframeTopInset * ratio));
                dockedIframeBottomInset = std::max(0, (int)std::lround(dockedIframeBottomInset * ratio));
                dockedRightInset = std::max(0, (int)std::lround(dockedRightInset * ratio));
                dockedLeftInset = std::max(0, (int)std::lround(dockedLeftInset * ratio));
            }
            dockedCalibrationDpr = newDpr;
        }
        dockedWidth = w;
        dockedHeight = h;
        dockedTopInIframe = topInIframe;
        dockedBottomInIframe = bottomInIframe;
        hostMode = HostMode::Docked;
        showRequested = true;
        modalWatchOwner.store(ownerHostWindow);
        modalWatchEnabled.store(true);
        lastUiHeartbeatTick = GetTickCount64();
        startupCloaking = false;
        repositionOwnedFrame();
        return true;
    }
    if (hasLastScreenRect) {
        int right = lastScreenRect.right;
        int left = right - w;
        int top = lastScreenRect.top;
        lastScreenRect = { left, top, right, top + h };
        hostMode = HostMode::Docked;
        showRequested = true;
        lastUiHeartbeatTick = GetTickCount64();
        startupCloaking = false;
        bool styleChanged = applyBorderlessDockedStyle(nullptr);
        positionDockedWindow(left, top, w, h, styleChanged, true);
        return true;
    }
    // Zero-click initial auto-dock: anchor to the visible right/bottom edge of the host IDE window
    // using DWMWA_EXTENDED_FRAME_BOUNDS while respecting IDE tab bar height scaled by current DPR.
    HWND hostHwnd = findHostWindow(false);
    if (hostHwnd && IsWindow(hostHwnd)) {
        RECT ownerRect = {};
        if (getVisibleWindowRect(hostHwnd, &ownerRect)) {
            int ownerW = (int)(ownerRect.right - ownerRect.left);
            int ownerH = (int)(ownerRect.bottom - ownerRect.top);
            if (ownerW >= 200 && ownerH >= 200) {
                double effDpr = (newDpr > 0.25 && newDpr <= 6.0) ? newDpr : getWindowOsScale(hostHwnd);
                dockedCalibrationDpr = effDpr;
                const int estBottomChrome = (int)std::lround(4.0 * effDpr);
                const int minTopChrome = (int)std::lround(42.0 * effDpr);
                int clampedW = std::min(w, ownerW);
                int right = ownerRect.right;
                int left = std::max((int)ownerRect.left, right - clampedW);
                int bottom = ownerRect.bottom - estBottomChrome - std::max(0, bottomInIframe);
                int minTop = (int)ownerRect.top + minTopChrome + std::max(0, topInIframe);
                int top = std::max(minTop, bottom - h);
                int clampedH = std::max(80, bottom - top);
                RECT est = { left, top, left + clampedW, top + clampedH };
                dockAsOwnedOverlay(hostHwnd, est, true, topInIframe, bottomInIframe);
                return true;
            }
        }
    }
    return false;
}

static RECT computePopoutRect() {
    HWND hostHwnd = findHostWindow(false);
    RECT hostRc = {};
    if (hostHwnd && IsWindow(hostHwnd) && getVisibleWindowRect(hostHwnd, &hostRc)) {
        const int ownerW = static_cast<int>(hostRc.right - hostRc.left);
        const int ownerH = static_cast<int>(hostRc.bottom - hostRc.top);
        if (ownerW >= 900 && ownerH >= 500) {
            const double scale = getWindowOsScale(hostHwnd);
            const int topPad = static_cast<int>(std::lround(42.0 * scale));
            const int margin = static_cast<int>(std::lround(8.0 * scale));
            const int popW = std::clamp(ownerW / 2 - margin, 840, std::max(840, ownerW - 480));
            const int popH = std::max(520, ownerH - topPad - margin);
            const int popX = static_cast<int>(hostRc.right) - popW - margin;
            const int popY = static_cast<int>(hostRc.top) + topPad;
            return { popX, popY, popX + popW, popY + popH };
        }
    }
    RECT wa = {};
    if (SystemParametersInfoW(SPI_GETWORKAREA, 0, &wa, 0)) {
        const int waW = static_cast<int>(wa.right - wa.left);
        const int waH = static_cast<int>(wa.bottom - wa.top);
        const int popW = std::clamp(waW / 2 - 12, 900, 1500);
        const int popH = std::max(600, waH - 24);
        const int popX = static_cast<int>(wa.right) - popW - 12;
        const int popY = static_cast<int>(wa.top) + 12;
        return { popX, popY, popX + popW, popY + popH };
    }
    return { 120, 80, 1320, 900 };
}

static void switchToPopout(bool visible) {
    if (!officeRoot || !IsWindow(officeRoot)) return;
    unhookOwnerMove();
    modalWatchEnabled.store(false);
    ownerHasModalDialog.store(false);
    hideAgentOverlay();
    if (ownerHostWindow) {
        SetWindowLongPtrW(officeRoot, GWLP_HWNDPARENT, 0);
        ownerHostWindow = nullptr;
    }
    hasDockedGeometry = false;

    const bool alreadyVisiblePopout = (hostMode == HostMode::Popout && IsWindowVisible(officeRoot) && isRibbonActuallyVisible());
    if (visible && alreadyVisiblePopout) {
        showRequested = true;
        SetForegroundWindow(officeRoot);
        return;
    }

    const LONG_PTR targetStyle = hasOrigOfficeStyle
        ? origOfficeStyle
        : ((GetWindowLongPtrW(officeRoot, GWL_STYLE) & ~(WS_CHILD | WS_POPUP | WS_MINIMIZE | WS_MAXIMIZE)) |
           WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN | WS_CLIPSIBLINGS);
    const LONG_PTR targetExStyle = hasOrigOfficeStyle
        ? origOfficeExStyle
        : ((GetWindowLongPtrW(officeRoot, GWL_EXSTYLE) & ~(WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE | WS_EX_LAYERED)) |
           WS_EX_APPWINDOW);

    bool wasDirtyBeforePopout = lastDirty;
    if (!wasDirtyBeforePopout && document) {
        try { wasDirtyBeforePopout = isDirty(); } catch (...) {}
    }

    SetWindowLongPtrW(officeRoot, GWL_STYLE, targetStyle);
    SetWindowLongPtrW(officeRoot, GWL_EXSTYLE, targetExStyle);

    const RECT pr = computePopoutRect();
    const int popX = static_cast<int>(pr.left);
    const int popY = static_cast<int>(pr.top);
    const int popW = std::max(800, static_cast<int>(pr.right - pr.left));
    const int popH = std::max(500, static_cast<int>(pr.bottom - pr.top));

    hostMode = HostMode::Popout;
    showRequested = visible;
    if (visible) {
        startupCloaking = false;
        SetWindowRgn(officeRoot, nullptr, FALSE);
        setWindowCloak(officeRoot, false);
        SetWindowPos(officeRoot, HWND_TOP, popX, popY, popW, popH, SWP_FRAMECHANGED | SWP_SHOWWINDOW);
        ShowWindow(officeRoot, SW_SHOWNORMAL);
        SetForegroundWindow(officeRoot);
        pump(60);
        forceOfficeRelayout(officeRoot);
        ensureRibbonVisibleInPopout();
        if (!wasDirtyBeforePopout && document) {
            try { if (isDirty()) markDirty(false); } catch (...) {}
        }
    } else {
        SetWindowPos(officeRoot, HWND_TOP, popX, popY, popW, popH, SWP_FRAMECHANGED | SWP_NOACTIVATE);
        ShowWindow(officeRoot, SW_HIDE);
    }
}

// Document inspection & live COM editing (for AI agent)

// Zero-COM fast status (~0.05ms) for high-frequency resize/heartbeat ticks (never stalls on Word ComputeStatistics!).
static std::string fastStatsJson() {
    if (!document) return "{\"open\":false}";
    const char* modeStr = (hostMode == HostMode::Docked) ? "docked" : (hostMode == HostMode::Popout) ? "popout" : "hidden";
    std::ostringstream out;
    out << "{\"open\":true,\"dirty\":" << (lastDirty ? "true" : "false")
        << ",\"officePid\":" << officePid
        << ",\"mode\":" << quote(modeStr)
        << ",\"visible\":" << (officeRoot && IsWindowVisible(officeRoot) ? "true" : "false")
        << "}";
    return out.str();
}

static std::string statsJson() {
    if (!document) return "{\"open\":false}";
    const char* modeStr = (hostMode == HostMode::Docked) ? "docked" : (hostMode == HostMode::Popout) ? "popout" : "hidden";
    const int ribbonWindows = getVisibleRibbonCount();
    std::wstring winTitle;
    if (officeRoot && IsWindow(officeRoot)) {
        wchar_t tbuf[512] = {};
        int tlen = GetWindowTextW(officeRoot, tbuf, 512);
        if (tlen > 0) winTitle.assign(tbuf, static_cast<size_t>(tlen));
    }
    const bool dirtyNow = isDirty();
    std::ostringstream out;
    out << "{\"open\":true,\"dirty\":" << (dirtyNow ? "true" : "false")
        << ",\"officePid\":" << officePid
        << ",\"mode\":" << quote(modeStr)
        << ",\"visible\":" << (officeRoot && IsWindowVisible(officeRoot) ? "true" : "false")
        << ",\"windowTitle\":" << quote(utf8(winTitle))
        << ",\"visibleRibbonWindows\":" << ribbonWindows;

    if (kind == OfficeKind::Word) {
        try {
            auto bars = toDispatch(callCom(application, L"CommandBars", DISPATCH_PROPERTYGET));
            auto ribbon = toDispatch(callCom(bars, L"Item", DISPATCH_PROPERTYGET, { CComVariant(L"Ribbon") }));
            out << ",\"ribbonHeight\":" << toLong(callCom(ribbon, L"Height", DISPATCH_PROPERTYGET));
        } catch (...) {}
        if (officeRoot && documentWindow && IsWindow(documentWindow)) {
            RECT rr = {}, dr = {};
            GetWindowRect(officeRoot, &rr);
            GetWindowRect(documentWindow, &dr);
            out << ",\"documentTop\":" << (dr.top - rr.top);
        }
        for (auto name : { L"OMaths", L"Tables", L"InlineShapes", L"Shapes", L"Sections", L"Footnotes", L"Endnotes", L"Paragraphs" }) {
            try {
                auto list = toDispatch(callCom(document, name, DISPATCH_PROPERTYGET));
                out << "," << quote(utf8(name)) << ":" << toLong(callCom(list, L"Count", DISPATCH_PROPERTYGET));
            } catch (...) {}
        }
        try {
            out << ",\"pages\":" << toLong(callCom(document, L"ComputeStatistics", DISPATCH_METHOD, { CComVariant(2) }));
            if (!dirtyNow && isDirty()) {
                // ComputeStatistics(wdStatisticPages) triggers Word repagination which falsely sets Saved=false.
                setSavedFlag(document, true);
            }
        } catch (...) {}
        try {
            out << ",\"trackChanges\":" << (toBool(callCom(document, L"TrackRevisions", DISPATCH_PROPERTYGET)) ? "true" : "false");
        } catch (...) {}
        try {
            auto revs = toDispatch(callCom(document, L"Revisions", DISPATCH_PROPERTYGET));
            out << ",\"revisionsCount\":" << toLong(callCom(revs, L"Count", DISPATCH_PROPERTYGET));
        } catch (...) {}
    } else if (kind == OfficeKind::Excel) {
        try {
            auto sheets = toDispatch(callCom(document, L"Worksheets", DISPATCH_PROPERTYGET));
            long n = toLong(callCom(sheets, L"Count", DISPATCH_PROPERTYGET));
            out << ",\"sheets\":" << n << ",\"sheetNames\":[";
            for (long i = 1; i <= n; ++i) {
                auto s = toDispatch(callCom(sheets, L"Item", DISPATCH_PROPERTYGET, { CComVariant(i) }));
                if (i > 1) out << ",";
                out << quote(utf8(toWString(callCom(s, L"Name", DISPATCH_PROPERTYGET))));
            }
            out << "]";
            auto activeSheet = toDispatch(callCom(document, L"ActiveSheet", DISPATCH_PROPERTYGET));
            out << ",\"activeSheet\":" << quote(utf8(toWString(callCom(activeSheet, L"Name", DISPATCH_PROPERTYGET))));
        } catch (...) {}
    } else {
        try {
            auto slides = toDispatch(callCom(document, L"Slides", DISPATCH_PROPERTYGET));
            out << ",\"slides\":" << toLong(callCom(slides, L"Count", DISPATCH_PROPERTYGET));
        } catch (...) {}
    }
    out << "}";
    return out.str();
}

static std::string readSelectionJson() {
    if (!document) return "{\"open\":false,\"text\":\"\"}";
    if (kind == OfficeKind::Word) {
        auto sel = toDispatch(callCom(application, L"Selection", DISPATCH_PROPERTYGET));
        auto text = toWString(callCom(sel, L"Text", DISPATCH_PROPERTYGET));
        long start = toLong(callCom(sel, L"Start", DISPATCH_PROPERTYGET));
        long end = toLong(callCom(sel, L"End", DISPATCH_PROPERTYGET));
        return "{\"kind\":\"word\",\"start\":" + std::to_string(start) +
            ",\"end\":" + std::to_string(end) +
            ",\"text\":" + quote(utf8(text)) + "}";
    }
    if (kind == OfficeKind::Excel) {
        auto activeSheet = toDispatch(callCom(document, L"ActiveSheet", DISPATCH_PROPERTYGET));
        auto sheetName = toWString(callCom(activeSheet, L"Name", DISPATCH_PROPERTYGET));
        std::wstring addr;
        std::ostringstream text;
        try {
            auto sel = toDispatch(callCom(application, L"Selection", DISPATCH_PROPERTYGET));
            // Only Range selections expose Address/Rows/Columns (charts & shapes do not).
            addr = toWString(callCom(sel, L"Address", DISPATCH_PROPERTYGET));
            CComPtr<IDispatch> targetRange = sel;
            try {
                auto rowsObj = toDispatch(callCom(sel, L"Rows", DISPATCH_PROPERTYGET));
                auto colsObj = toDispatch(callCom(sel, L"Columns", DISPATCH_PROPERTYGET));
                long rawR = toLong(callCom(rowsObj, L"Count", DISPATCH_PROPERTYGET));
                long rawC = toLong(callCom(colsObj, L"Count", DISPATCH_PROPERTYGET));
                if (rawR > 50 || rawC > 20) {
                    auto used = toDispatch(callCom(activeSheet, L"UsedRange", DISPATCH_PROPERTYGET));
                    CComVariant inter = callCom(application, L"Intersect", DISPATCH_METHOD, {
                        CComVariant(static_cast<IDispatch*>(sel)),
                        CComVariant(static_cast<IDispatch*>(used))
                    });
                    if (inter.vt == VT_DISPATCH && inter.pdispVal) {
                        targetRange = inter.pdispVal;
                    }
                }
            } catch (...) {}

            auto rowsObj = toDispatch(callCom(targetRange, L"Rows", DISPATCH_PROPERTYGET));
            auto colsObj = toDispatch(callCom(targetRange, L"Columns", DISPATCH_PROPERTYGET));
            long rCount = std::min(50L, toLong(callCom(rowsObj, L"Count", DISPATCH_PROPERTYGET)));
            long cCount = std::min(20L, toLong(callCom(colsObj, L"Count", DISPATCH_PROPERTYGET)));
            for (long r = 1; r <= rCount; ++r) {
                if (r > 1) text << "\n";
                for (long c = 1; c <= cCount; ++c) {
                    if (c > 1) text << "\t";
                    auto cell = toDispatch(callCom(targetRange, L"Cells", DISPATCH_PROPERTYGET, { CComVariant(r), CComVariant(c) }));
                    auto cellTxt = toWString(callCom(cell, L"Text", DISPATCH_PROPERTYGET));
                    if (cellTxt.empty() || cellTxt.rfind(L"###", 0) == 0) {
                        cellTxt = toWString(callCom(cell, L"Value2", DISPATCH_PROPERTYGET));
                    }
                    text << utf8(cellTxt);
                }
            }
        } catch (...) {}
        return "{\"kind\":\"excel\",\"sheet\":" + quote(utf8(sheetName)) +
            ",\"address\":" + quote(utf8(addr)) +
            ",\"text\":" + quote(text.str()) + "}";
    }
    std::wstring text;
    long slideNum = 0;
    try {
        auto win = toDispatch(callCom(application, L"ActiveWindow", DISPATCH_PROPERTYGET));
        auto sel = toDispatch(callCom(win, L"Selection", DISPATCH_PROPERTYGET));
        try {
            auto sr = toDispatch(callCom(sel, L"SlideRange", DISPATCH_PROPERTYGET));
            slideNum = toLong(callCom(sr, L"SlideIndex", DISPATCH_PROPERTYGET));
        } catch (...) {}
        try {
            auto tr = toDispatch(callCom(sel, L"TextRange", DISPATCH_PROPERTYGET));
            text = toWString(callCom(tr, L"Text", DISPATCH_PROPERTYGET));
        } catch (...) {}
    } catch (...) {}
    return "{\"kind\":\"powerpoint\",\"slide\":" + std::to_string(slideNum) +
        ",\"text\":" + quote(utf8(text)) + "}";
}

static std::string readContentJson(size_t maxChars) {
    if (!document) return "{\"open\":false}";
    maxChars = std::clamp<size_t>(maxChars, 256, 200000);
    if (kind == OfficeKind::Word) {
        auto range = toDispatch(callCom(document, L"Content", DISPATCH_PROPERTYGET));
        auto text = toWString(callCom(range, L"Text", DISPATCH_PROPERTYGET));
        bool truncated = text.size() > maxChars;
        if (truncated) text.resize(maxChars);
        return "{\"kind\":\"word\",\"truncated\":" + std::string(truncated ? "true" : "false") +
            ",\"text\":" + quote(utf8(text)) + "}";
    }
    if (kind == OfficeKind::Excel) {
        auto activeSheet = toDispatch(callCom(document, L"ActiveSheet", DISPATCH_PROPERTYGET));
        auto sheetName = toWString(callCom(activeSheet, L"Name", DISPATCH_PROPERTYGET));
        auto used = toDispatch(callCom(activeSheet, L"UsedRange", DISPATCH_PROPERTYGET));
        auto usedAddr = toWString(callCom(used, L"Address", DISPATCH_PROPERTYGET));
        long startRow = toLong(callCom(used, L"Row", DISPATCH_PROPERTYGET));
        long startCol = toLong(callCom(used, L"Column", DISPATCH_PROPERTYGET));
        auto rowsObj = toDispatch(callCom(used, L"Rows", DISPATCH_PROPERTYGET));
        auto colsObj = toDispatch(callCom(used, L"Columns", DISPATCH_PROPERTYGET));
        long rTotal = toLong(callCom(rowsObj, L"Count", DISPATCH_PROPERTYGET));
        long cTotal = toLong(callCom(colsObj, L"Count", DISPATCH_PROPERTYGET));
        long rLim = std::min(100L, rTotal);
        long cLim = std::min(26L, cTotal);
        std::ostringstream out;
        out << "{\"kind\":\"excel\",\"sheet\":" << quote(utf8(sheetName))
            << ",\"address\":" << quote(utf8(usedAddr))
            << ",\"startRow\":" << startRow << ",\"startCol\":" << startCol
            << ",\"totalRows\":" << rTotal << ",\"totalCols\":" << cTotal
            << ",\"truncated\":" << ((rTotal > rLim || cTotal > cLim) ? "true" : "false")
            << ",\"rows\":[";
        for (long r = 1; r <= rLim; ++r) {
            if (r > 1) out << ",";
            out << "[";
            for (long c = 1; c <= cLim; ++c) {
                if (c > 1) out << ",";
                auto cell = toDispatch(callCom(used, L"Cells", DISPATCH_PROPERTYGET, { CComVariant(r), CComVariant(c) }));
                auto txt = toWString(callCom(cell, L"Text", DISPATCH_PROPERTYGET));
                if (txt.empty() || txt.rfind(L"###", 0) == 0) {
                    txt = toWString(callCom(cell, L"Value2", DISPATCH_PROPERTYGET));
                }
                out << quote(utf8(txt));
            }
            out << "]";
        }
        out << "]}";
        return out.str();
    }
    auto slides = toDispatch(callCom(document, L"Slides", DISPATCH_PROPERTYGET));
    long sCount = toLong(callCom(slides, L"Count", DISPATCH_PROPERTYGET));
    std::ostringstream out;
    out << "{\"kind\":\"powerpoint\",\"slides\":[";
    for (long i = 1; i <= sCount; ++i) {
        if (i > 1) out << ",";
        auto slide = toDispatch(callCom(slides, L"Item", DISPATCH_METHOD, { CComVariant(i) }));
        auto shapes = toDispatch(callCom(slide, L"Shapes", DISPATCH_PROPERTYGET));
        long shCount = toLong(callCom(shapes, L"Count", DISPATCH_PROPERTYGET));
        std::string combined;
        for (long j = 1; j <= shCount; ++j) {
            try {
                auto shape = toDispatch(callCom(shapes, L"Item", DISPATCH_METHOD, { CComVariant(j) }));
                if (!toBool(callCom(shape, L"HasTextFrame", DISPATCH_PROPERTYGET))) continue;
                auto tf = toDispatch(callCom(shape, L"TextFrame", DISPATCH_PROPERTYGET));
                if (!toBool(callCom(tf, L"HasText", DISPATCH_PROPERTYGET))) continue;
                auto tr = toDispatch(callCom(tf, L"TextRange", DISPATCH_PROPERTYGET));
                auto t = utf8(toWString(callCom(tr, L"Text", DISPATCH_PROPERTYGET)));
                if (!t.empty()) {
                    if (!combined.empty()) combined += "\n";
                    combined += t;
                }
            } catch (...) {}
        }
        out << "{\"index\":" << i << ",\"text\":" << quote(combined) << "}";
    }
    out << "]}";
    return out.str();
}

static void exportNativePdf(const std::wstring& outputPath) {
    if (!document) throw std::runtime_error("Document is not open");
    if (kind == OfficeKind::Word) {
        callCom(document, L"Repaginate", DISPATCH_METHOD);
        callCom(document, L"ExportAsFixedFormat", DISPATCH_METHOD, { CComVariant(outputPath.c_str()), CComVariant(17L) });
    } else if (kind == OfficeKind::Excel) {
        callCom(document, L"ExportAsFixedFormat", DISPATCH_METHOD, { CComVariant(0L), CComVariant(outputPath.c_str()) });
    } else {
        callCom(document, L"SaveCopyAs", DISPATCH_METHOD, { CComVariant(outputPath.c_str()), CComVariant(32L) });
    }
}

// Native PNG screenshot (WIC + PrintWindow, zero external deps)

static int parseHexColorToBgr(const std::string& hex) {
    std::string clean = hex;
    if (!clean.empty() && clean[0] == '#') clean = clean.substr(1);
    if (clean.size() != 6) return -1;
    for (char ch : clean) {
        if (!std::isxdigit(static_cast<unsigned char>(ch))) return -1;
    }
    int r = std::stoi(clean.substr(0, 2), nullptr, 16);
    int g = std::stoi(clean.substr(2, 2), nullptr, 16);
    int b = std::stoi(clean.substr(4, 2), nullptr, 16);
    return (int)RGB(r, g, b);
}

static std::vector<std::vector<std::wstring>> parseGridPayload(const std::wstring& raw) {
    std::vector<std::vector<std::wstring>> rows;
    if (raw.empty()) return rows;
    size_t rStart = 0;
    for (size_t i = 0; i <= raw.size(); ++i) {
        if (i == raw.size() || raw[i] == L'\x1E') {
            std::wstring rowStr = raw.substr(rStart, i - rStart);
            std::vector<std::wstring> cols;
            size_t cStart = 0;
            for (size_t j = 0; j <= rowStr.size(); ++j) {
                if (j == rowStr.size() || rowStr[j] == L'\x1F') {
                    cols.push_back(rowStr.substr(cStart, j - cStart));
                    cStart = j + 1;
                }
            }
            rows.push_back(std::move(cols));
            rStart = i + 1;
        }
    }
    return rows;
}

static void saveBitmapToPngWic(HBITMAP hbmp, const std::wstring& outPath) {
    CComPtr<IWICImagingFactory> factory;
    checkHr(CoCreateInstance(CLSID_WICImagingFactory, nullptr, CLSCTX_INPROC_SERVER, IID_PPV_ARGS(&factory)), "WIC factory");
    CComPtr<IWICBitmap> wicBmp;
    checkHr(factory->CreateBitmapFromHBITMAP(hbmp, nullptr, WICBitmapIgnoreAlpha, &wicBmp), "WIC CreateBitmapFromHBITMAP");
    CComPtr<IWICStream> stream;
    checkHr(factory->CreateStream(&stream), "WIC CreateStream");
    checkHr(stream->InitializeFromFilename(outPath.c_str(), GENERIC_WRITE), "WIC InitializeFromFilename");
    CComPtr<IWICBitmapEncoder> encoder;
    checkHr(factory->CreateEncoder(GUID_ContainerFormatPng, nullptr, &encoder), "WIC CreateEncoder");
    checkHr(encoder->Initialize(stream, WICBitmapEncoderNoCache), "WIC Encoder Initialize");
    CComPtr<IWICBitmapFrameEncode> frameEnc;
    checkHr(encoder->CreateNewFrame(&frameEnc, nullptr), "WIC CreateNewFrame");
    checkHr(frameEnc->Initialize(nullptr), "WIC Frame Initialize");
    UINT w = 0, h = 0;
    wicBmp->GetSize(&w, &h);
    checkHr(frameEnc->SetSize(w, h), "WIC SetSize");
    WICPixelFormatGUID fmt = GUID_WICPixelFormat24bppBGR;
    checkHr(frameEnc->SetPixelFormat(&fmt), "WIC SetPixelFormat");
    checkHr(frameEnc->WriteSource(wicBmp, nullptr), "WIC WriteSource");
    checkHr(frameEnc->Commit(), "WIC Frame Commit");
    checkHr(encoder->Commit(), "WIC Encoder Commit");
}

static std::string captureScreenshotJson(const std::wstring& outputPath, const std::string& area) {
    if (!document || !officeRoot || !IsWindow(officeRoot)) {
        throw std::runtime_error("No open document window available for screenshot");
    }
    HWND target = (area == "document" && documentWindow && IsWindow(documentWindow)) ? documentWindow : officeRoot;
    const bool wasHidden = !IsWindowVisible(officeRoot);
    if (wasHidden) {
        // Keep 2ms cloakGuard + HWND_BOTTOM active during hidden capture so Word 365 cannot flash!
        startCloakGuard(officePid, false);
        setWindowCloak(officeRoot, true);
        SetWindowPos(officeRoot, HWND_BOTTOM, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
        ShowWindow(officeRoot, SW_SHOWNOACTIVATE);
        pump(90);
    }

    RECT rc = {};
    if (!GetWindowRect(target, &rc)) {
        if (wasHidden) { ShowWindow(officeRoot, SW_HIDE); stopCloakGuard(); setWindowCloak(officeRoot, false); }
        throw std::runtime_error("Failed to query document window bounds");
    }
    int srcW = std::max(1, (int)(rc.right - rc.left));
    int srcH = std::max(1, (int)(rc.bottom - rc.top));

    HDC screenDC = GetDC(nullptr);
    HDC srcDC = CreateCompatibleDC(screenDC);
    HBITMAP srcBmp = CreateCompatibleBitmap(screenDC, srcW, srcH);
    HGDIOBJ oldSrc = SelectObject(srcDC, srcBmp);

    // Fill white background in case a corner has transparency.
    RECT fillR = { 0, 0, srcW, srcH };
    FillRect(srcDC, &fillR, (HBRUSH)GetStockObject(WHITE_BRUSH));

    // PW_RENDERFULLCONTENT (0x00000002) renders DirectUI / DWM surfaces cleanly even when occluded or alpha=0!
    BOOL captured = PrintWindow(target, srcDC, 0x00000002);
    if (!captured) captured = PrintWindow(target, srcDC, 0);
    if (!captured && !wasHidden) {
        captured = BitBlt(srcDC, 0, 0, srcW, srcH, screenDC, rc.left, rc.top, SRCCOPY | CAPTUREBLT);
    }

    if (wasHidden) {
        ShowWindow(officeRoot, SW_HIDE);
        stopCloakGuard();
        setWindowCloak(officeRoot, false);
    }

    int dstW = srcW;
    int dstH = srcH;
    HBITMAP finalBmp = srcBmp;
    HDC scaledDC = nullptr;
    HBITMAP scaledBmp = nullptr;
    HGDIOBJ oldScaled = nullptr;

    if (srcW > 1440) {
        dstW = 1440;
        dstH = std::max(1, (int)((long long)srcH * 1440 / srcW));
        scaledDC = CreateCompatibleDC(screenDC);
        scaledBmp = CreateCompatibleBitmap(screenDC, dstW, dstH);
        oldScaled = SelectObject(scaledDC, scaledBmp);
        SetStretchBltMode(scaledDC, HALFTONE);
        SetBrushOrgEx(scaledDC, 0, 0, nullptr);
        StretchBlt(scaledDC, 0, 0, dstW, dstH, srcDC, 0, 0, srcW, srcH, SRCCOPY);
        finalBmp = scaledBmp;
    }

    std::string errMsg;
    try {
        saveBitmapToPngWic(finalBmp, outputPath);
    } catch (const std::exception& e) {
        errMsg = e.what();
    }

    if (scaledDC) {
        SelectObject(scaledDC, oldScaled);
        DeleteObject(scaledBmp);
        DeleteDC(scaledDC);
    }
    SelectObject(srcDC, oldSrc);
    DeleteObject(srcBmp);
    DeleteDC(srcDC);
    ReleaseDC(nullptr, screenDC);

    if (!errMsg.empty()) throw std::runtime_error(errMsg);
    return "{\"captured\":true,\"width\":" + std::to_string(dstW) +
        ",\"height\":" + std::to_string(dstH) +
        ",\"area\":" + quote(area == "document" ? "document" : "window") + "}";
}

// Live Navigation (Word start/end/page/paragraph/find, Excel sheet/cell, PPT slide)

static void scrollWordRangeIntoView(IDispatch* rng) {
    if (!document || !rng || kind != OfficeKind::Word) return;
    try {
        auto win = toDispatch(callCom(document, L"ActiveWindow", DISPATCH_PROPERTYGET));
        callCom(win, L"ScrollIntoView", DISPATCH_METHOD, { CComVariant(rng), CComVariant(true) });
    } catch (...) {}
}

static std::vector<float> parseFloatCsv(const std::string& csv) {
    std::vector<float> out;
    std::stringstream ss(csv);
    std::string tok;
    while (std::getline(ss, tok, ',')) {
        size_t a = tok.find_first_not_of(" \t");
        if (a == std::string::npos) continue;
        size_t b = tok.find_last_not_of(" \t");
        try {
            float v = std::stof(tok.substr(a, b - a + 1));
            if (v > 0.0f) out.push_back(v);
        } catch (...) {}
    }
    return out;
}

static void applyWordTableColWidths(IDispatch* tbl, const std::vector<float>& widths) {
    if (!tbl || widths.empty()) return;
    auto colsObj = toDispatch(callCom(tbl, L"Columns", DISPATCH_PROPERTYGET));
    long colCount = toLong(callCom(colsObj, L"Count", DISPATCH_PROPERTYGET));
    if (colCount <= 0) return;
    try {
        callCom(tbl, L"AutoFitBehavior", DISPATCH_METHOD, { CComVariant(0L /*wdAutoFitFixed*/) });
    } catch (...) {}
    try {
        callCom(tbl, L"PreferredWidthType", DISPATCH_PROPERTYPUT, { CComVariant(2L /*wdPreferredWidthPercent*/) });
        callCom(tbl, L"PreferredWidth", DISPATCH_PROPERTYPUT, { CComVariant(100.0f) });
    } catch (...) {}
    long n = std::min<long>(colCount, (long)widths.size());
    for (long c = 1; c <= n; ++c) {
        try {
            auto col = toDispatch(callCom(colsObj, L"Item", DISPATCH_METHOD, { CComVariant(c) }));
            callCom(col, L"PreferredWidthType", DISPATCH_PROPERTYPUT, { CComVariant(2L /*wdPreferredWidthPercent*/) });
            callCom(col, L"PreferredWidth", DISPATCH_PROPERTYPUT, { CComVariant(widths[(size_t)(c - 1)]) });
        } catch (...) {}
    }
}

static void applyWordTableRowStyle(IDispatch* tbl, long rowIdx, int boldFlag, int bgBgr, int fgBgr, bool headingFormat) {
    if (!tbl || rowIdx < 1) return;
    auto rowsObj = toDispatch(callCom(tbl, L"Rows", DISPATCH_PROPERTYGET));
    long rowCount = toLong(callCom(rowsObj, L"Count", DISPATCH_PROPERTYGET));
    if (rowIdx > rowCount) throw std::runtime_error("Table row index out of range");
    auto row = toDispatch(callCom(rowsObj, L"Item", DISPATCH_METHOD, { CComVariant(rowIdx) }));
    if (headingFormat && rowIdx == 1) {
        try { callCom(row, L"HeadingFormat", DISPATCH_PROPERTYPUT, { CComVariant(-1L) }); } catch (...) {}
    }
    auto rowRng = toDispatch(callCom(row, L"Range", DISPATCH_PROPERTYGET));
    if (boldFlag == 0 || boldFlag == 1 || fgBgr >= 0) {
        auto font = toDispatch(callCom(rowRng, L"Font", DISPATCH_PROPERTYGET));
        if (boldFlag == 0 || boldFlag == 1) callCom(font, L"Bold", DISPATCH_PROPERTYPUT, { CComVariant(boldFlag == 1 ? -1L : 0L) });
        if (fgBgr >= 0) callCom(font, L"Color", DISPATCH_PROPERTYPUT, { CComVariant((long)fgBgr) });
    }
    if (bgBgr >= 0) {
        auto cells = toDispatch(callCom(row, L"Cells", DISPATCH_PROPERTYGET));
        long cellCount = toLong(callCom(cells, L"Count", DISPATCH_PROPERTYGET));
        for (long c = 1; c <= cellCount; ++c) {
            try {
                auto cell = toDispatch(callCom(cells, L"Item", DISPATCH_METHOD, { CComVariant(c) }));
                auto shading = toDispatch(callCom(cell, L"Shading", DISPATCH_PROPERTYGET));
                callCom(shading, L"BackgroundPatternColor", DISPATCH_PROPERTYPUT, { CComVariant((long)bgBgr) });
            } catch (...) {}
        }
    }
}

static std::string navigateJson(const std::string& target, const std::wstring& arg1, const std::wstring& arg2) {
    if (!document) throw std::runtime_error("Document is not open");
    if (kind == OfficeKind::Word) {
        auto win = toDispatch(callCom(document, L"ActiveWindow", DISPATCH_PROPERTYGET));
        auto sel = toDispatch(callCom(application, L"Selection", DISPATCH_PROPERTYGET));
        if (target == "start" || target == "end") {
            auto content = toDispatch(callCom(document, L"Content", DISPATCH_PROPERTYGET));
            auto dup = toDispatch(callCom(content, L"Duplicate", DISPATCH_PROPERTYGET));
            callCom(dup, L"Collapse", DISPATCH_METHOD, { CComVariant(target == "start" ? 1L /*wdCollapseStart*/ : 0L /*wdCollapseEnd*/) });
            callCom(dup, L"Select", DISPATCH_METHOD);
            scrollWordRangeIntoView(dup);
            long pageNum = 1;
            try { pageNum = toLong(callCom(dup, L"Information", DISPATCH_PROPERTYGET, { CComVariant(3L) })); } catch (...) {}
            return "{\"navigated\":true,\"kind\":\"word\",\"target\":" + quote(target) + ",\"page\":" + std::to_string(pageNum) + "}";
        }
        if (target == "page") {
            long pageNum = std::max(1L, (long)std::stol(arg1));
            callCom(sel, L"GoTo", DISPATCH_METHOD, { CComVariant(1L /*wdGoToPage*/), CComVariant(1L /*wdGoToAbsolute*/), CComVariant(pageNum) });
            auto rng = toDispatch(callCom(sel, L"Range", DISPATCH_PROPERTYGET));
            try { callCom(win, L"ScrollIntoView", DISPATCH_METHOD, { CComVariant(rng), CComVariant(true) }); } catch (...) {}
            long actualPage = pageNum;
            try { actualPage = toLong(callCom(sel, L"Information", DISPATCH_PROPERTYGET, { CComVariant(3L /*wdActiveEndPageNumber*/) })); } catch (...) {}
            return "{\"navigated\":true,\"kind\":\"word\",\"target\":\"page\",\"page\":" + std::to_string(actualPage) + "}";
        }
        if (target == "paragraph") {
            long idx = std::max(1L, (long)std::stol(arg1));
            auto paras = toDispatch(callCom(document, L"Paragraphs", DISPATCH_PROPERTYGET));
            long total = toLong(callCom(paras, L"Count", DISPATCH_PROPERTYGET));
            if (idx > total) idx = total;
            auto para = toDispatch(callCom(paras, L"Item", DISPATCH_METHOD, { CComVariant(idx) }));
            auto rng = toDispatch(callCom(para, L"Range", DISPATCH_PROPERTYGET));
            callCom(rng, L"Select", DISPATCH_METHOD);
            try { callCom(win, L"ScrollIntoView", DISPATCH_METHOD, { CComVariant(rng), CComVariant(true) }); } catch (...) {}
            auto txt = toWString(callCom(rng, L"Text", DISPATCH_PROPERTYGET));
            if (txt.size() > 240) txt.resize(240);
            return "{\"navigated\":true,\"kind\":\"word\",\"target\":\"paragraph\",\"paragraph\":" + std::to_string(idx) +
                ",\"totalParagraphs\":" + std::to_string(total) + ",\"text\":" + quote(utf8(txt)) + "}";
        }
        if (target == "find") {
            if (arg1.empty()) throw std::runtime_error("navigate find requires non-empty text");
            auto content = toDispatch(callCom(document, L"Content", DISPATCH_PROPERTYGET));
            auto dup = toDispatch(callCom(content, L"Duplicate", DISPATCH_PROPERTYGET));
            auto findObj = toDispatch(callCom(dup, L"Find", DISPATCH_PROPERTYGET));
            callCom(findObj, L"ClearFormatting", DISPATCH_METHOD);
            bool found = toBool(callCom(findObj, L"Execute", DISPATCH_METHOD, { CComVariant(arg1.c_str()) }));
            if (!found) {
                return "{\"navigated\":false,\"found\":false,\"kind\":\"word\",\"target\":\"find\"}";
            }
            callCom(dup, L"Select", DISPATCH_METHOD);
            try { callCom(win, L"ScrollIntoView", DISPATCH_METHOD, { CComVariant(dup), CComVariant(true) }); } catch (...) {}
            long pageNum = 1;
            try { pageNum = toLong(callCom(dup, L"Information", DISPATCH_PROPERTYGET, { CComVariant(3L) })); } catch (...) {}
            auto matched = toWString(callCom(dup, L"Text", DISPATCH_PROPERTYGET));
            return "{\"navigated\":true,\"found\":true,\"kind\":\"word\",\"target\":\"find\",\"page\":" + std::to_string(pageNum) +
                ",\"text\":" + quote(utf8(matched)) + "}";
        }
        throw std::runtime_error("Unsupported Word navigate target: " + target);
    }
    if (kind == OfficeKind::Excel) {
        CComPtr<IDispatch> sheet;
        if (target == "sheet") {
            auto sheets = toDispatch(callCom(document, L"Worksheets", DISPATCH_PROPERTYGET));
            sheet = toDispatch(callCom(sheets, L"Item", DISPATCH_PROPERTYGET, { CComVariant(arg1.c_str()) }));
            callCom(sheet, L"Activate", DISPATCH_METHOD);
            auto sName = toWString(callCom(sheet, L"Name", DISPATCH_PROPERTYGET));
            return "{\"navigated\":true,\"kind\":\"excel\",\"target\":\"sheet\",\"sheet\":" + quote(utf8(sName)) + "}";
        }
        if (target == "cell") {
            if (!arg1.empty()) {
                auto sheets = toDispatch(callCom(document, L"Worksheets", DISPATCH_PROPERTYGET));
                sheet = toDispatch(callCom(sheets, L"Item", DISPATCH_PROPERTYGET, { CComVariant(arg1.c_str()) }));
                callCom(sheet, L"Activate", DISPATCH_METHOD);
            } else {
                sheet = toDispatch(callCom(document, L"ActiveSheet", DISPATCH_PROPERTYGET));
            }
            auto range = toDispatch(callCom(sheet, L"Range", DISPATCH_PROPERTYGET, { CComVariant(arg2.c_str()) }));
            callCom(application, L"Goto", DISPATCH_METHOD, { CComVariant(range), CComVariant(true) });
            auto sName = toWString(callCom(sheet, L"Name", DISPATCH_PROPERTYGET));
            auto addr = toWString(callCom(range, L"Address", DISPATCH_PROPERTYGET));
            return "{\"navigated\":true,\"kind\":\"excel\",\"target\":\"cell\",\"sheet\":" + quote(utf8(sName)) +
                ",\"address\":" + quote(utf8(addr)) + "}";
        }
        throw std::runtime_error("Unsupported Excel navigate target: " + target);
    }
    if (target == "slide") {
        long slideNum = std::max(1L, (long)std::stol(arg1));
        auto slides = toDispatch(callCom(document, L"Slides", DISPATCH_PROPERTYGET));
        long total = toLong(callCom(slides, L"Count", DISPATCH_PROPERTYGET));
        if (slideNum > total) slideNum = total;
        auto win = toDispatch(callCom(application, L"ActiveWindow", DISPATCH_PROPERTYGET));
        auto view = toDispatch(callCom(win, L"View", DISPATCH_PROPERTYGET));
        callCom(view, L"GotoSlide", DISPATCH_METHOD, { CComVariant(slideNum) });
        return "{\"navigated\":true,\"kind\":\"powerpoint\",\"target\":\"slide\",\"slide\":" + std::to_string(slideNum) +
            ",\"totalSlides\":" + std::to_string(total) + "}";
    }
    throw std::runtime_error("Unsupported PowerPoint navigate target: " + target);
}

// Windows UI Automation (Ribbon tabs, buttons, and dialogs)

static std::string uiaControlTypeName(CONTROLTYPEID ct) {
    switch (ct) {
        case UIA_ButtonControlTypeId: return "Button";
        case UIA_TabItemControlTypeId: return "TabItem";
        case UIA_MenuItemControlTypeId: return "MenuItem";
        case UIA_SplitButtonControlTypeId: return "SplitButton";
        case UIA_ComboBoxControlTypeId: return "ComboBox";
        case UIA_CheckBoxControlTypeId: return "CheckBox";
        case UIA_RadioButtonControlTypeId: return "RadioButton";
        case UIA_EditControlTypeId: return "Edit";
        case UIA_ListItemControlTypeId: return "ListItem";
        case UIA_HyperlinkControlTypeId: return "Hyperlink";
        default: return "Control";
    }
}

static bool isInteractiveUiaType(CONTROLTYPEID ct) {
    return ct == UIA_ButtonControlTypeId || ct == UIA_TabItemControlTypeId ||
        ct == UIA_MenuItemControlTypeId || ct == UIA_SplitButtonControlTypeId ||
        ct == UIA_ComboBoxControlTypeId || ct == UIA_CheckBoxControlTypeId ||
        ct == UIA_RadioButtonControlTypeId || ct == UIA_EditControlTypeId ||
        ct == UIA_ListItemControlTypeId || ct == UIA_HyperlinkControlTypeId;
}

static std::wstring toLowerW(std::wstring s) {
    if (!s.empty()) CharLowerBuffW(s.data(), (DWORD)s.size());
    return s;
}

static CComPtr<IUIAutomation> getUia() {
    CComPtr<IUIAutomation> uia;
    checkHr(CoCreateInstance(CLSID_CUIAutomation, nullptr, CLSCTX_INPROC_SERVER, IID_PPV_ARGS(&uia)), "UI Automation init");
    return uia;
}

// Per Microsoft UIA threading rules, calling IUIAutomation methods (especially Select/Invoke/FindAll)
// from an STA thread that has a COM connection to the target process can deadlock on reentrancy.
// Run UIA work on an isolated MTA worker thread while pumping our STA message loop with a hard timeout!
template <typename Fn>
static std::string runOnUiaMtaThread(Fn&& fn, DWORD timeoutMs = 6000) {
    struct Shared {
        std::atomic<bool> done{ false };
        std::string result;
        std::string error;
    };
    auto shared = std::make_shared<Shared>();
    std::thread worker([shared, f = std::forward<Fn>(fn)]() mutable {
        HRESULT hr = CoInitializeEx(nullptr, COINIT_MULTITHREADED);
        try {
            shared->result = f();
        } catch (const std::exception& e) {
            shared->error = e.what();
        } catch (...) {
            shared->error = "Unknown UI Automation error";
        }
        if (SUCCEEDED(hr)) CoUninitialize();
        shared->done.store(true);
    });
    const ULONGLONG deadline = GetTickCount64() + timeoutMs;
    while (!shared->done.load() && GetTickCount64() < deadline) {
        pump(15);
    }
    if (shared->done.load()) {
        if (worker.joinable()) worker.join();
        if (!shared->error.empty()) throw std::runtime_error(shared->error);
        return shared->result;
    }
    worker.detach();
    throw std::runtime_error("UI Automation call timed out");
}

static std::string inspectUiJson(const std::wstring& filterText) {
    if (!document || !officeRoot || !IsWindow(officeRoot)) {
        throw std::runtime_error("No open document window available for UI inspection");
    }
    const bool wasHidden = !IsWindowVisible(officeRoot);
    if (wasHidden) {
        startCloakGuard(officePid, false);
        setWindowCloak(officeRoot, true);
        SetWindowPos(officeRoot, HWND_BOTTOM, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
        ShowWindow(officeRoot, SW_SHOWNOACTIVATE);
        pump(60);
    }
    RECT winRc = {};
    GetWindowRect(officeRoot, &winRc);

    std::string outJson;
    std::string errMsg;
    HWND targetRoot = officeRoot;
    try {
        outJson = runOnUiaMtaThread([targetRoot, winRc, filterText]() -> std::string {
            auto uia = getUia();
            CComPtr<IUIAutomationElement> root;
            checkHr(uia->ElementFromHandle(targetRoot, &root), "UIA ElementFromHandle");
            CComPtr<IUIAutomationCondition> cond;
            checkHr(uia->CreateTrueCondition(&cond), "UIA TrueCondition");
            CComPtr<IUIAutomationElementArray> arr;
            checkHr(root->FindAll(TreeScope_Descendants, cond, &arr), "UIA FindAll");

            int total = 0;
            if (arr) arr->get_Length(&total);
            const std::wstring filterLow = toLowerW(filterText);

            std::ostringstream out;
            out << "{\"windowWidth\":" << (winRc.right - winRc.left)
                << ",\"windowHeight\":" << (winRc.bottom - winRc.top)
                << ",\"elements\":[";
            int emitted = 0;
            const int maxEmit = 140;
            for (int i = 0; i < total && emitted < maxEmit; ++i) {
                CComPtr<IUIAutomationElement> el;
                if (FAILED(arr->GetElement(i, &el)) || !el) continue;
                CONTROLTYPEID ct = 0;
                el->get_CurrentControlType(&ct);
                if (!isInteractiveUiaType(ct)) continue;
                BOOL offscreen = FALSE;
                el->get_CurrentIsOffscreen(&offscreen);
                if (offscreen) continue;
                RECT r = {};
                if (FAILED(el->get_CurrentBoundingRectangle(&r))) continue;
                int ew = (int)(r.right - r.left);
                int eh = (int)(r.bottom - r.top);
                if (ew < 4 || eh < 4) continue;
                BSTR bName = nullptr;
                el->get_CurrentName(&bName);
                std::wstring name = bName ? std::wstring(bName, SysStringLen(bName)) : L"";
                if (bName) SysFreeString(bName);
                if (name.empty()) continue;
                if (!filterLow.empty() && toLowerW(name).find(filterLow) == std::wstring::npos) continue;

                int relCx = (int)((r.left + r.right) / 2 - winRc.left);
                int relCy = (int)((r.top + r.bottom) / 2 - winRc.top);

                bool toggled = false;
                CComPtr<IUIAutomationTogglePattern> tog;
                if (SUCCEEDED(el->GetCurrentPatternAs(UIA_TogglePatternId, IID_PPV_ARGS(&tog))) && tog) {
                    ToggleState ts = ToggleState_Off;
                    if (SUCCEEDED(tog->get_CurrentToggleState(&ts))) toggled = (ts == ToggleState_On);
                }

                if (emitted > 0) out << ",";
                out << "{\"name\":" << quote(utf8(name))
                    << ",\"type\":" << quote(uiaControlTypeName(ct))
                    << ",\"x\":" << relCx << ",\"y\":" << relCy
                    << ",\"w\":" << ew << ",\"h\":" << eh
                    << ",\"toggled\":" << (toggled ? "true" : "false") << "}";
                ++emitted;
            }
            out << "],\"count\":" << emitted << "}";
            return out.str();
        });
    } catch (const std::exception& e) {
        errMsg = e.what();
    }

    if (wasHidden) {
        ShowWindow(officeRoot, SW_HIDE);
        stopCloakGuard();
        setWindowCloak(officeRoot, false);
    }
    if (!errMsg.empty()) throw std::runtime_error(errMsg);
    return outJson;
}

static std::string invokeUiaElement(IUIAutomationElement* el, int absX, int absY) {
    CComPtr<IUIAutomationSelectionItemPattern> selPat;
    if (SUCCEEDED(el->GetCurrentPatternAs(UIA_SelectionItemPatternId, IID_PPV_ARGS(&selPat))) && selPat) {
        if (SUCCEEDED(selPat->Select())) return "uia-select";
    }
    CComPtr<IUIAutomationTogglePattern> togPat;
    if (SUCCEEDED(el->GetCurrentPatternAs(UIA_TogglePatternId, IID_PPV_ARGS(&togPat))) && togPat) {
        if (SUCCEEDED(togPat->Toggle())) return "uia-toggle";
    }
    CComPtr<IUIAutomationInvokePattern> invPat;
    if (SUCCEEDED(el->GetCurrentPatternAs(UIA_InvokePatternId, IID_PPV_ARGS(&invPat))) && invPat) {
        if (SUCCEEDED(invPat->Invoke())) return "uia-invoke";
    }
    CComPtr<IUIAutomationExpandCollapsePattern> expPat;
    if (SUCCEEDED(el->GetCurrentPatternAs(UIA_ExpandCollapsePatternId, IID_PPV_ARGS(&expPat))) && expPat) {
        ExpandCollapseState st = ExpandCollapseState_Collapsed;
        expPat->get_CurrentExpandCollapseState(&st);
        HRESULT hr = (st == ExpandCollapseState_Expanded) ? expPat->Collapse() : expPat->Expand();
        if (SUCCEEDED(hr)) return "uia-expand";
    }
    // Fallback: direct window message click at element center (no physical cursor hijack!)
    POINT pt = { absX, absY };
    HWND target = WindowFromPoint(pt);
    DWORD pid = 0;
    if (target) GetWindowThreadProcessId(target, &pid);
    if (!target || pid != officePid) target = officeRoot;
    POINT cli = pt;
    ScreenToClient(target, &cli);
    LPARAM lp = MAKELPARAM(cli.x, cli.y);
    PostMessageW(target, WM_LBUTTONDOWN, MK_LBUTTON, lp);
    Sleep(25);
    PostMessageW(target, WM_LBUTTONUP, 0, lp);
    return "wm-click";
}

static std::string clickUiJson(const std::wstring& targetName, int relX, int relY, const std::string& controlTypeFilter = "") {
    if (!document || !officeRoot || !IsWindow(officeRoot)) {
        throw std::runtime_error("No open document window available for UI click");
    }
    // Support background UIA clicks even when the user switched to another IDE tab without flashing.
    const bool wasHidden = !IsWindowVisible(officeRoot);
    if (wasHidden) {
        startCloakGuard(officePid, false);
        setWindowCloak(officeRoot, true);
        SetWindowPos(officeRoot, HWND_BOTTOM, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
        ShowWindow(officeRoot, SW_SHOWNOACTIVATE);
        pump(60);
    }
    struct RestoreHidden {
        bool active;
        ~RestoreHidden() {
            if (active && officeRoot && IsWindow(officeRoot)) {
                ShowWindow(officeRoot, SW_HIDE);
                stopCloakGuard();
                setWindowCloak(officeRoot, false);
            }
        }
    } guard{ wasHidden };

    RECT winRc = {};
    GetWindowRect(officeRoot, &winRc);

    struct ClickFound {
        bool found = false;
        std::wstring name;
        CONTROLTYPEID ct = UIA_ButtonControlTypeId;
        int absX = 0;
        int absY = 0;
    };
    auto located = std::make_shared<ClickFound>();
    located->name = targetName;
    located->absX = (int)winRc.left + relX;
    located->absY = (int)winRc.top + relY;

    std::string wantedTypeLow = controlTypeFilter;
    std::transform(wantedTypeLow.begin(), wantedTypeLow.end(), wantedTypeLow.begin(),
        [](unsigned char ch) { return (char)std::tolower(ch); });

    HWND targetRoot = officeRoot;
    DWORD targetPid = officePid;

    // Step 1 (MTA): locate the element cleanly without blocking STA
    runOnUiaMtaThread([targetRoot, targetPid, targetName, relX, relY, wantedTypeLow, located]() -> std::string {
        auto uia = getUia();
        if (!targetName.empty()) {
            CComPtr<IUIAutomationElement> root;
            checkHr(uia->ElementFromHandle(targetRoot, &root), "UIA ElementFromHandle");
            CComPtr<IUIAutomationCondition> cond;
            checkHr(uia->CreateTrueCondition(&cond), "UIA TrueCondition");
            CComPtr<IUIAutomationElementArray> arr;
            checkHr(root->FindAll(TreeScope_Descendants, cond, &arr), "UIA FindAll");

            const std::wstring needle = toLowerW(targetName);
            int total = 0;
            if (arr) arr->get_Length(&total);
            int bestScore = -1;
            for (int i = 0; i < total; ++i) {
                CComPtr<IUIAutomationElement> el;
                if (FAILED(arr->GetElement(i, &el)) || !el) continue;
                CONTROLTYPEID ct = 0;
                el->get_CurrentControlType(&ct);
                if (!isInteractiveUiaType(ct)) continue;
                if (!wantedTypeLow.empty()) {
                    std::string tn = uiaControlTypeName(ct);
                    std::transform(tn.begin(), tn.end(), tn.begin(),
                        [](unsigned char ch) { return (char)std::tolower(ch); });
                    if (tn != wantedTypeLow) continue;
                }
                BOOL off = FALSE;
                el->get_CurrentIsOffscreen(&off);
                if (off) continue;
                RECT r = {};
                if (FAILED(el->get_CurrentBoundingRectangle(&r)) || (r.right - r.left) < 4 || (r.bottom - r.top) < 4) continue;
                BSTR bName = nullptr;
                el->get_CurrentName(&bName);
                std::wstring name = bName ? std::wstring(bName, SysStringLen(bName)) : L"";
                if (bName) SysFreeString(bName);
                if (name.empty()) continue;
                std::wstring low = toLowerW(name);
                int score = -1;
                if (low == needle) score = 100;
                else if (low.find(needle) != std::wstring::npos) score = 50;
                if (score < 0) continue;
                if (ct == UIA_TabItemControlTypeId || ct == UIA_ButtonControlTypeId || ct == UIA_SplitButtonControlTypeId) score += 10;
                if (score > bestScore) {
                    bestScore = score;
                    located->found = true;
                    located->name = name;
                    located->ct = ct;
                    located->absX = (int)((r.left + r.right) / 2);
                    located->absY = (int)((r.top + r.bottom) / 2);
                }
            }
            if (!located->found) {
                throw std::runtime_error("UI element not found on visible Ribbon/window: " + utf8(targetName) +
                    (wantedTypeLow.empty() ? "" : (" (type=" + wantedTypeLow + ")")));
            }
        } else if (relX >= 0 && relY >= 0) {
            POINT pt = { located->absX, located->absY };
            CComPtr<IUIAutomationElement> el;
            if (SUCCEEDED(uia->ElementFromPoint(pt, &el)) && el) {
                int elPid = 0;
                el->get_CurrentProcessId(&elPid);
                if ((DWORD)elPid == targetPid) {
                    located->found = true;
                    BSTR bName = nullptr;
                    el->get_CurrentName(&bName);
                    if (bName) { located->name = std::wstring(bName, SysStringLen(bName)); SysFreeString(bName); }
                    el->get_CurrentControlType(&located->ct);
                }
            }
        } else {
            throw std::runtime_error("click-ui requires either element name or x,y coordinates");
        }
        return "";
    });

    // Step 2 (UI thread): animate blue vector cursor + click ripple when the window is visible to the user!
    const int finalRelX = located->absX - (int)winRc.left;
    const int finalRelY = located->absY - (int)winRc.top;
    if (!wasHidden) {
        std::wstring label = located->name.empty() ? L"Click UI" : (L"Click \"" + located->name + L"\"");
        animateAgentCursorTo(finalRelX, finalRelY, label, true);
        if (!agentOverlayActive) {
            throw std::runtime_error("USER_STOPPED: User clicked Stop inside DocPane");
        }
    }

    // Step 3 (MTA): activate via UIA pattern matching BOTH name AND exact ControlType (fixes TabItem vs Button collisions!)
    std::string method = runOnUiaMtaThread([targetRoot, targetPid, targetName, located]() -> std::string {
        auto uia = getUia();
        CComPtr<IUIAutomationElement> chosen;
        if (!targetName.empty()) {
            CComPtr<IUIAutomationElement> root;
            if (SUCCEEDED(uia->ElementFromHandle(targetRoot, &root)) && root) {
                CComPtr<IUIAutomationCondition> nameCond;
                CComPtr<IUIAutomationCondition> typeCond;
                CComPtr<IUIAutomationCondition> bothCond;
                CComVariant vName(located->name.c_str());
                CComVariant vType((long)located->ct);
                if (SUCCEEDED(uia->CreatePropertyCondition(UIA_NamePropertyId, vName, &nameCond)) && nameCond &&
                    SUCCEEDED(uia->CreatePropertyCondition(UIA_ControlTypePropertyId, vType, &typeCond)) && typeCond &&
                    SUCCEEDED(uia->CreateAndCondition(nameCond, typeCond, &bothCond)) && bothCond) {
                    CComPtr<IUIAutomationElementArray> matches;
                    if (SUCCEEDED(root->FindAll(TreeScope_Descendants, bothCond, &matches)) && matches) {
                        int n = 0;
                        matches->get_Length(&n);
                        long long bestDist = (1LL << 60);
                        for (int i = 0; i < n; ++i) {
                            CComPtr<IUIAutomationElement> cand;
                            if (FAILED(matches->GetElement(i, &cand)) || !cand) continue;
                            RECT r = {};
                            if (FAILED(cand->get_CurrentBoundingRectangle(&r))) continue;
                            long long cx = (r.left + r.right) / 2;
                            long long cy = (r.top + r.bottom) / 2;
                            long long d2 = (cx - located->absX) * (cx - located->absX) + (cy - located->absY) * (cy - located->absY);
                            if (d2 < bestDist) { bestDist = d2; chosen = cand; }
                        }
                    }
                }
            }
        }
        if (!chosen) {
            POINT pt = { located->absX, located->absY };
            CComPtr<IUIAutomationElement> ptEl;
            if (SUCCEEDED(uia->ElementFromPoint(pt, &ptEl)) && ptEl) {
                int p = 0;
                ptEl->get_CurrentProcessId(&p);
                if ((DWORD)p == targetPid) chosen = ptEl;
            }
        }
        if (chosen) {
            return invokeUiaElement(chosen, located->absX, located->absY);
        }
        POINT pt = { located->absX, located->absY };
        HWND target = WindowFromPoint(pt);
        DWORD pid = 0;
        if (target) GetWindowThreadProcessId(target, &pid);
        if (!target || pid != targetPid) target = targetRoot;
        POINT cli = pt;
        ScreenToClient(target, &cli);
        LPARAM lp = MAKELPARAM(cli.x, cli.y);
        PostMessageW(target, WM_LBUTTONDOWN, MK_LBUTTON, lp);
        Sleep(25);
        PostMessageW(target, WM_LBUTTONUP, 0, lp);
        return "wm-click";
    });
    pump(90);

    return "{\"clicked\":true,\"name\":" + quote(utf8(located->name)) +
        ",\"type\":" + quote(uiaControlTypeName(located->ct)) +
        ",\"method\":" + quote(method) +
        ",\"x\":" + std::to_string(finalRelX) +
        ",\"y\":" + std::to_string(finalRelY) + "}";
}

// Crash recovery & native dialogs

static std::wstring sessionDirForFile(const std::wstring& filePath) {
    // Sessions live at <filesRoot>\<sessionId>\... (optional r<N>\ subdirs for revision snapshots).
    // Always place native-recovery.json directly under <filesRoot>\<sessionId> so OfficeBroker discovers it.
    if (startsWithInsensitive(filePath, filesRoot + L"\\")) {
        const size_t baseLen = filesRoot.size() + 1;
        const size_t nextSlash = filePath.find(L'\\', baseLen);
        if (nextSlash != std::wstring::npos) {
            return filePath.substr(0, nextSlash);
        }
    }
    const size_t lastSlash = filePath.find_last_of(L'\\');
    return (lastSlash != std::wstring::npos) ? filePath.substr(0, lastSlash) : sessionRoot;
}

static void recoverDocument() {
    if (!document || !isDirty() || activeInput.empty()) return;
    const auto dir = sessionDirForFile(activeInput);
    const auto recovery = dir + L"\\native-crash-recovery-" + std::to_wstring(GetTickCount64()) + expectedExtension();
    internalSave = true;
    try { saveCopy(recovery); }
    catch (...) { internalSave = false; throw; }
    internalSave = false;
    const auto indexPath = dir + L"\\native-recovery.json";
    const auto temporary = indexPath + L".tmp";
    {
        std::ofstream index(temporary, std::ios::binary | std::ios::trunc);
        index << "{\"recovery\":" << quote(utf8(recovery)) << ",\"dirty\":true}";
        index.flush();
        if (!index) throw std::runtime_error("Recovery index write failed");
    }
    MoveFileExW(temporary.c_str(), indexPath.c_str(), MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH);
    emitEvent("pipe_loss_recovered");
}

static HWND dialogOwner() {
    if (officeRoot && IsWindow(officeRoot) && IsWindowVisible(officeRoot)) return officeRoot;
    return nullptr;
}

static std::string promptCloseJson(const std::wstring& docName) {
    HWND owner = dialogOwner();
    if (owner) SetForegroundWindow(owner);
    const bool isRu = (PRIMARYLANGID(GetUserDefaultUILanguage()) == LANG_RUSSIAN);
    const std::wstring display = docName.empty() ? (isRu ? L"документе" : L"document") : docName;
    const std::wstring title = isRu ? L"DocPane — Сохранение документа" : L"DocPane — Save Document";
    const std::wstring body = isRu
        ? (L"Сохранить изменения в «" + display + L"» перед закрытием?\n\nДа — сохранить и закрыть\nНет — не сохранять\nОтмена — продолжить работу")
        : (L"Save changes to \"" + display + L"\" before closing?\n\nYes — Save and close\nNo — Don't save\nCancel — Keep working");
    int rc = MessageBoxW(owner, body.c_str(), title.c_str(), MB_YESNOCANCEL | MB_ICONWARNING | MB_SETFOREGROUND);
    const char* choice = (rc == IDYES) ? "save" : (rc == IDNO) ? "discard" : "cancel";
    return std::string("{\"choice\":") + quote(choice) + "}";
}

static std::string promptSaveAsJson(const std::wstring& defaultPath, const std::wstring& rawExt) {
    HWND owner = dialogOwner();
    if (owner) SetForegroundWindow(owner);
    const bool isRu = (PRIMARYLANGID(GetUserDefaultUILanguage()) == LANG_RUSSIAN);

    std::wstring cleanExt = rawExt;
    while (!cleanExt.empty() && cleanExt.front() == L'.') cleanExt.erase(cleanExt.begin());
    cleanExt = toLowerW(cleanExt);
    if (cleanExt.empty()) {
        std::wstring exp = expectedExtension();
        if (!exp.empty() && exp.front() == L'.') exp.erase(exp.begin());
        cleanExt = exp;
    }

    std::wstring initialDir;
    std::wstring fileName = defaultPath;
    const size_t slash = defaultPath.find_last_of(L"\\/");
    if (slash != std::wstring::npos) {
        initialDir = defaultPath.substr(0, slash);
        fileName = defaultPath.substr(slash + 1);
    }
    if (fileName.empty()) fileName = L"document." + cleanExt;

    auto appendFilter = [](std::wstring& buf, const std::wstring& label, const std::wstring& pattern) {
        buf += label;
        buf.push_back(L'\0');
        buf += pattern;
        buf.push_back(L'\0');
    };
    std::wstring filter;
    if (cleanExt == L"docx") {
        appendFilter(filter, isRu ? L"Документ Word (*.docx)" : L"Word Document (*.docx)", L"*.docx");
    } else if (cleanExt == L"doc") {
        appendFilter(filter, isRu ? L"Документ Word 97-2003 (*.doc)" : L"Word 97-2003 Document (*.doc)", L"*.doc");
    } else if (cleanExt == L"xlsx") {
        appendFilter(filter, isRu ? L"Книга Excel (*.xlsx)" : L"Excel Workbook (*.xlsx)", L"*.xlsx");
    } else if (cleanExt == L"pptx") {
        appendFilter(filter, isRu ? L"Презентация PowerPoint (*.pptx)" : L"PowerPoint Presentation (*.pptx)", L"*.pptx");
    } else {
        appendFilter(filter, L"*." + cleanExt, L"*." + cleanExt);
    }
    appendFilter(filter, isRu ? L"Все файлы (*.*)" : L"All Files (*.*)", L"*.*");
    filter.push_back(L'\0');

    std::vector<wchar_t> fileBuf(32768, L'\0');
    const size_t copyLen = std::min(fileName.size(), fileBuf.size() - 1);
    std::copy_n(fileName.data(), copyLen, fileBuf.data());

    OPENFILENAMEW ofn = {};
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = owner;
    ofn.lpstrFilter = filter.c_str();
    ofn.nFilterIndex = 1;
    ofn.lpstrFile = fileBuf.data();
    ofn.nMaxFile = static_cast<DWORD>(fileBuf.size());
    ofn.lpstrInitialDir = initialDir.empty() ? nullptr : initialDir.c_str();
    ofn.lpstrDefExt = cleanExt.empty() ? nullptr : cleanExt.c_str();
    ofn.Flags = OFN_OVERWRITEPROMPT | OFN_PATHMUSTEXIST | OFN_NOCHANGEDIR | OFN_EXPLORER | OFN_HIDEREADONLY;

    if (GetSaveFileNameW(&ofn)) {
        std::wstring chosen(fileBuf.data());
        return "{\"cancelled\":false,\"path\":" + quote(utf8(chosen)) + "}";
    }
    return "{\"cancelled\":true,\"path\":\"\"}";
}

static std::string showMessageJson(const std::wstring& title, const std::wstring& body, const std::string& icon) {
    HWND owner = dialogOwner();
    if (owner) SetForegroundWindow(owner);
    UINT iconFlag = MB_ICONINFORMATION;
    if (icon == "error") iconFlag = MB_ICONERROR;
    else if (icon == "warning") iconFlag = MB_ICONWARNING;
    const std::wstring finalTitle = title.empty() ? L"DocPane" : title;
    MessageBoxW(owner, body.c_str(), finalTitle.c_str(), MB_OK | iconFlag | MB_SETFOREGROUND);
    return "{\"shown\":true}";
}

// Command dispatch

static std::string executeCommand(const std::vector<std::string>& a) {
    if (a.size() < 2) throw std::runtime_error("Invalid command");
    const auto& op = a[1];

    if (op == "attach-pointer" && (a.size() == 11 || a.size() == 12)) {
        const long long screenX = parseSignedInt(a[2]);
        const long long screenY = parseSignedInt(a[3]);
        const int offsetX = (int)parseSignedInt(a[4]);
        const int offsetY = (int)parseSignedInt(a[5]);
        const int slotW = (int)parseSignedInt(a[6]);
        const int slotH = (int)parseSignedInt(a[7]);
        const int topInIframe = (int)parseSignedInt(a[8]);
        const int bottomInIframe = (int)parseSignedInt(a[9]);
        const bool visible = a[10] == "1";
        double ptrDpr = 0.0;
        if (a.size() == 12 && !a[11].empty()) {
            try { ptrDpr = std::stod(a[11]); } catch (...) {}
        }

        POINT curPt = { 0, 0 };
        const bool hasCur = GetCursorPos(&curPt) != FALSE;
        HWND hostHwnd = hasCur ? findHostWindow(true, curPt) : nullptr;
        if (!hostHwnd) hostHwnd = findHostWindow(false);

        const double osScale = getWindowOsScale(hostHwnd);
        dockedCalibrationDpr = (ptrDpr > 0.25 && ptrDpr <= 6.0) ? ptrDpr : osScale;
        const long long candOsX = (long long)(screenX * osScale + (screenX >= 0 ? 0.5 : -0.5));
        const long long candOsY = (long long)(screenY * osScale + (screenY >= 0 ? 0.5 : -0.5));
        long long cursorPhysX = candOsX;
        long long cursorPhysY = candOsY;

        // Only use GetCursorPos to disambiguate osScale vs raw screenX when the physical mouse is
        // still near the event point (<= 60px). NEVER substitute curPt directly when the user has
        // already moved the mouse over to the chat pane, otherwise the Word window teleports.
        if (hasCur) {
            auto dist2 = [](long long ax, long long ay, const POINT& p) -> long long {
                long long dx = ax - p.x;
                long long dy = ay - p.y;
                return dx * dx + dy * dy;
            };
            const long long dOs = dist2(candOsX, candOsY, curPt);
            const long long dRaw = dist2(screenX, screenY, curPt);
            if (dRaw < dOs && dRaw <= 60LL * 60LL) {
                cursorPhysX = screenX;
                cursorPhysY = screenY;
            }
        }

        const int left = (int)(cursorPhysX - offsetX);
        const int top = (int)(cursorPhysY - offsetY);
        RECT sr = { left, top, left + slotW, top + slotH };
        if (!hostHwnd) {
            POINT mid = { (sr.left + sr.right) / 2, (sr.top + sr.bottom) / 2 };
            hostHwnd = findHostWindow(true, mid);
            if (!hostHwnd) hostHwnd = findHostWindow(false);
        }
        dockAsOwnedOverlay(hostHwnd, sr, visible, topInIframe, bottomInIframe);
        return "{\"attached\":true,\"method\":\"pointer-dpi-overlay\"}";
    }

    if (op == "attach-screen" && (a.size() == 7 || a.size() == 9)) {
        RECT sr = {
            (LONG)parseSignedInt(a[2]),
            (LONG)parseSignedInt(a[3]),
            (LONG)parseSignedInt(a[4]),
            (LONG)parseSignedInt(a[5])
        };
        bool visible = a[6] == "1";
        int topInIframe = (a.size() == 9) ? (int)parseSignedInt(a[7]) : 0;
        int bottomInIframe = (a.size() == 9) ? (int)parseSignedInt(a[8]) : 0;
        POINT mid = { (sr.left + sr.right) / 2, (sr.top + sr.bottom) / 2 };
        HWND hostHwnd = findHostWindow(true, mid);
        if (!hostHwnd) hostHwnd = findHostWindow(false);
        dockAsOwnedOverlay(hostHwnd, sr, visible, topInIframe, bottomInIframe);
        return "{\"attached\":true,\"method\":\"owned-overlay\"}";
    }

    if (op == "resize-docked" && (a.size() == 7 || a.size() == 8)) {
        int w = (int)parseSignedInt(a[2]);
        int h = (int)parseSignedInt(a[3]);
        int topInIframe = (int)parseSignedInt(a[4]);
        int bottomInIframe = (int)parseSignedInt(a[5]);
        bool visible = a[6] == "1";
        double newDpr = 0.0;
        if (a.size() == 8 && !a[7].empty()) {
            try { newDpr = std::stod(a[7]); } catch (...) {}
        }
        bool ok = resizeDockedOverlay(w, h, topInIframe, bottomInIframe, visible, newDpr);
        return std::string("{\"attached\":") + (ok ? "true" : "false") + ",\"method\":\"anchored-resize\"}";
    }

    if (op == "heartbeat" && a.size() == 3) {
        bool visible = a[2] == "1";
        hasReceivedHeartbeat = true;
        if (visible) {
            lastUiHeartbeatTick = GetTickCount64();
            if (hostMode == HostMode::Docked && hasDockedGeometry && !showRequested) {
                showRequested = true;
                repositionOwnedFrame();
            }
        } else if (hostMode == HostMode::Docked) {
            if (isOfficeForeground()) {
                lastUiHeartbeatTick = GetTickCount64();
            } else {
                hideOfficeOverlay();
            }
        }
        return fastStatsJson();
    }

    if (op == "popout" && a.size() == 3) {
        switchToPopout(a[2] == "1");
        return document ? statsJson() : "{\"mode\":\"popout\"}";
    }

    if (op == "prompt-close" && a.size() == 3) {
        return promptCloseJson(unhex(a[2]));
    }

    if (op == "prompt-save-as" && a.size() == 4) {
        return promptSaveAsJson(unhex(a[2]), unhex(a[3]));
    }

    if (op == "show-message" && a.size() == 5) {
        return showMessageJson(unhex(a[2]), unhex(a[3]), a[4]);
    }

    if (op == "hide" && a.size() == 2) {
        hideOfficeOverlay();
        if (hostMode == HostMode::Docked) hostMode = HostMode::Hidden;
        return "{}";
    }

    if (op == "open" && (a.size() == 4 || a.size() == 5)) {
        auto format = (int)parseUnsignedInt(a[3]);
        if ((kind == OfficeKind::Word && format != 0 && format != 16) ||
            (kind == OfficeKind::Excel && format != 51) ||
            (kind == OfficeKind::PowerPoint && format != 24)) {
            throw std::runtime_error("Unsupported format for selected editor");
        }
        const bool startAsPopout = (a.size() == 5 && a[4] == "popout");
        saveFormat = format;
        if (!application) startOffice();
        openDocument(scopedPath(a[2]), startAsPopout);
        return statsJson();
    }

    if (op == "state" && a.size() == 2) return statsJson();
    if (op == "read-selection" && a.size() == 2) return readSelectionJson();
    if (op == "read-content" && a.size() == 3) return readContentJson((size_t)parseUnsignedInt(a[2]));

    if (op == "edit-word-replace-selection" && a.size() == 3 && kind == OfficeKind::Word) {
        auto text = unhex(a[2]);
        auto sel = toDispatch(callCom(application, L"Selection", DISPATCH_PROPERTYGET));
        callCom(sel, L"Text", DISPATCH_PROPERTYPUT, { CComVariant(text.c_str()) });
        return statsJson();
    }

    if (op == "edit-word-insert-after" && a.size() == 3 && kind == OfficeKind::Word) {
        auto text = unhex(a[2]);
        auto content = toDispatch(callCom(document, L"Content", DISPATCH_PROPERTYGET));
        callCom(content, L"InsertAfter", DISPATCH_METHOD, { CComVariant(text.c_str()) });
        auto tail = toDispatch(callCom(document, L"Content", DISPATCH_PROPERTYGET));
        auto dup = toDispatch(callCom(tail, L"Duplicate", DISPATCH_PROPERTYGET));
        callCom(dup, L"Collapse", DISPATCH_METHOD, { CComVariant(0L /*wdCollapseEnd*/) });
        callCom(dup, L"Select", DISPATCH_METHOD);
        scrollWordRangeIntoView(dup);
        return statsJson();
    }

    if (op == "edit-word-type-text" && (a.size() == 3 || a.size() == 4) && kind == OfficeKind::Word) {
        auto text = unhex(a[2]);
        int delayMs = (a.size() == 4 && !a[3].empty()) ? std::clamp((int)parseSignedInt(a[3]), 0, 120) : 22;
        auto sel = toDispatch(callCom(application, L"Selection", DISPATCH_PROPERTYGET));
        const bool animate = (delayMs > 0 && officeRoot && IsWindowVisible(officeRoot));
        if (!animate || text.size() <= 8) {
            callCom(sel, L"TypeText", DISPATCH_METHOD, { CComVariant(text.c_str()) });
        } else {
            // Stream in natural human-like word/chunk bursts while pumping messages so Stop works mid-sentence!
            size_t pos = 0;
            while (pos < text.size()) {
                if (!agentOverlayActive) {
                    throw std::runtime_error("USER_STOPPED: User clicked Stop while typing");
                }
                size_t next = std::min(text.size(), pos + 6);
                while (next < text.size() && next < pos + 14 && text[next] != L' ' && text[next] != L'\n' && text[next] != L'\r') {
                    ++next;
                }
                if (next < text.size() && text[next] == L' ') ++next;
                std::wstring chunk = text.substr(pos, next - pos);
                callCom(sel, L"TypeText", DISPATCH_METHOD, { CComVariant(chunk.c_str()) });
                auto rng = toDispatch(callCom(sel, L"Range", DISPATCH_PROPERTYGET));
                scrollWordRangeIntoView(rng);
                pump((DWORD)delayMs);
                pos = next;
            }
        }
        auto rng = toDispatch(callCom(sel, L"Range", DISPATCH_PROPERTYGET));
        scrollWordRangeIntoView(rng);
        return statsJson();
    }

    if (op == "edit-word-clipboard" && a.size() == 3 && kind == OfficeKind::Word) {
        const auto& sub = a[2];
        auto sel = toDispatch(callCom(application, L"Selection", DISPATCH_PROPERTYGET));
        if (sub == "copy") {
            callCom(sel, L"Copy", DISPATCH_METHOD);
        } else if (sub == "paste") {
            callCom(sel, L"Paste", DISPATCH_METHOD);
        } else if (sub == "cut") {
            callCom(sel, L"Cut", DISPATCH_METHOD);
        } else if (sub == "undo") {
            callCom(document, L"Undo", DISPATCH_METHOD);
        } else if (sub == "redo") {
            callCom(document, L"Redo", DISPATCH_METHOD);
        } else {
            throw std::runtime_error("Unsupported clipboard/history op: " + sub);
        }
        try {
            auto rng = toDispatch(callCom(sel, L"Range", DISPATCH_PROPERTYGET));
            scrollWordRangeIntoView(rng);
        } catch (...) {}
        return statsJson();
    }

    if (op == "edit-word-revisions" && a.size() == 3 && kind == OfficeKind::Word) {
        const auto& sub = a[2];
        if (sub == "accept_all") {
            callCom(document, L"AcceptAllRevisions", DISPATCH_METHOD);
        } else if (sub == "reject_all") {
            callCom(document, L"RejectAllRevisions", DISPATCH_METHOD);
        } else {
            throw std::runtime_error("Unsupported revisions op: " + sub);
        }
        return statsJson();
    }

    if (op == "edit-word-insert-hyperlink" && a.size() == 5 && kind == OfficeKind::Word) {
        auto url = unhex(a[2]);
        auto displayText = unhex(a[3]);
        auto findText = unhex(a[4]);
        if (url.empty()) throw std::runtime_error("insert_hyperlink requires non-empty url");
        CComPtr<IDispatch> anchor;
        if (!findText.empty()) {
            auto content = toDispatch(callCom(document, L"Content", DISPATCH_PROPERTYGET));
            auto dup = toDispatch(callCom(content, L"Duplicate", DISPATCH_PROPERTYGET));
            auto findObj = toDispatch(callCom(dup, L"Find", DISPATCH_PROPERTYGET));
            callCom(findObj, L"ClearFormatting", DISPATCH_METHOD);
            if (!toBool(callCom(findObj, L"Execute", DISPATCH_METHOD, { CComVariant(findText.c_str()) }))) {
                throw std::runtime_error("Target text for hyperlink not found in document");
            }
            anchor = dup;
            if (displayText.empty()) displayText = findText;
        } else {
            auto sel = toDispatch(callCom(application, L"Selection", DISPATCH_PROPERTYGET));
            anchor = toDispatch(callCom(sel, L"Range", DISPATCH_PROPERTYGET));
            if (displayText.empty()) displayText = url;
        }
        CComVariant missing(DISP_E_PARAMNOTFOUND, VT_ERROR);
        auto links = toDispatch(callCom(document, L"Hyperlinks", DISPATCH_PROPERTYGET));
        callCom(links, L"Add", DISPATCH_METHOD, {
            CComVariant(anchor),
            CComVariant(url.c_str()),
            missing,
            missing,
            CComVariant(displayText.c_str())
        });
        scrollWordRangeIntoView(anchor);
        long count = toLong(callCom(links, L"Count", DISPATCH_PROPERTYGET));
        return "{\"hyperlinkAdded\":true,\"hyperlinksCount\":" + std::to_string(count) + ",\"dirty\":true}";
    }

    if (op == "edit-word-find-replace" && a.size() == 5 && kind == OfficeKind::Word) {
        auto findText = unhex(a[2]);
        auto replaceText = unhex(a[3]);
        long replaceMode = (a[4] == "1") ? 2L : 1L;
        auto content = toDispatch(callCom(document, L"Content", DISPATCH_PROPERTYGET));
        auto findObj = toDispatch(callCom(content, L"Find", DISPATCH_PROPERTYGET));
        callCom(findObj, L"ClearFormatting", DISPATCH_METHOD);
        auto replObj = toDispatch(callCom(findObj, L"Replacement", DISPATCH_PROPERTYGET));
        callCom(replObj, L"ClearFormatting", DISPATCH_METHOD);
        auto ok = toBool(callCom(findObj, L"Execute", DISPATCH_METHOD, {
            CComVariant(findText.c_str()),
            CComVariant(false),
            CComVariant(false),
            CComVariant(false),
            CComVariant(false),
            CComVariant(false),
            CComVariant(true),
            CComVariant(1L),
            CComVariant(false),
            CComVariant(replaceText.c_str()),
            CComVariant(replaceMode)
        }));
        return std::string("{\"replaced\":") + (ok ? "true" : "false") + ",\"dirty\":" + (isDirty() ? "true" : "false") + "}";
    }

    if (op == "edit-excel-set-cell" && a.size() == 5 && kind == OfficeKind::Excel) {
        auto sheetName = unhex(a[2]);
        auto cellRef = unhex(a[3]);
        auto val = unhex(a[4]);
        CComPtr<IDispatch> sheet;
        if (sheetName.empty()) {
            sheet = toDispatch(callCom(document, L"ActiveSheet", DISPATCH_PROPERTYGET));
        } else {
            auto sheets = toDispatch(callCom(document, L"Worksheets", DISPATCH_PROPERTYGET));
            sheet = toDispatch(callCom(sheets, L"Item", DISPATCH_PROPERTYGET, { CComVariant(sheetName.c_str()) }));
        }
        auto cell = toDispatch(callCom(sheet, L"Range", DISPATCH_PROPERTYGET, { CComVariant(cellRef.c_str()) }));
        callCom(cell, L"Formula", DISPATCH_PROPERTYPUT, { CComVariant(val.c_str()) });
        return statsJson();
    }

    if (op == "edit-ppt-replace-text" && a.size() == 5 && kind == OfficeKind::PowerPoint) {
        long slideIndex = (long)parseUnsignedInt(a[2]);
        auto findText = unhex(a[3]);
        auto replaceText = unhex(a[4]);
        auto slides = toDispatch(callCom(document, L"Slides", DISPATCH_PROPERTYGET));
        auto slide = toDispatch(callCom(slides, L"Item", DISPATCH_METHOD, { CComVariant(slideIndex) }));
        auto shapes = toDispatch(callCom(slide, L"Shapes", DISPATCH_PROPERTYGET));
        long count = toLong(callCom(shapes, L"Count", DISPATCH_PROPERTYGET));
        int replaced = 0;
        for (long i = 1; i <= count; ++i) {
            try {
                auto shape = toDispatch(callCom(shapes, L"Item", DISPATCH_METHOD, { CComVariant(i) }));
                if (!toBool(callCom(shape, L"HasTextFrame", DISPATCH_PROPERTYGET))) continue;
                auto tf = toDispatch(callCom(shape, L"TextFrame", DISPATCH_PROPERTYGET));
                if (!toBool(callCom(tf, L"HasText", DISPATCH_PROPERTYGET))) continue;
                auto tr = toDispatch(callCom(tf, L"TextRange", DISPATCH_PROPERTYGET));
                auto cur = toWString(callCom(tr, L"Text", DISPATCH_PROPERTYGET));
                size_t pos = cur.find(findText);
                if (pos != std::wstring::npos && !findText.empty()) {
                    while ((pos = cur.find(findText, pos)) != std::wstring::npos) {
                        cur.replace(pos, findText.size(), replaceText);
                        pos += replaceText.size();
                        ++replaced;
                    }
                    callCom(tr, L"Text", DISPATCH_PROPERTYPUT, { CComVariant(cur.c_str()) });
                }
            } catch (...) {}
        }
        return "{\"replacedCount\":" + std::to_string(replaced) + ",\"dirty\":" + (isDirty() ? "true" : "false") + "}";
    }

    if (op == "edit-ppt-add-textbox" && a.size() == 4 && kind == OfficeKind::PowerPoint) {
        long slideIndex = (long)parseUnsignedInt(a[2]);
        auto text = unhex(a[3]);
        auto slides = toDispatch(callCom(document, L"Slides", DISPATCH_PROPERTYGET));
        auto slide = toDispatch(callCom(slides, L"Item", DISPATCH_METHOD, { CComVariant(slideIndex) }));
        auto shapes = toDispatch(callCom(slide, L"Shapes", DISPATCH_PROPERTYGET));
        auto box = toDispatch(callCom(shapes, L"AddTextbox", DISPATCH_METHOD, {
            CComVariant(1L), CComVariant(40.0f), CComVariant(40.0f), CComVariant(520.0f), CComVariant(60.0f)
        }));
        auto tf = toDispatch(callCom(box, L"TextFrame", DISPATCH_PROPERTYGET));
        auto tr = toDispatch(callCom(tf, L"TextRange", DISPATCH_PROPERTYGET));
        callCom(tr, L"Text", DISPATCH_PROPERTYPUT, { CComVariant(text.c_str()) });
        return statsJson();
    }

    if (op == "export-pdf" && a.size() == 3) {
        exportNativePdf(scopedPath(a[2]));
        return "{\"exported\":true}";
    }

    if (op == "screenshot" && (a.size() == 3 || a.size() == 4)) {
        std::string area = (a.size() == 4) ? a[3] : "window";
        return captureScreenshotJson(scopedPath(a[2]), area);
    }

    if (op == "navigate" && a.size() == 5) {
        return navigateJson(a[2], unhex(a[3]), unhex(a[4]));
    }

    if (op == "inspect-ui" && (a.size() == 2 || a.size() == 3)) {
        return inspectUiJson(a.size() == 3 ? unhex(a[2]) : L"");
    }

    if (op == "click-ui" && (a.size() == 5 || a.size() == 6)) {
        return clickUiJson(unhex(a[2]), (int)parseSignedInt(a[3]), (int)parseSignedInt(a[4]), a.size() == 6 ? a[5] : "");
    }

    if (op == "agent-overlay" && a.size() == 7) {
        bool active = a[2] == "1";
        auto label = unhex(a[3]);
        int rx = (int)parseSignedInt(a[4]);
        int ry = (int)parseSignedInt(a[5]);
        bool pulse = a[6] == "1";
        agentOverlayActive = active;
        agentOverlayLabel = label;
        if (!active) {
            agentCursorX = -1;
            agentCursorY = -1;
            hideAgentOverlay();
        } else if (rx >= 0 && ry >= 0) {
            animateAgentCursorTo(rx, ry, label, pulse);
        } else {
            renderAgentOverlay();
        }
        return std::string("{\"active\":") + (active ? "true" : "false") + "}";
    }

    if (op == "edit-word-format-selection" && (a.size() == 10 || a.size() == 16) && kind == OfficeKind::Word) {
        auto sel = toDispatch(callCom(application, L"Selection", DISPATCH_PROPERTYGET));
        auto font = toDispatch(callCom(sel, L"Font", DISPATCH_PROPERTYGET));
        if (a[2] == "0" || a[2] == "1") callCom(font, L"Bold", DISPATCH_PROPERTYPUT, { CComVariant(a[2] == "1" ? -1L : 0L) });
        if (a[3] == "0" || a[3] == "1") callCom(font, L"Italic", DISPATCH_PROPERTYPUT, { CComVariant(a[3] == "1" ? -1L : 0L) });
        if (a[4] == "0" || a[4] == "1") callCom(font, L"Underline", DISPATCH_PROPERTYPUT, { CComVariant(a[4] == "1" ? 1L : 0L) });
        auto fontName = unhex(a[5]);
        if (!fontName.empty()) callCom(font, L"Name", DISPATCH_PROPERTYPUT, { CComVariant(fontName.c_str()) });
        if (!a[6].empty() && a[6] != "-1") {
            float pt = std::stof(a[6]);
            if (pt >= 4.0f && pt <= 200.0f) callCom(font, L"Size", DISPATCH_PROPERTYPUT, { CComVariant(pt) });
        }
        int bgr = parseHexColorToBgr(a[7]);
        if (bgr >= 0) callCom(font, L"Color", DISPATCH_PROPERTYPUT, { CComVariant((long)bgr) });
        auto pf = toDispatch(callCom(sel, L"ParagraphFormat", DISPATCH_PROPERTYGET));
        if (!a[8].empty()) {
            long al = -1;
            if (a[8] == "left") al = 0L;
            else if (a[8] == "center") al = 1L;
            else if (a[8] == "right") al = 2L;
            else if (a[8] == "justify") al = 3L;
            if (al >= 0) {
                callCom(pf, L"Alignment", DISPATCH_PROPERTYPUT, { CComVariant(al) });
            }
        }
        auto styleName = unhex(a[9]);
        if (!styleName.empty()) {
            callCom(sel, L"Style", DISPATCH_PROPERTYPUT, { CComVariant(styleName.c_str()) });
        }
        if (a.size() == 16) {
            if (a[10] == "0" || a[10] == "1") {
                callCom(pf, L"KeepWithNext", DISPATCH_PROPERTYPUT, { CComVariant(a[10] == "1" ? -1L : 0L) });
            }
            if (!a[11].empty() && a[11] != "-1") {
                float mult = std::stof(a[11]);
                if (mult >= 0.5f && mult <= 5.0f) {
                    callCom(pf, L"LineSpacingRule", DISPATCH_PROPERTYPUT, { CComVariant(5L /*wdLineSpaceMultiple*/) });
                    callCom(pf, L"LineSpacing", DISPATCH_PROPERTYPUT, { CComVariant(mult * 12.0f) });
                }
            }
            if (!a[12].empty() && a[12] != "-1") {
                float pt = std::stof(a[12]);
                if (pt >= 0.0f && pt <= 200.0f) callCom(pf, L"SpaceBefore", DISPATCH_PROPERTYPUT, { CComVariant(pt) });
            }
            if (!a[13].empty() && a[13] != "-1") {
                float pt = std::stof(a[13]);
                if (pt >= 0.0f && pt <= 200.0f) callCom(pf, L"SpaceAfter", DISPATCH_PROPERTYPUT, { CComVariant(pt) });
            }
            if (!a[14].empty() && a[14] != "-1") {
                float cm = std::stof(a[14]);
                if (cm >= -5.0f && cm <= 10.0f) callCom(pf, L"FirstLineIndent", DISPATCH_PROPERTYPUT, { CComVariant(cm * 28.3464567f) });
            }
            if (!a[15].empty()) {
                auto rng = toDispatch(callCom(sel, L"Range", DISPATCH_PROPERTYGET));
                auto lf = toDispatch(callCom(rng, L"ListFormat", DISPATCH_PROPERTYGET));
                if (a[15] == "numbered") callCom(lf, L"ApplyNumberDefault", DISPATCH_METHOD);
                else if (a[15] == "bullet") callCom(lf, L"ApplyBulletDefault", DISPATCH_METHOD);
                else if (a[15] == "none") callCom(lf, L"RemoveNumbers", DISPATCH_METHOD);
            }
        }
        try {
            auto rng = toDispatch(callCom(sel, L"Range", DISPATCH_PROPERTYGET));
            scrollWordRangeIntoView(rng);
        } catch (...) {}
        return statsJson();
    }

    if (op == "edit-word-add-comment" && a.size() == 4 && kind == OfficeKind::Word) {
        auto findText = unhex(a[2]);
        auto commentText = unhex(a[3]);
        CComPtr<IDispatch> targetRange;
        if (!findText.empty()) {
            auto content = toDispatch(callCom(document, L"Content", DISPATCH_PROPERTYGET));
            auto dup = toDispatch(callCom(content, L"Duplicate", DISPATCH_PROPERTYGET));
            auto findObj = toDispatch(callCom(dup, L"Find", DISPATCH_PROPERTYGET));
            callCom(findObj, L"ClearFormatting", DISPATCH_METHOD);
            if (!toBool(callCom(findObj, L"Execute", DISPATCH_METHOD, { CComVariant(findText.c_str()) }))) {
                throw std::runtime_error("Target text for comment not found in document");
            }
            targetRange = dup;
        } else {
            auto sel = toDispatch(callCom(application, L"Selection", DISPATCH_PROPERTYGET));
            targetRange = toDispatch(callCom(sel, L"Range", DISPATCH_PROPERTYGET));
        }
        auto comments = toDispatch(callCom(document, L"Comments", DISPATCH_PROPERTYGET));
        callCom(comments, L"Add", DISPATCH_METHOD, { CComVariant(targetRange), CComVariant(commentText.c_str()) });
        try {
            auto win = toDispatch(callCom(document, L"ActiveWindow", DISPATCH_PROPERTYGET));
            callCom(win, L"ScrollIntoView", DISPATCH_METHOD, { CComVariant(targetRange), CComVariant(true) });
        } catch (...) {}
        long count = toLong(callCom(comments, L"Count", DISPATCH_PROPERTYGET));
        return "{\"commentAdded\":true,\"commentsCount\":" + std::to_string(count) + ",\"dirty\":" + (isDirty() ? "true" : "false") + "}";
    }

    if (op == "edit-word-track-changes" && a.size() == 3 && kind == OfficeKind::Word) {
        bool enabled = a[2] == "1";
        callCom(document, L"TrackRevisions", DISPATCH_PROPERTYPUT, { CComVariant(enabled) });
        try { callCom(document, L"ShowRevisions", DISPATCH_PROPERTYPUT, { CComVariant(true) }); } catch (...) {}
        return std::string("{\"trackChanges\":") + (enabled ? "true" : "false") + "}";
    }

    if (op == "edit-word-insert-table" && (a.size() == 5 || a.size() == 9) && kind == OfficeKind::Word) {
        long rows = std::clamp<long>((long)parseUnsignedInt(a[2]), 1L, 100L);
        long cols = std::clamp<long>((long)parseUnsignedInt(a[3]), 1L, 30L);
        auto grid = parseGridPayload(unhex(a[4]));
        auto sel = toDispatch(callCom(application, L"Selection", DISPATCH_PROPERTYGET));
        auto rng = toDispatch(callCom(sel, L"Range", DISPATCH_PROPERTYGET));
        auto tables = toDispatch(callCom(document, L"Tables", DISPATCH_PROPERTYGET));
        auto tbl = toDispatch(callCom(tables, L"Add", DISPATCH_METHOD, { CComVariant(rng), CComVariant(rows), CComVariant(cols) }));
        try {
            auto borders = toDispatch(callCom(tbl, L"Borders", DISPATCH_PROPERTYGET));
            callCom(borders, L"Enable", DISPATCH_PROPERTYPUT, { CComVariant(1L) });
        } catch (...) {}
        for (long r = 0; r < rows && r < (long)grid.size(); ++r) {
            for (long c = 0; c < cols && c < (long)grid[r].size(); ++c) {
                auto cell = toDispatch(callCom(tbl, L"Cell", DISPATCH_METHOD, { CComVariant(r + 1L), CComVariant(c + 1L) }));
                auto cr = toDispatch(callCom(cell, L"Range", DISPATCH_PROPERTYGET));
                callCom(cr, L"Text", DISPATCH_PROPERTYPUT, { CComVariant(grid[r][c].c_str()) });
            }
        }
        if (a.size() == 9) {
            auto widths = parseFloatCsv(a[5]);
            if (!widths.empty()) {
                applyWordTableColWidths(tbl, widths);
            } else if (!a[6].empty()) {
                long beh = (a[6] == "content") ? 1L : (a[6] == "window") ? 2L : 0L;
                try { callCom(tbl, L"AutoFitBehavior", DISPATCH_METHOD, { CComVariant(beh) }); } catch (...) {}
            }
            int hBold = (a[7] == "1") ? 1 : (a[7] == "0") ? 0 : -1;
            int hBg = parseHexColorToBgr(a[8]);
            if (hBold >= 0 || hBg >= 0) {
                applyWordTableRowStyle(tbl, 1L, hBold, hBg, -1, true);
            }
        }
        try {
            auto tr = toDispatch(callCom(tbl, L"Range", DISPATCH_PROPERTYGET));
            scrollWordRangeIntoView(tr);
            auto after = toDispatch(callCom(tr, L"Duplicate", DISPATCH_PROPERTYGET));
            callCom(after, L"Collapse", DISPATCH_METHOD, { CComVariant(0L /*wdCollapseEnd*/) });
            callCom(after, L"Select", DISPATCH_METHOD);
        } catch (...) {}
        return statsJson();
    }

    if (op == "edit-word-table-edit" && a.size() == 13 && kind == OfficeKind::Word) {
        long tableIndex = std::max(1L, (long)parseUnsignedInt(a[2]));
        const auto& sub = a[3];
        long rowIdx = (long)parseSignedInt(a[4]);
        long colIdx = (long)parseSignedInt(a[5]);
        auto cellText = unhex(a[6]);
        auto valuesRaw = unhex(a[7]);
        auto colWidthsCsv = a[8];
        auto autoFitMode = a[9];
        int boldFlag = (a[10] == "1") ? 1 : (a[10] == "0") ? 0 : -1;
        int bgBgr = parseHexColorToBgr(a[11]);
        int fgBgr = parseHexColorToBgr(a[12]);

        auto tables = toDispatch(callCom(document, L"Tables", DISPATCH_PROPERTYGET));
        long tCount = toLong(callCom(tables, L"Count", DISPATCH_PROPERTYGET));
        if (tableIndex > tCount) throw std::runtime_error("Table index out of range");
        auto tbl = toDispatch(callCom(tables, L"Item", DISPATCH_METHOD, { CComVariant(tableIndex) }));

        if (sub == "add_row") {
            auto rowsObj = toDispatch(callCom(tbl, L"Rows", DISPATCH_PROPERTYGET));
            auto newRow = toDispatch(callCom(rowsObj, L"Add", DISPATCH_METHOD));
            auto cells = toDispatch(callCom(newRow, L"Cells", DISPATCH_PROPERTYGET));
            long cc = toLong(callCom(cells, L"Count", DISPATCH_PROPERTYGET));
            // Parse values separated by \x1f
            std::vector<std::wstring> vals;
            size_t start = 0;
            for (size_t i = 0; i <= valuesRaw.size(); ++i) {
                if (i == valuesRaw.size() || valuesRaw[i] == L'\x1f') {
                    vals.push_back(valuesRaw.substr(start, i - start));
                    start = i + 1;
                }
            }
            for (long c = 1; c <= cc && c <= (long)vals.size(); ++c) {
                auto cell = toDispatch(callCom(cells, L"Item", DISPATCH_METHOD, { CComVariant(c) }));
                auto cr = toDispatch(callCom(cell, L"Range", DISPATCH_PROPERTYGET));
                callCom(cr, L"Text", DISPATCH_PROPERTYPUT, { CComVariant(vals[(size_t)(c - 1)].c_str()) });
            }
        } else if (sub == "delete_row") {
            auto rowsObj = toDispatch(callCom(tbl, L"Rows", DISPATCH_PROPERTYGET));
            long rc = toLong(callCom(rowsObj, L"Count", DISPATCH_PROPERTYGET));
            long target = (rowIdx >= 1 && rowIdx <= rc) ? rowIdx : rc;
            auto row = toDispatch(callCom(rowsObj, L"Item", DISPATCH_METHOD, { CComVariant(target) }));
            callCom(row, L"Delete", DISPATCH_METHOD);
        } else if (sub == "set_cell") {
            if (rowIdx < 1 || colIdx < 1) throw std::runtime_error("set_cell requires 1-based row and col");
            auto cell = toDispatch(callCom(tbl, L"Cell", DISPATCH_METHOD, { CComVariant(rowIdx), CComVariant(colIdx) }));
            auto cr = toDispatch(callCom(cell, L"Range", DISPATCH_PROPERTYGET));
            callCom(cr, L"Text", DISPATCH_PROPERTYPUT, { CComVariant(cellText.c_str()) });
        } else if (sub == "set_col_widths") {
            auto widths = parseFloatCsv(colWidthsCsv);
            if (widths.empty()) throw std::runtime_error("set_col_widths requires positive numeric col_widths percentages");
            applyWordTableColWidths(tbl, widths);
        } else if (sub == "auto_fit") {
            long beh = (autoFitMode == "content") ? 1L : (autoFitMode == "fixed") ? 0L : 2L;
            callCom(tbl, L"AutoFitBehavior", DISPATCH_METHOD, { CComVariant(beh) });
        } else if (sub == "style_row") {
            long target = rowIdx >= 1 ? rowIdx : 1L;
            applyWordTableRowStyle(tbl, target, boldFlag, bgBgr, fgBgr, target == 1);
        } else {
            throw std::runtime_error("Unsupported table_edit op: " + sub);
        }

        try {
            auto tr = toDispatch(callCom(tbl, L"Range", DISPATCH_PROPERTYGET));
            scrollWordRangeIntoView(tr);
        } catch (...) {}
        return statsJson();
    }

    if (op == "edit-excel-set-range" && a.size() == 5 && kind == OfficeKind::Excel) {
        auto sheetName = unhex(a[2]);
        auto startCell = unhex(a[3]);
        auto grid = parseGridPayload(unhex(a[4]));
        CComPtr<IDispatch> sheet;
        if (sheetName.empty()) {
            sheet = toDispatch(callCom(document, L"ActiveSheet", DISPATCH_PROPERTYGET));
        } else {
            auto sheets = toDispatch(callCom(document, L"Worksheets", DISPATCH_PROPERTYGET));
            sheet = toDispatch(callCom(sheets, L"Item", DISPATCH_PROPERTYGET, { CComVariant(sheetName.c_str()) }));
        }
        auto anchor = toDispatch(callCom(sheet, L"Range", DISPATCH_PROPERTYGET, { CComVariant(startCell.c_str()) }));
        long row0 = toLong(callCom(anchor, L"Row", DISPATCH_PROPERTYGET));
        long col0 = toLong(callCom(anchor, L"Column", DISPATCH_PROPERTYGET));
        long written = 0;
        for (long r = 0; r < (long)grid.size(); ++r) {
            for (long c = 0; c < (long)grid[r].size(); ++c) {
                auto cell = toDispatch(callCom(sheet, L"Cells", DISPATCH_PROPERTYGET, { CComVariant(row0 + r), CComVariant(col0 + c) }));
                callCom(cell, L"Formula", DISPATCH_PROPERTYPUT, { CComVariant(grid[r][c].c_str()) });
                ++written;
            }
        }
        return "{\"writtenCells\":" + std::to_string(written) + ",\"dirty\":true}";
    }

    if (op == "edit-excel-format-range" && a.size() == 10 && kind == OfficeKind::Excel) {
        auto sheetName = unhex(a[2]);
        auto rangeRef = unhex(a[3]);
        CComPtr<IDispatch> sheet;
        if (sheetName.empty()) {
            sheet = toDispatch(callCom(document, L"ActiveSheet", DISPATCH_PROPERTYGET));
        } else {
            auto sheets = toDispatch(callCom(document, L"Worksheets", DISPATCH_PROPERTYGET));
            sheet = toDispatch(callCom(sheets, L"Item", DISPATCH_PROPERTYGET, { CComVariant(sheetName.c_str()) }));
        }
        auto range = toDispatch(callCom(sheet, L"Range", DISPATCH_PROPERTYGET, { CComVariant(rangeRef.c_str()) }));
        auto font = toDispatch(callCom(range, L"Font", DISPATCH_PROPERTYGET));
        if (a[4] == "0" || a[4] == "1") callCom(font, L"Bold", DISPATCH_PROPERTYPUT, { CComVariant(a[4] == "1") });
        if (a[5] == "0" || a[5] == "1") callCom(font, L"Italic", DISPATCH_PROPERTYPUT, { CComVariant(a[5] == "1") });
        int fg = parseHexColorToBgr(a[6]);
        if (fg >= 0) callCom(font, L"Color", DISPATCH_PROPERTYPUT, { CComVariant((long)fg) });
        int bg = parseHexColorToBgr(a[7]);
        if (bg >= 0) {
            auto interior = toDispatch(callCom(range, L"Interior", DISPATCH_PROPERTYGET));
            callCom(interior, L"Color", DISPATCH_PROPERTYPUT, { CComVariant((long)bg) });
        }
        auto numFmt = unhex(a[8]);
        if (!numFmt.empty()) callCom(range, L"NumberFormat", DISPATCH_PROPERTYPUT, { CComVariant(numFmt.c_str()) });
        if (a[9] == "1") {
            auto cols = toDispatch(callCom(range, L"EntireColumn", DISPATCH_PROPERTYGET));
            callCom(cols, L"AutoFit", DISPATCH_METHOD);
        }
        return "{\"formatted\":true,\"dirty\":true}";
    }

    if (op == "edit-ppt-add-slide" && a.size() == 4 && kind == OfficeKind::PowerPoint) {
        auto titleText = unhex(a[2]);
        auto bodyText = unhex(a[3]);
        auto slides = toDispatch(callCom(document, L"Slides", DISPATCH_PROPERTYGET));
        long nextIdx = toLong(callCom(slides, L"Count", DISPATCH_PROPERTYGET)) + 1L;
        auto slide = toDispatch(callCom(slides, L"Add", DISPATCH_METHOD, { CComVariant(nextIdx), CComVariant(2L /*ppLayoutText*/) }));
        auto shapes = toDispatch(callCom(slide, L"Shapes", DISPATCH_PROPERTYGET));
        try {
            if (!titleText.empty()) {
                auto titleShape = toDispatch(callCom(shapes, L"Title", DISPATCH_PROPERTYGET));
                auto tf = toDispatch(callCom(titleShape, L"TextFrame", DISPATCH_PROPERTYGET));
                auto tr = toDispatch(callCom(tf, L"TextRange", DISPATCH_PROPERTYGET));
                callCom(tr, L"Text", DISPATCH_PROPERTYPUT, { CComVariant(titleText.c_str()) });
            }
        } catch (...) {}
        try {
            if (!bodyText.empty()) {
                auto phs = toDispatch(callCom(shapes, L"Placeholders", DISPATCH_PROPERTYGET));
                if (toLong(callCom(phs, L"Count", DISPATCH_PROPERTYGET)) >= 2) {
                    auto bodyShape = toDispatch(callCom(phs, L"Item", DISPATCH_METHOD, { CComVariant(2L) }));
                    auto tf = toDispatch(callCom(bodyShape, L"TextFrame", DISPATCH_PROPERTYGET));
                    auto tr = toDispatch(callCom(tf, L"TextRange", DISPATCH_PROPERTYGET));
                    callCom(tr, L"Text", DISPATCH_PROPERTYPUT, { CComVariant(bodyText.c_str()) });
                }
            }
        } catch (...) {}
        try {
            auto win = toDispatch(callCom(application, L"ActiveWindow", DISPATCH_PROPERTYGET));
            auto view = toDispatch(callCom(win, L"View", DISPATCH_PROPERTYGET));
            callCom(view, L"GotoSlide", DISPATCH_METHOD, { CComVariant(nextIdx) });
        } catch (...) {}
        return "{\"slideAdded\":" + std::to_string(nextIdx) + ",\"dirty\":true}";
    }

    if (op == "edit-ppt-set-notes" && a.size() == 4 && kind == OfficeKind::PowerPoint) {
        long slideIdx = (long)parseUnsignedInt(a[2]);
        auto notesText = unhex(a[3]);
        auto slides = toDispatch(callCom(document, L"Slides", DISPATCH_PROPERTYGET));
        auto slide = toDispatch(callCom(slides, L"Item", DISPATCH_METHOD, { CComVariant(slideIdx) }));
        auto notesPage = toDispatch(callCom(slide, L"NotesPage", DISPATCH_PROPERTYGET));
        auto shapes = toDispatch(callCom(notesPage, L"Shapes", DISPATCH_PROPERTYGET));
        auto phs = toDispatch(callCom(shapes, L"Placeholders", DISPATCH_PROPERTYGET));
        auto notesBox = toDispatch(callCom(phs, L"Item", DISPATCH_METHOD, { CComVariant(2L) }));
        auto tf = toDispatch(callCom(notesBox, L"TextFrame", DISPATCH_PROPERTYGET));
        auto tr = toDispatch(callCom(tf, L"TextRange", DISPATCH_PROPERTYGET));
        callCom(tr, L"Text", DISPATCH_PROPERTYPUT, { CComVariant(notesText.c_str()) });
        return "{\"notesUpdated\":true,\"slide\":" + std::to_string(slideIdx) + ",\"dirty\":true}";
    }

    if (op == "snapshot" && a.size() == 4) {
        auto output = scopedPath(a[2]);
        bool keepDirty = a[3] == "1";
        freezeFrame(true);
        internalSave = true;
        try {
            saveCopy(output);
            markDirty(keepDirty);
            internalSave = false;
        } catch (...) {
            internalSave = false;
            freezeFrame(false);
            throw;
        }
        return "{\"written\":true}";
    }

    if (op == "save-ack" && a.size() == 3) {
        markDirty(a[2] != "1");
        freezeFrame(false);
        return "{}";
    }

    if (op == "close" && a.size() == 3) {
        closeDocument(a[2] == "discard");
        stopOffice();
        return "{}";
    }

    if (op == "quit" && a.size() == 2) {
        if (document && isDirty()) throw std::runtime_error("Unsaved document: quit refused");
        closeDocument(false);
        PostMessageW(frame, WM_CLOSE, 0, 0);
        return "{}";
    }

    throw std::runtime_error("Unknown native host command: " + op);
}

static void startModalWatcher() {
    if (modalWatcherRunning.exchange(true)) return;
    modalWatcherThread = std::thread([]() {
        HRESULT hrCo = CoInitializeEx(nullptr, COINIT_MULTITHREADED);
        CComPtr<IUIAutomation> uia;
        CComPtr<IUIAutomationCondition> modalCond;
        if (SUCCEEDED(CoCreateInstance(CLSID_CUIAutomation, nullptr, CLSCTX_INPROC_SERVER, IID_PPV_ARGS(&uia))) && uia) {
            CComPtr<IUIAutomationCondition> cDialog;
            CComPtr<IUIAutomationCondition> cRoleDialog;
            CComPtr<IUIAutomationCondition> cRoleAlert;
            CComVariant vTrue(true);
            CComVariant vRole1(L"dialog");
            CComVariant vRole2(L"alertdialog");
            uia->CreatePropertyCondition(UIA_IsDialogPropertyId, vTrue, &cDialog);
            uia->CreatePropertyCondition(UIA_AriaRolePropertyId, vRole1, &cRoleDialog);
            uia->CreatePropertyCondition(UIA_AriaRolePropertyId, vRole2, &cRoleAlert);
            if (cRoleDialog && cRoleAlert) {
                CComPtr<IUIAutomationCondition> cRoles;
                if (SUCCEEDED(uia->CreateOrCondition(cRoleDialog, cRoleAlert, &cRoles)) && cRoles) {
                    if (cDialog) uia->CreateOrCondition(cDialog, cRoles, &modalCond);
                    else modalCond = cRoles;
                }
            } else if (cDialog) {
                modalCond = cDialog;
            }
        }

        bool lastModal = false;
        while (modalWatcherRunning.load()) {
            Sleep(220);
            if (!uia || !modalCond || !modalWatchEnabled.load()) {
                if (lastModal) {
                    lastModal = false;
                    ownerHasModalDialog.store(false);
                }
                continue;
            }
            HWND owner = modalWatchOwner.load();
            if (!owner || !IsWindow(owner) || IsIconic(owner) || !IsWindowVisible(owner)) {
                continue;
            }
            bool foundModal = false;
            try {
                RECT ownerRc = {};
                getVisibleWindowRect(owner, &ownerRc);
                RECT officeRc = {};
                {
                    std::lock_guard<std::mutex> lk(modalRectMutex);
                    officeRc = modalWatchOfficeRect;
                }
                CComPtr<IUIAutomationElement> root;
                if (SUCCEEDED(uia->ElementFromHandle(owner, &root)) && root) {
                    CComPtr<IUIAutomationElementArray> arr;
                    if (SUCCEEDED(root->FindAll(TreeScope_Descendants, modalCond, &arr)) && arr) {
                        int n = 0;
                        arr->get_Length(&n);
                        for (int i = 0; i < n; ++i) {
                            CComPtr<IUIAutomationElement> el;
                            if (FAILED(arr->GetElement(i, &el)) || !el) continue;
                            BOOL off = FALSE;
                            el->get_CurrentIsOffscreen(&off);
                            if (off) continue;
                            RECT r = {};
                            if (FAILED(el->get_CurrentBoundingRectangle(&r))) continue;
                            int rw = (int)(r.right - r.left);
                            int rh = (int)(r.bottom - r.top);
                            if (rw < 120 || rh < 70) continue;
                            // Ignore full-window containers; target actual popup/modal dialogs intersecting Office!
                            int ow = (int)(ownerRc.right - ownerRc.left);
                            int oh = (int)(ownerRc.bottom - ownerRc.top);
                            if (rw > ow - 40 && rh > oh - 40) continue;
                            const bool intersectsOffice =
                                (r.right > officeRc.left - 30) &&
                                (r.left < officeRc.right + 30) &&
                                (r.bottom > officeRc.top - 30) &&
                                (r.top < officeRc.bottom + 30);
                            if (intersectsOffice) {
                                foundModal = true;
                                break;
                            }
                        }
                    }
                }
            } catch (...) {}

            if (foundModal != lastModal) {
                lastModal = foundModal;
                ownerHasModalDialog.store(foundModal);
                if (frame && IsWindow(frame)) {
                    PostMessageW(frame, ModalStateMessage, foundModal ? 1 : 0, 0);
                }
            }
        }
        modalCond.Release();
        uia.Release();
        if (SUCCEEDED(hrCo)) CoUninitialize();
    });
}

static void stopModalWatcher() {
    modalWatchEnabled.store(false);
    if (modalWatcherRunning.exchange(false)) {
        if (modalWatcherThread.joinable()) modalWatcherThread.join();
    }
}

// Window proc

static LRESULT CALLBACK windowProc(HWND hwnd, UINT msg, WPARAM w, LPARAM l) {
    if (msg == ModalStateMessage) {
        if (w) {
            if (officeRoot && IsWindow(officeRoot) && IsWindowVisible(officeRoot)) {
                hideAgentOverlay();
                ShowWindow(officeRoot, SW_HIDE);
            }
        } else if (!executingCommand && showRequested && hostMode == HostMode::Docked) {
            repositionOwnedFrame();
        }
        return 0;
    }
    if (msg == OwnerMovedMessage) {
        if (!executingCommand) repositionOwnedFrame();
        return 0;
    }
    if (msg == WordFileMessage) {
        if (!executingCommand) layout();
        return 0;
    }
    if (msg == RecoveryMessage) {
        try {
            recoverDocument();
            closeDocument(true);
        } catch (const std::exception& e) {
            emitEvent("pipe_loss_recovery_error", "\"error\":" + quote(e.what()));
        }
        PostMessageW(frame, WM_CLOSE, 0, 0);
        return 0;
    }
    if (msg == WM_SIZE) {
        if (!executingCommand) layout();
        return 0;
    }
    if (msg == SaveMessage) {
        if (executingCommand) {
            pendingSave = true;
            pendingSaveAs = !!w;
            return 0;
        }
        if (!internalSave && !closing) {
            emitEvent("save_requested", std::string("\"saveAs\":") + (w ? "true" : "false"));
        }
        return 0;
    }
    if (msg == CloseMessage) {
        if (executingCommand) {
            pendingClose = true;
            return 0;
        }
        if (!closing) emitEvent("close_requested");
        return 0;
    }
    if (msg == CommandMessage) {
        auto* text = reinterpret_cast<std::string*>(l);
        if (executingCommand) {
            pendingCommands.push_back(text);
            return 0;
        }
        executingCommand = true;
        auto args = splitTabs(*text);
        delete text;
        std::string id = args.empty() ? "0" : args[0];
        try {
            parseUnsignedInt(id);
            auto res = executeCommand(args);
            emit("{\"id\":" + id + ",\"ok\":true,\"result\":" + res + "}");
        } catch (const std::exception& e) {
            emit("{\"id\":" + id + ",\"ok\":false,\"error\":" + quote(e.what()) + "}");
        }
        executingCommand = false;
        // Refresh UI heartbeat tick after long COM/UIA commands (e.g. click-ui) so the native
        // watchdog never fires a spurious hideOfficeOverlay() right after an agent click!
        if (showRequested && hostMode == HostMode::Docked && lastUiHeartbeatTick > 0) {
            lastUiHeartbeatTick = GetTickCount64();
        }
        layout();
        if (pendingClose) {
            pendingClose = false;
            PostMessageW(frame, CloseMessage, 0, 0);
        }
        if (pendingSave) {
            pendingSave = false;
            PostMessageW(frame, SaveMessage, pendingSaveAs ? 1 : 0, 0);
        }
        for (auto* item : pendingCommands) PostMessageW(frame, CommandMessage, 0, reinterpret_cast<LPARAM>(item));
        pendingCommands.clear();
        return 0;
    }
    if (msg == WM_TIMER && !executingCommand && document && !frozen && GetTickCount() - lastPollTick > 120) {
        lastPollTick = GetTickCount();
        if (officeProcess && !closing && WaitForSingleObject(officeProcess, 0) == WAIT_OBJECT_0) {
            hideOfficeOverlay();
            document.Release();
            bootstrapDocument.Release();
            application.Release();
            documentWindow = nullptr;
            officeRoot = nullptr;
            hasOrigOfficeStyle = false;
            origOfficeStyle = 0;
            origOfficeExStyle = 0;
            activeInput.clear();
            lastDirty = false;
            hostMode = HostMode::Hidden;
            showRequested = false;
            CloseHandle(officeProcess);
            officeProcess = nullptr;
            officePid = 0;
            if (officeJob) {
                CloseHandle(officeJob);
                officeJob = nullptr;
            }
            emitEvent("office_exited");
            return 0;
        }
        if (hostMode == HostMode::Docked && officeRoot && IsWindow(officeRoot)) {
            if (hasReceivedHeartbeat && IsWindowVisible(officeRoot) && lastUiHeartbeatTick > 0 &&
                !isOfficeForeground() &&
                GetTickCount64() - lastUiHeartbeatTick > UI_HEARTBEAT_HIDE_MS) {
                // Pane switched tab, switched chat, or closed without teardown - auto-hide fast.
                hideOfficeOverlay();
            } else if (ownerHostWindow && IsWindow(ownerHostWindow)) {
                if (IsIconic(ownerHostWindow) || !IsWindowVisible(ownerHostWindow)) {
                    if (IsWindowVisible(officeRoot)) ShowWindow(officeRoot, SW_HIDE);
                }
            }
            if (IsWindowVisible(officeRoot)) {
                layout();
                if (!IsWindowEnabled(officeRoot)) return 0;
            }
        }
        try {
            bool val = isDirty();
            if (val != lastDirty) {
                lastDirty = val;
                emitEvent("dirty_changed", std::string("\"dirty\":") + (val ? "true" : "false"));
            }
        } catch (...) {}
    }
    if (msg == WM_CLOSE) {
        if (document && !closing) {
            if (hostMode == HostMode::Popout) {
                ShowWindow(frame, SW_HIDE);
                showRequested = false;
                hostMode = HostMode::Hidden;
                emitEvent("popout_hidden");
                return 0;
            }
            emitEvent("close_requested");
            return 0;
        }
        DestroyWindow(hwnd);
        return 0;
    }
    if (msg == WM_DESTROY) {
        PostQuitMessage(0);
        return 0;
    }
    return DefWindowProcW(hwnd, msg, w, l);
}

// Headless Office -> PDF export (for fast zero-flash DOM preview)

static int runHeadlessPdfExport() {
    const ULONGLONG startedAt = GetTickCount64();
    bool oleInit = false;
    try {
        const auto rawKind = getEnvOptional(L"DOCPANE_EXPORT_KIND");
        const auto rawInput = getEnvOptional(L"DOCPANE_EXPORT_INPUT");
        const auto rawOutput = getEnvOptional(L"DOCPANE_EXPORT_OUTPUT");
        if (rawKind.empty() || rawInput.empty() || rawOutput.empty()) {
            throw std::runtime_error("Missing DOCPANE_EXPORT_KIND, DOCPANE_EXPORT_INPUT, or DOCPANE_EXPORT_OUTPUT");
        }
        if (rawKind == L"word") kind = OfficeKind::Word;
        else if (rawKind == L"excel") kind = OfficeKind::Excel;
        else if (rawKind == L"powerpoint") kind = OfficeKind::PowerPoint;
        else throw std::runtime_error("Unsupported DOCPANE_EXPORT_KIND: " + utf8(rawKind));

        const std::wstring inputPath = canonicalPath(rawInput);
        const std::wstring outputPath = canonicalPath(rawOutput);
        if (GetFileAttributesW(inputPath.c_str()) == INVALID_FILE_ATTRIBUTES) {
            throw std::runtime_error("Input file not found");
        }

        checkHr(OleInitialize(nullptr), "OLE initialization");
        oleInit = true;

        const wchar_t* progId =
            (kind == OfficeKind::Word) ? L"Word.Application" :
            (kind == OfficeKind::Excel) ? L"Excel.Application" :
            L"PowerPoint.Application";
        CLSID clsid = {};
        checkHr(CLSIDFromProgID(progId, &clsid), "ProgID lookup");

        CComPtr<IDispatch> app;
        checkHr(
            CoCreateInstance(clsid, nullptr, CLSCTX_LOCAL_SERVER, IID_IDispatch, reinterpret_cast<void**>(&app)),
            "Create Office COM server"
        );

        auto missing = []() { return CComVariant(DISP_E_PARAMNOTFOUND, VT_ERROR); };

        if (kind == OfficeKind::Word) {
            try { callCom(app, L"Visible", DISPATCH_PROPERTYPUT, { CComVariant(false) }); } catch (...) {}
            try { callCom(app, L"DisplayAlerts", DISPATCH_PROPERTYPUT, { CComVariant(0L) }); } catch (...) {}
            try { callCom(app, L"ScreenUpdating", DISPATCH_PROPERTYPUT, { CComVariant(false) }); } catch (...) {}
            try { callCom(app, L"AutomationSecurity", DISPATCH_PROPERTYPUT, { CComVariant(3L) }); } catch (...) {}
            CComPtr<IDispatch> docs = toDispatch(callCom(app, L"Documents", DISPATCH_PROPERTYGET));
            CComPtr<IDispatch> doc;
            try {
                doc = toDispatch(callCom(docs, L"Open", DISPATCH_METHOD, {
                    CComVariant(inputPath.c_str()), // FileName
                    CComVariant(false),             // ConfirmConversions
                    CComVariant(true),              // ReadOnly
                    CComVariant(false),             // AddToRecentFiles
                    missing(),                      // PasswordDocument
                    missing(),                      // PasswordTemplate
                    CComVariant(false),             // Revert
                    missing(),                      // WritePasswordDocument
                    missing(),                      // WritePasswordTemplate
                    missing(),                      // Format
                    missing(),                      // Encoding
                    CComVariant(false),             // Visible
                    CComVariant(false),             // OpenAndRepair
                    missing(),                      // DocumentDirection
                    CComVariant(true),              // NoEncodingDialog
                }));
                callCom(doc, L"ExportAsFixedFormat", DISPATCH_METHOD, {
                    CComVariant(outputPath.c_str()),
                    CComVariant(17L),   // wdExportFormatPDF
                    CComVariant(false), // OpenAfterExport
                    CComVariant(1L),    // wdExportOptimizeForOnScreen
                    CComVariant(0L),    // wdExportAllDocument
                    CComVariant(1L),    // From
                    CComVariant(1L),    // To
                    CComVariant(0L),    // wdExportDocumentContent
                    CComVariant(false), // IncludeDocProps
                    CComVariant(false), // KeepIRM
                    CComVariant(0L),    // wdExportCreateNoBookmarks
                    CComVariant(false), // DocStructureTags = false (faster export)
                    CComVariant(false), // BitmapMissingFonts
                    CComVariant(false), // UseISO19005_1
                });
            } catch (...) {
                if (doc) { try { callCom(doc, L"Close", DISPATCH_METHOD, { CComVariant(0L) }); } catch (...) {} }
                try { callCom(app, L"Quit", DISPATCH_METHOD, { CComVariant(0L) }); } catch (...) {}
                throw;
            }
            try { callCom(doc, L"Close", DISPATCH_METHOD, { CComVariant(0L) }); } catch (...) {}
            doc.Release();
            docs.Release();
            try { callCom(app, L"Quit", DISPATCH_METHOD, { CComVariant(0L) }); } catch (...) {}
            app.Release();
        } else if (kind == OfficeKind::Excel) {
            try { callCom(app, L"Visible", DISPATCH_PROPERTYPUT, { CComVariant(false) }); } catch (...) {}
            try { callCom(app, L"DisplayAlerts", DISPATCH_PROPERTYPUT, { CComVariant(false) }); } catch (...) {}
            try { callCom(app, L"ScreenUpdating", DISPATCH_PROPERTYPUT, { CComVariant(false) }); } catch (...) {}
            try { callCom(app, L"EnableEvents", DISPATCH_PROPERTYPUT, { CComVariant(false) }); } catch (...) {}
            try { callCom(app, L"AutomationSecurity", DISPATCH_PROPERTYPUT, { CComVariant(3L) }); } catch (...) {}
            CComPtr<IDispatch> books = toDispatch(callCom(app, L"Workbooks", DISPATCH_PROPERTYGET));
            CComPtr<IDispatch> wb;
            try {
                wb = toDispatch(callCom(books, L"Open", DISPATCH_METHOD, {
                    CComVariant(inputPath.c_str()),
                    CComVariant(0L),   // UpdateLinks = never
                    CComVariant(true), // ReadOnly
                }));
                callCom(wb, L"ExportAsFixedFormat", DISPATCH_METHOD, {
                    CComVariant(0L), // xlTypePDF
                    CComVariant(outputPath.c_str()),
                });
            } catch (...) {
                if (wb) { try { callCom(wb, L"Close", DISPATCH_METHOD, { CComVariant(false) }); } catch (...) {} }
                try { callCom(app, L"Quit", DISPATCH_METHOD); } catch (...) {}
                throw;
            }
            try { callCom(wb, L"Close", DISPATCH_METHOD, { CComVariant(false) }); } catch (...) {}
            wb.Release();
            books.Release();
            try { callCom(app, L"Quit", DISPATCH_METHOD); } catch (...) {}
            app.Release();
        } else {
            try { callCom(app, L"DisplayAlerts", DISPATCH_PROPERTYPUT, { CComVariant(1L) }); } catch (...) {}
            CComPtr<IDispatch> presList = toDispatch(callCom(app, L"Presentations", DISPATCH_PROPERTYGET));
            long beforeCount = 0;
            try { beforeCount = toLong(callCom(presList, L"Count", DISPATCH_PROPERTYGET)); } catch (...) {}
            CComPtr<IDispatch> pres;
            try {
                pres = toDispatch(callCom(presList, L"Open", DISPATCH_METHOD, {
                    CComVariant(inputPath.c_str()),
                    CComVariant(-1L), // ReadOnly = msoTrue
                    CComVariant(0L),  // Untitled = msoFalse
                    CComVariant(0L),  // WithWindow = msoFalse
                }));
                callCom(pres, L"SaveCopyAs", DISPATCH_METHOD, {
                    CComVariant(outputPath.c_str()),
                    CComVariant(32L), // ppSaveAsPDF
                });
            } catch (...) {
                if (pres) { try { callCom(pres, L"Close", DISPATCH_METHOD); } catch (...) {} }
                if (beforeCount == 0) {
                    try {
                        long after = toLong(callCom(presList, L"Count", DISPATCH_PROPERTYGET));
                        if (after == 0) callCom(app, L"Quit", DISPATCH_METHOD);
                    } catch (...) {}
                }
                throw;
            }
            try { callCom(pres, L"Close", DISPATCH_METHOD); } catch (...) {}
            pres.Release();
            if (beforeCount == 0) {
                try {
                    long after = toLong(callCom(presList, L"Count", DISPATCH_PROPERTYGET));
                    if (after == 0) callCom(app, L"Quit", DISPATCH_METHOD);
                } catch (...) {}
            }
            presList.Release();
            app.Release();
        }

        WIN32_FILE_ATTRIBUTE_DATA fad = {};
        if (!GetFileAttributesExW(outputPath.c_str(), GetFileExInfoStandard, &fad) ||
            (fad.nFileSizeHigh == 0 && fad.nFileSizeLow == 0)) {
            throw std::runtime_error("PDF export produced an empty file");
        }
        const ULONGLONG elapsed = GetTickCount64() - startedAt;
        emit("{\"ok\":true,\"pdf\":" + quote(utf8(outputPath)) + ",\"ms\":" + std::to_string(elapsed) + "}");
        if (oleInit) OleUninitialize();
        return 0;
    } catch (const std::exception& e) {
        emit("{\"ok\":false,\"error\":" + quote(e.what()) + "}");
        if (oleInit) OleUninitialize();
        return 1;
    }
}

// Persistent warm Office COM PDF-export daemon (zero cold-start across previews, progressive 2-phase Word export)

static int runExportDaemon() {
    const ULONGLONG bootAt = GetTickCount64();
    bool oleInit = false;
    CComPtr<IDispatch> app;
    CComPtr<IDispatch> collection;
    try {
        const auto rawKind = getEnvOptional(L"DOCPANE_EXPORT_KIND");
        if (rawKind == L"word") kind = OfficeKind::Word;
        else if (rawKind == L"excel") kind = OfficeKind::Excel;
        else throw std::runtime_error("Export daemon supports word or excel, got: " + utf8(rawKind));

        checkHr(OleInitialize(nullptr), "OLE initialization");
        oleInit = true;

        const wchar_t* progId = (kind == OfficeKind::Word) ? L"Word.Application" : L"Excel.Application";
        CLSID clsid = {};
        checkHr(CLSIDFromProgID(progId, &clsid), "ProgID lookup");
        checkHr(
            CoCreateInstance(clsid, nullptr, CLSCTX_LOCAL_SERVER, IID_IDispatch, reinterpret_cast<void**>(&app)),
            "Create Office COM server"
        );

        if (kind == OfficeKind::Word) {
            try { callCom(app, L"Visible", DISPATCH_PROPERTYPUT, { CComVariant(false) }); } catch (...) {}
            try { callCom(app, L"DisplayAlerts", DISPATCH_PROPERTYPUT, { CComVariant(0L) }); } catch (...) {}
            try { callCom(app, L"ScreenUpdating", DISPATCH_PROPERTYPUT, { CComVariant(false) }); } catch (...) {}
            try { callCom(app, L"AutomationSecurity", DISPATCH_PROPERTYPUT, { CComVariant(3L) }); } catch (...) {}
            try {
                auto opts = toDispatch(callCom(app, L"Options", DISPATCH_PROPERTYGET));
                try { callCom(opts, L"UpdateLinksAtOpen", DISPATCH_PROPERTYPUT, { CComVariant(false) }); } catch (...) {}
                try { callCom(opts, L"SaveNormalPrompt", DISPATCH_PROPERTYPUT, { CComVariant(false) }); } catch (...) {}
                try { callCom(opts, L"CheckSpellingAsYouType", DISPATCH_PROPERTYPUT, { CComVariant(false) }); } catch (...) {}
                try { callCom(opts, L"CheckGrammarAsYouType", DISPATCH_PROPERTYPUT, { CComVariant(false) }); } catch (...) {}
            } catch (...) {}
            collection = toDispatch(callCom(app, L"Documents", DISPATCH_PROPERTYGET));
        } else {
            try { callCom(app, L"Visible", DISPATCH_PROPERTYPUT, { CComVariant(false) }); } catch (...) {}
            try { callCom(app, L"DisplayAlerts", DISPATCH_PROPERTYPUT, { CComVariant(false) }); } catch (...) {}
            try { callCom(app, L"ScreenUpdating", DISPATCH_PROPERTYPUT, { CComVariant(false) }); } catch (...) {}
            try { callCom(app, L"EnableEvents", DISPATCH_PROPERTYPUT, { CComVariant(false) }); } catch (...) {}
            try { callCom(app, L"AutomationSecurity", DISPATCH_PROPERTYPUT, { CComVariant(3L) }); } catch (...) {}
            collection = toDispatch(callCom(app, L"Workbooks", DISPATCH_PROPERTYGET));
        }

        const ULONGLONG bootMs = GetTickCount64() - bootAt;
        emit("{\"ready\":true,\"kind\":" + quote(utf8(rawKind)) + ",\"ms\":" + std::to_string(bootMs) + "}");

        auto missing = []() { return CComVariant(DISP_E_PARAMNOTFOUND, VT_ERROR); };
        auto fileNonEmpty = [](const std::wstring& p) {
            WIN32_FILE_ATTRIBUTE_DATA fad = {};
            return GetFileAttributesExW(p.c_str(), GetFileExInfoStandard, &fad) &&
                   (fad.nFileSizeHigh > 0 || fad.nFileSizeLow > 0);
        };

        HANDLE input = GetStdHandle(STD_INPUT_HANDLE);
        char buffer[4096];
        DWORD read = 0;
        std::string line;
        bool running = true;

        auto processLine = [&](const std::string& raw) {
            std::istringstream ss(raw);
            std::vector<std::string> tok;
            std::string part;
            while (ss >> part) tok.push_back(part);
            if (tok.size() < 2) return;
            const std::string& cmd = tok[0];
            const std::string& id = tok[1];

            if (cmd == "ping") {
                emit("{\"id\":" + quote(id) + ",\"ok\":true,\"pong\":true}");
                return;
            }
            if (cmd == "quit") {
                emit("{\"id\":" + quote(id) + ",\"ok\":true}");
                running = false;
                return;
            }
            if (cmd == "export" && tok.size() >= 4) {
                const ULONGLONG t0 = GetTickCount64();
                try {
                    const std::wstring inputPath = canonicalPath(unhex(tok[2]));
                    const std::wstring outputPath = canonicalPath(unhex(tok[3]));
                    std::wstring partialPath;
                    long partialTo = 0;
                    if (tok.size() >= 6 && tok[4] != "-" && !tok[4].empty()) {
                        partialPath = canonicalPath(unhex(tok[4]));
                        partialTo = std::max(0L, std::min(10L, std::stol(tok[5])));
                    }
                    if (GetFileAttributesW(inputPath.c_str()) == INVALID_FILE_ATTRIBUTES) {
                        throw std::runtime_error("Input file not found");
                    }

                    if (kind == OfficeKind::Word) {
                        CComPtr<IDispatch> doc = toDispatch(callCom(collection, L"Open", DISPATCH_METHOD, {
                            CComVariant(inputPath.c_str()), // FileName
                            CComVariant(false),             // ConfirmConversions
                            CComVariant(true),              // ReadOnly
                            CComVariant(false),             // AddToRecentFiles
                            missing(),                      // PasswordDocument
                            missing(),                      // PasswordTemplate
                            CComVariant(false),             // Revert
                            missing(),                      // WritePasswordDocument
                            missing(),                      // WritePasswordTemplate
                            missing(),                      // Format
                            missing(),                      // Encoding
                            CComVariant(false),             // Visible
                            CComVariant(false),             // OpenAndRepair
                            missing(),                      // DocumentDirection
                            CComVariant(true),              // NoEncodingDialog
                        }));
                        try {
                            if (partialTo > 0 && !partialPath.empty()) {
                                const std::wstring pTmp = partialPath + L".tmp.pdf";
                                DeleteFileW(pTmp.c_str());
                                try {
                                    callCom(doc, L"ExportAsFixedFormat", DISPATCH_METHOD, {
                                        CComVariant(pTmp.c_str()),
                                        CComVariant(17L),       // wdExportFormatPDF
                                        CComVariant(false),     // OpenAfterExport
                                        CComVariant(1L),        // wdExportOptimizeForOnScreen
                                        CComVariant(3L),        // wdExportFromTo
                                        CComVariant(1L),        // From
                                        CComVariant(partialTo), // To
                                        CComVariant(0L),        // wdExportDocumentContent
                                        CComVariant(false),     // IncludeDocProps
                                        CComVariant(false),     // KeepIRM
                                        CComVariant(0L),        // wdExportCreateNoBookmarks
                                        CComVariant(false),     // DocStructureTags = false
                                        CComVariant(false),     // BitmapMissingFonts
                                        CComVariant(false),     // UseISO19005_1
                                    });
                                    if (fileNonEmpty(pTmp) && MoveFileExW(pTmp.c_str(), partialPath.c_str(), MOVEFILE_REPLACE_EXISTING)) {
                                        emit("{\"id\":" + quote(id) + ",\"partial\":true,\"pdf\":" + quote(utf8(partialPath)) +
                                             ",\"ms\":" + std::to_string(GetTickCount64() - t0) + "}");
                                    } else {
                                        DeleteFileW(pTmp.c_str());
                                    }
                                } catch (...) {
                                    DeleteFileW(pTmp.c_str());
                                }
                            }
                            const std::wstring outTmp = outputPath + L".tmp.pdf";
                            DeleteFileW(outTmp.c_str());
                            callCom(doc, L"ExportAsFixedFormat", DISPATCH_METHOD, {
                                CComVariant(outTmp.c_str()),
                                CComVariant(17L),   // wdExportFormatPDF
                                CComVariant(false), // OpenAfterExport
                                CComVariant(1L),    // wdExportOptimizeForOnScreen
                                CComVariant(0L),    // wdExportAllDocument
                                CComVariant(1L),    // From
                                CComVariant(1L),    // To
                                CComVariant(0L),    // wdExportDocumentContent
                                CComVariant(false), // IncludeDocProps
                                CComVariant(false), // KeepIRM
                                CComVariant(0L),    // wdExportCreateNoBookmarks
                                CComVariant(false), // DocStructureTags = false
                                CComVariant(false), // BitmapMissingFonts
                                CComVariant(false), // UseISO19005_1
                            });
                            if (!fileNonEmpty(outTmp) || !MoveFileExW(outTmp.c_str(), outputPath.c_str(), MOVEFILE_REPLACE_EXISTING)) {
                                DeleteFileW(outTmp.c_str());
                                throw std::runtime_error("Word PDF export produced an empty file");
                            }
                        } catch (...) {
                            try { callCom(doc, L"Close", DISPATCH_METHOD, { CComVariant(0L) }); } catch (...) {}
                            throw;
                        }
                        try { callCom(doc, L"Close", DISPATCH_METHOD, { CComVariant(0L) }); } catch (...) {}
                    } else {
                        CComPtr<IDispatch> wb = toDispatch(callCom(collection, L"Open", DISPATCH_METHOD, {
                            CComVariant(inputPath.c_str()),
                            CComVariant(0L),   // UpdateLinks = never
                            CComVariant(true), // ReadOnly
                        }));
                        const std::wstring outTmp = outputPath + L".tmp.pdf";
                        DeleteFileW(outTmp.c_str());
                        try {
                            callCom(wb, L"ExportAsFixedFormat", DISPATCH_METHOD, {
                                CComVariant(0L), // xlTypePDF
                                CComVariant(outTmp.c_str()),
                            });
                            if (!fileNonEmpty(outTmp) || !MoveFileExW(outTmp.c_str(), outputPath.c_str(), MOVEFILE_REPLACE_EXISTING)) {
                                DeleteFileW(outTmp.c_str());
                                throw std::runtime_error("Excel PDF export produced an empty file");
                            }
                        } catch (...) {
                            try { callCom(wb, L"Close", DISPATCH_METHOD, { CComVariant(false) }); } catch (...) {}
                            throw;
                        }
                        try { callCom(wb, L"Close", DISPATCH_METHOD, { CComVariant(false) }); } catch (...) {}
                    }

                    emit("{\"id\":" + quote(id) + ",\"ok\":true,\"pdf\":" + quote(utf8(outputPath)) +
                         ",\"ms\":" + std::to_string(GetTickCount64() - t0) + "}");
                } catch (const std::exception& e) {
                    const std::string errStr = e.what();
                    const bool rpcDead = (errStr.find("800706ba") != std::string::npos || errStr.find("80010108") != std::string::npos);
                    emit("{\"id\":" + quote(id) + ",\"ok\":false,\"fatal\":" + (rpcDead ? "true" : "false") +
                         ",\"error\":" + quote(errStr) + "}");
                    if (rpcDead) running = false;
                }
                return;
            }
            emit("{\"id\":" + quote(id) + ",\"ok\":false,\"error\":\"Unknown daemon command\"}");
        };

        while (running && ReadFile(input, buffer, sizeof(buffer), &read, nullptr) && read > 0) {
            for (DWORD i = 0; i < read && running; ++i) {
                char ch = buffer[i];
                if (ch == '\n') {
                    if (!line.empty()) processLine(line);
                    line.clear();
                } else if (ch != '\r') {
                    line += ch;
                    if (line.size() > 2000000) {
                        line.clear();
                    }
                }
            }
        }

        collection.Release();
        if (app) {
            if (kind == OfficeKind::Word) {
                try { callCom(app, L"Quit", DISPATCH_METHOD, { CComVariant(0L) }); } catch (...) {}
            } else {
                try { callCom(app, L"Quit", DISPATCH_METHOD); } catch (...) {}
            }
            app.Release();
        }
        if (oleInit) OleUninitialize();
        return 0;
    } catch (const std::exception& e) {
        emit("{\"ready\":false,\"error\":" + quote(e.what()) + "}");
        collection.Release();
        if (app) {
            try {
                if (kind == OfficeKind::Word) callCom(app, L"Quit", DISPATCH_METHOD, { CComVariant(0L) });
                else callCom(app, L"Quit", DISPATCH_METHOD);
            } catch (...) {}
            app.Release();
        }
        if (oleInit) OleUninitialize();
        return 1;
    }
}

// Entry point

int WINAPI wWinMain(HINSTANCE instance, HINSTANCE, LPWSTR cmdLine, int) {
    if (cmdLine && std::wstring(cmdLine).find(L"--probe") != std::wstring::npos) {
        auto w = resolveOfficeExecutable(L"WINWORD.EXE");
        auto x = resolveOfficeExecutable(L"EXCEL.EXE");
        auto p = resolveOfficeExecutable(L"POWERPNT.EXE");
        emit("{\"probe\":true,\"word\":" + quote(utf8(w)) +
             ",\"excel\":" + quote(utf8(x)) +
             ",\"powerpoint\":" + quote(utf8(p)) + "}");
        return 0;
    }
    if (cmdLine && std::wstring(cmdLine).find(L"--export-pdf") != std::wstring::npos) {
        return runHeadlessPdfExport();
    }
    if (cmdLine && std::wstring(cmdLine).find(L"--export-daemon") != std::wstring::npos) {
        return runExportDaemon();
    }

    int exitCode = 1;
    try {
        const auto selected = getEnvOptional(L"DOCPANE_EDITOR_KIND");
        if (selected == L"word") { kind = OfficeKind::Word; saveFormat = 16; }
        else if (selected == L"excel") { kind = OfficeKind::Excel; saveFormat = 51; }
        else if (selected == L"powerpoint") { kind = OfficeKind::PowerPoint; saveFormat = 24; }
        else throw std::runtime_error("Unknown DOCPANE_EDITOR_KIND: " + utf8(selected));

        auto rawSession = getEnvOptional(L"DOCPANE_SESSION_ROOT");
        auto rawFiles = getEnvOptional(L"DOCPANE_FILES_ROOT");
        if (rawSession.empty() || rawFiles.empty()) {
            throw std::runtime_error("Required session root environment variables missing");
        }
        sessionRoot = canonicalPath(rawSession);
        filesRoot = canonicalPath(rawFiles);
        if (!startsWithInsensitive(sessionRoot, filesRoot + L"\\")) {
            throw std::runtime_error("Session root must be inside files root");
        }
        auto customHost = getEnvOptional(L"DOCPANE_HOST_EXE");
        if (!customHost.empty()) hostExeName = customHost;

        logFile.open(sessionRoot + L"\\office-host.jsonl", std::ios::app);
        SetThreadDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2);
        checkHr(OleInitialize(nullptr), "OLE initialization");

        WNDCLASSW c = {};
        c.hInstance = instance;
        c.lpfnWndProc = windowProc;
        c.lpszClassName = L"DocPaneHostFrameV1";
        c.hbrBackground = (HBRUSH)(COLOR_WINDOW + 1);
        RegisterClassW(&c);

        // Keep on primary monitor coordinates (0,0) so Office computes proper DPI/Ribbon layout,
        // while DWMWA_CLOAK + hidden state guarantee zero visible flash before docking!
        frame = CreateWindowExW(
            WS_EX_TOOLWINDOW,
            c.lpszClassName,
            L"DocPane Host",
            WS_POPUP | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
            0, 0, 1100, 760,
            nullptr, nullptr, instance, nullptr
        );
        if (!frame) throw std::runtime_error("Failed to create native host frame");
        setWindowCloak(frame, true);

        WNDCLASSW ov = {};
        ov.hInstance = instance;
        ov.lpfnWndProc = DefWindowProcW;
        ov.lpszClassName = L"DocPaneAgentOverlayV1";
        RegisterClassW(&ov);
        agentOverlayWnd = CreateWindowExW(
            WS_EX_LAYERED | WS_EX_TRANSPARENT | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE,
            ov.lpszClassName,
            L"DocPane AI Overlay",
            WS_POPUP,
            0, 0, 100, 100,
            nullptr, nullptr, instance, nullptr
        );

        WNDCLASSW sp = {};
        sp.hInstance = instance;
        sp.lpfnWndProc = stopPillWndProc;
        sp.lpszClassName = L"DocPaneStopPillV1";
        sp.hCursor = LoadCursorW(nullptr, IDC_HAND);
        RegisterClassW(&sp);
        agentStopPillWnd = CreateWindowExW(
            WS_EX_LAYERED | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE,
            sp.lpszClassName,
            L"DocPane Stop AI",
            WS_POPUP,
            0, 0, 160, 56,
            nullptr, nullptr, instance, nullptr
        );

        startModalWatcher();
        startOffice();
        emitEvent("ready", "\"pid\":" + std::to_string(GetCurrentProcessId()) + ",\"officePid\":" + std::to_string(officePid));

        std::thread reader([]() {
            HANDLE input = GetStdHandle(STD_INPUT_HANDLE);
            char buffer[4096];
            DWORD read = 0;
            std::string line;
            while (ReadFile(input, buffer, sizeof(buffer), &read, nullptr) && read) {
                for (DWORD i = 0; i < read; ++i) {
                    char ch = buffer[i];
                    if (ch == '\n') {
                        if (!line.empty()) {
                            PostMessageW(frame, CommandMessage, 0, reinterpret_cast<LPARAM>(new std::string(line)));
                        }
                        line.clear();
                    } else if (ch != '\r') {
                        line += ch;
                        if (line.size() > 2500000) {
                            emitEvent("protocol_error");
                            PostMessageW(frame, RecoveryMessage, 0, 0);
                            return;
                        }
                    }
                }
            }
            PostMessageW(frame, RecoveryMessage, 0, 0);
        });
        reader.detach();

        SetTimer(frame, 1, 150, nullptr);
        MSG m;
        while (GetMessageW(&m, nullptr, 0, 0) > 0) {
            TranslateMessage(&m);
            DispatchMessageW(&m);
        }
        exitCode = 0;
    } catch (const std::exception& e) {
        emitEvent("fatal", "\"error\":" + quote(e.what()));
    }

    try {
        if (document) {
            recoverDocument();
            closeDocument(true);
        }
    } catch (...) {
        emitEvent("cleanup_error");
    }
    stopModalWatcher();
    stopOffice();
    OleUninitialize();
    return exitCode;
}
