```
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
#include <windows.h>
#include <ole2.h>
#include <exdisp.h>
#include <commctrl.h>
#include <string>
#include <iostream>

#pragma comment(lib, "ole32.lib")
#pragma comment(lib, "oleaut32.lib")

// 全局变量
HWND g_hWndClient;
IOleObject* g_pOleObject = nullptr;

// 创建 WPS (Word) OLE 对象并嵌入
BOOL EmbedWPS(HWND hWnd)
{
    HRESULT hr;
    IOleClientSite* pClientSite = nullptr;
    IStorage* pStorage = nullptr;
    RECT rc;

    GetClientRect(hWnd, &rc);

    // 初始化 OLE
    OleInitialize(NULL);

    // 创建内存存储
    hr = StgCreateDocfile(NULL,
        STGM_READWRITE | STGM_SHARE_EXCLUSIVE |
        STGM_CREATE | STGM_DELETEONRELEASE,
        0, &pStorage);
    if (FAILED(hr)) return FALSE;

    // ProgID：WPS Word 对应 "kwps.Application" 或 "kwps.Document"
    CLSID clsid;
    hr = CLSIDFromProgID(L"kwps.Application", &clsid);
    if (FAILED(hr)) {
        MessageBox(hWnd, L"未安装 WPS Office 或无法找到组件", L"错误", MB_ICONERROR);
        return FALSE;
    }

    // 创建 WPS 对象
    hr = OleCreate(clsid, IID_IOleObject, OLERENDER_DRAW, 0, nullptr, pStorage, (void**)&g_pOleObject);
    if (FAILED(hr)) return FALSE;

    // 设置客户端站点
    hr = g_pOleObject->SetClientSite(pClientSite);
    if (FAILED(hr)) return FALSE;

    // 激活 WPS 对象
    OleSetContainedObject(g_pOleObject, TRUE);

    // 窗口内显示
    IOleInPlaceObject* pInPlaceObj = nullptr;
    hr = g_pOleObject->DoVerb(OLEIVERB_SHOW, NULL, pClientSite, 0, hWnd, &rc);
    if (FAILED(hr)) return FALSE;

    if (pInPlaceObj) pInPlaceObj->Release();
    if (pClientSite) pClientSite->Release();
    if (pStorage) pStorage->Release();

    return TRUE;
}

// 窗口过程
LRESULT CALLBACK WndProc(HWND hWnd, UINT msg, WPARAM wParam, LPARAM lParam)
{
    switch (msg) {
    case WM_CREATE:
        g_hWndClient = CreateWindowEx(
            0, L"STATIC", NULL,
            WS_CHILD | WS_VISIBLE | WS_BORDER,
            10, 50, 760, 500,
            hWnd, (HMENU)1001, GetModuleHandle(NULL), NULL);

        CreateWindow(
            L"BUTTON", L"打开WPS文档",
            WS_TABSTOP | WS_VISIBLE | WS_CHILD | BS_DEFPUSHBUTTON,
            10, 10, 120, 30,
            hWnd, (HMENU)2001, GetModuleHandle(NULL), NULL);
        break;

    case WM_COMMAND:
        if (LOWORD(wParam) == 2001) {
            EmbedWPS(g_hWndClient);
        }
        break;

    case WM_DESTROY:
        if (g_pOleObject) {
            g_pOleObject->Release();
            g_pOleObject = nullptr;
        }
        OleUninitialize();
        PostQuitMessage(0);
        break;

    default:
        return DefWindowProc(hWnd, msg, wParam, lParam);
    }
    return 0;
}

// 主程序入口
int WINAPI wWinMain(HINSTANCE hInstance, HINSTANCE, PWSTR, int nCmdShow)
{
    const wchar_t CLASS_NAME[] = L"WPSDemoWindow";

    WNDCLASS wc = {};
    wc.lpfnWndProc = WndProc;
    wc.hInstance = hInstance;
    wc.lpszClassName = CLASS_NAME;
    RegisterClass(&wc);

    HWND hWnd = CreateWindowEx(
        0, CLASS_NAME, L"WPS 嵌入 Demo",
        WS_OVERLAPPEDWINDOW,
        CW_USEDEFAULT, CW_USEDEFAULT, 800, 600,
        NULL, NULL, hInstance, NULL);

    if (!hWnd) return 0;

    ShowWindow(hWnd, nCmdShow);

    MSG msg = {};
    while (GetMessage(&msg, NULL, 0, 0)) {
        TranslateMessage(&msg);
        DispatchMessage(&msg);
    }

    return 0;
}
```
```
#include <windows.h>
#include <comdef.h>
#include <iostream>

HWND g_hClientWnd;        // 嵌入 WPS 的区域
HWND g_hWpsWnd = NULL;     // WPS 窗口句柄
IDispatch* g_pWpsApp = nullptr; // COM 对象

// 检测 WPS COM 是否可用
bool CheckWpsCOM()
{
    HRESULT hr = CoInitialize(NULL);
    if (FAILED(hr)) return false;

    CLSID clsid;
    hr = CLSIDFromProgID(L"kwps.Application", &clsid);
    if (FAILED(hr)) {
        CoUninitialize();
        return false;
    }

    hr = CoCreateInstance(clsid, NULL, CLSCTX_LOCAL_SERVER, IID_IDispatch, (void**)&g_pWpsApp);
    if (FAILED(hr) || !g_pWpsApp) {
        CoUninitialize();
        return false;
    }

    // 设置可见
    VARIANT x;
    x.vt = VT_BOOL;
    x.boolVal = VARIANT_TRUE;
    DISPID dispid;
    OLECHAR* name = (OLECHAR*)L"Visible";
    g_pWpsApp->GetIDsOfNames(IID_NULL, &name, 1, LOCALE_USER_DEFAULT, &dispid);
    DISPPARAMS dp = { &x, NULL, 1, 0 };
    g_pWpsApp->Invoke(dispid, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT, &dp, NULL, NULL, NULL);

    return true;
}

// 查找 WPS 窗口
bool FindWpsWindow()
{
    Sleep(1000); // 等 WPS 启动
    g_hWpsWnd = FindWindow(L"KWpsMainFrame", NULL);
    return g_hWpsWnd != NULL;
}

// 嵌入 WPS 窗口
void EmbedWps(HWND hWnd)
{
    if (!g_hWpsWnd) return;
    SetParent(g_hWpsWnd, hWnd);
    RECT rc;
    GetClientRect(hWnd, &rc);
    MoveWindow(g_hWpsWnd, 0, 0, rc.right - rc.left, rc.bottom - rc.top, TRUE);
}

// Win32 窗口过程
LRESULT CALLBACK WndProc(HWND hWnd, UINT msg, WPARAM wParam, LPARAM lParam)
{
    switch (msg) {
    case WM_CREATE:
        g_hClientWnd = CreateWindowEx(
            0, L"STATIC", NULL,
            WS_CHILD | WS_VISIBLE | WS_BORDER,
            10, 50, 760, 500,
            hWnd, (HMENU)1001, GetModuleHandle(NULL), NULL);
        break;

    case WM_PAINT:
    {
        PAINTSTRUCT ps;
        HDC hdc = BeginPaint(hWnd, &ps);
        RECT rc;
        GetClientRect(hWnd, &rc);

        if (!CheckWpsCOM()) {
            DrawText(hdc, L"WPS COM 未注册或不可用。\n请安装完整的 WPS Office 版本（非教育版/标准版）", -1, &rc,
                DT_CENTER | DT_VCENTER | DT_SINGLELINE);
        }
        else if (!FindWpsWindow()) {
            DrawText(hdc, L"WPS 窗口未找到或教育版不支持嵌入。\n请使用标准版 WPS Office 并确保安装 COM 支持", -1, &rc,
                DT_CENTER | DT_VCENTER | DT_SINGLELINE);
        }
        else {
            EmbedWps(g_hClientWnd);
        }

        EndPaint(hWnd, &ps);
    }
    break;

    case WM_SIZE:
        if (g_hWpsWnd && g_hClientWnd) {
            RECT rc;
            GetClientRect(g_hClientWnd, &rc);
            MoveWindow(g_hWpsWnd, 0, 0, rc.right - rc.left, rc.bottom - rc.top, TRUE);
        }
        break;

    case WM_DESTROY:
        if (g_pWpsApp) g_pWpsApp->Release();
        g_pWpsApp = nullptr;
        CoUninitialize();
        PostQuitMessage(0);
        break;

    default:
        return DefWindowProc(hWnd, msg, wParam, lParam);
    }
    return 0;
}

// 主程序入口
int WINAPI wWinMain(HINSTANCE hInstance, HINSTANCE, PWSTR, int nCmdShow)
{
    const wchar_t CLASS_NAME[] = L"WPSMinimalDemo";

    WNDCLASS wc = {};
    wc.lpfnWndProc = WndProc;
    wc.hInstance = hInstance;
    wc.lpszClassName = CLASS_NAME;
    RegisterClass(&wc);

    HWND hWnd = CreateWindowEx(
        0, CLASS_NAME, L"WPS 最小化嵌入 Demo",
        WS_OVERLAPPEDWINDOW,
        CW_USEDEFAULT, CW_USEDEFAULT, 800, 600,
        NULL, NULL, hInstance, NULL);

    if (!hWnd) return 0;

    ShowWindow(hWnd, nCmdShow);

    MSG msg = {};
    while (GetMessage(&msg, NULL, 0, 0)) {
        TranslateMessage(&msg);
        DispatchMessage(&msg);
    }

    return 0;
}
```
```
#include <windows.h>
#include <comdef.h>
#include <string>

HWND g_hClientWnd = nullptr;
HWND g_hWpsWnd = nullptr;
IDispatch* g_pWpsApp = nullptr;
std::wstring g_sMessage;

// 检测 WPS COM 可用性
bool CheckWpsCOM()
{
    HRESULT hr = CoInitialize(NULL);
    if (FAILED(hr)) {
        g_sMessage = L"初始化 COM 失败";
        return false;
    }

    CLSID clsid;
    hr = CLSIDFromProgID(L"kwps.Application", &clsid);
    if (FAILED(hr)) {
        g_sMessage = L"WPS COM 未注册。\n请安装完整 WPS 版本（非教育版）";
        CoUninitialize();
        return false;
    }

    hr = CoCreateInstance(clsid, NULL, CLSCTX_LOCAL_SERVER, IID_IDispatch, (void**)&g_pWpsApp);
    if (FAILED(hr) || !g_pWpsApp) {
        g_sMessage = L"WPS COM 对象无法创建。\n请检查 WPS 是否安装完整";
        CoUninitialize();
        return false;
    }

    // 设置可见
    VARIANT x;
    x.vt = VT_BOOL;
    x.boolVal = VARIANT_TRUE;
    DISPID dispid;
    OLECHAR* name = (OLECHAR*)L"Visible";
    g_pWpsApp->GetIDsOfNames(IID_NULL, &name, 1, LOCALE_USER_DEFAULT, &dispid);
    DISPPARAMS dp = { &x, NULL, 1, 0 };
    g_pWpsApp->Invoke(dispid, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT, &dp, NULL, NULL, NULL);

    return true;
}

// 查找 WPS 窗口
bool FindWpsWindow()
{
    Sleep(1000);
    g_hWpsWnd = FindWindow(L"KWpsMainFrame", NULL);
    if (!g_hWpsWnd) {
        g_sMessage = L"WPS 窗口未找到或教育版不支持嵌入。\n请使用标准版 WPS";
        return false;
    }
    return true;
}

// 嵌入 WPS
void EmbedWps(HWND hWnd)
{
    if (!g_hWpsWnd) return;
    SetParent(g_hWpsWnd, hWnd);
    RECT rc;
    GetClientRect(hWnd, &rc);
    MoveWindow(g_hWpsWnd, 0, 0, rc.right - rc.left, rc.bottom - rc.top, TRUE);
}

LRESULT CALLBACK WndProc(HWND hWnd, UINT msg, WPARAM wParam, LPARAM lParam)
{
    switch (msg) {
    case WM_CREATE:
    {
        RECT rc;
        GetClientRect(hWnd, &rc);

        g_hClientWnd = CreateWindowEx(
            0, L"STATIC", NULL,
            WS_CHILD | WS_VISIBLE | WS_BORDER | SS_CENTER | SS_CENTERIMAGE,
            10, 10, rc.right - 20, rc.bottom - 20,
            hWnd, (HMENU)1001, GetModuleHandle(NULL), NULL);

        // 启动检测并嵌入
        if (CheckWpsCOM() && FindWpsWindow()) {
            EmbedWps(g_hClientWnd);
        } else {
            // 如果不支持，显示提示文字
            SetWindowText(g_hClientWnd, g_sMessage.c_str());
        }
    }
    break;

    case WM_SIZE:
        if (g_hWpsWnd && g_hClientWnd) {
            RECT rc;
            GetClientRect(g_hClientWnd, &rc);
            MoveWindow(g_hWpsWnd, 0, 0, rc.right - rc.left, rc.bottom - rc.top, TRUE);
        }
        else if (g_hClientWnd) {
            RECT rc;
            GetClientRect(hWnd, &rc);
            MoveWindow(g_hClientWnd, 10, 10, rc.right - 20, rc.bottom - 20, TRUE);
        }
        break;

    case WM_DESTROY:
        if (g_pWpsApp) g_pWpsApp->Release();
        g_pWpsApp = nullptr;
        CoUninitialize();
        PostQuitMessage(0);
        break;

    default:
        return DefWindowProc(hWnd, msg, wParam, lParam);
    }
    return 0;
}

int WINAPI wWinMain(HINSTANCE hInstance, HINSTANCE, PWSTR, int nCmdShow)
{
    const wchar_t CLASS_NAME[] = L"WPSMinimalDemo";

    WNDCLASS wc = {};
    wc.lpfnWndProc = WndProc;
    wc.hInstance = hInstance;
    wc.lpszClassName = CLASS_NAME;
    RegisterClass(&wc);

    HWND hWnd = CreateWindowEx(
        0, CLASS_NAME, L"WPS 最小化嵌入 Demo",
        WS_OVERLAPPEDWINDOW,
        CW_USEDEFAULT, CW_USEDEFAULT, 800, 600,
        NULL, NULL, hInstance, NULL);

    if (!hWnd) return 0;

    ShowWindow(hWnd, nCmdShow);

    MSG msg = {};
    while (GetMessage(&msg, NULL, 0, 0)) {
        TranslateMessage(&msg);
        DispatchMessage(&msg);
    }

    return 0;
}
```