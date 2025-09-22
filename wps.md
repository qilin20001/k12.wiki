```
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
$wps = New-Object -ComObject "kwps.Application"
```