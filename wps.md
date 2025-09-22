```
#include <windows.h>
#include <iostream>
#include <comdef.h>

// 全局变量
HWND hPanel;         // 用来嵌入 WPS 的 Panel
HWND hWpsWnd = NULL; // WPS 主窗口句柄
IDispatch* pWpsApp = NULL; // COM 对象

// 启动 WPS 并获取 COM 对象
bool InitWpsCOM()
{
    HRESULT hr = CoInitialize(NULL);
    if (FAILED(hr)) return false;

    CLSID clsid;
    // WPS 的 ProgID 一般是 kwps.Application（Word 对应）
    hr = CLSIDFromProgID(L"kwps.Application", &clsid);
    if (FAILED(hr)) {
        MessageBoxA(NULL, "找不到 WPS，请确认已安装", "错误", MB_OK);
        return false;
    }

    hr = CoCreateInstance(clsid, NULL, CLSCTX_LOCAL_SERVER, IID_IDispatch, (void**)&pWpsApp);
    if (FAILED(hr)) {
        MessageBoxA(NULL, "创建 WPS 实例失败", "错误", MB_OK);
        return false;
    }

    // 设置为可见
    {
        VARIANT x;
        x.vt = VT_BOOL;
        x.boolVal = VARIANT_TRUE;

        DISPID dispid;
        OLECHAR* name = L"Visible";
        pWpsApp->GetIDsOfNames(IID_NULL, &name, 1, LOCALE_USER_DEFAULT, &dispid);

        DISPPARAMS dp = { &x, NULL, 1, 0 };
        pWpsApp->Invoke(dispid, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT, &dp, NULL, NULL, NULL);
    }
    return true;
}

// 打开文档
void OpenDoc(const wchar_t* file)
{
    DISPID dispid;
    OLECHAR* name = L"Documents";
    pWpsApp->GetIDsOfNames(IID_NULL, &name, 1, LOCALE_USER_DEFAULT, &dispid);

    IDispatch* pDocs = NULL;
    DISPPARAMS dpNoArgs = { NULL, NULL, 0, 0 };
    VARIANT result;
    VariantInit(&result);

    pWpsApp->Invoke(dispid, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, &dpNoArgs, &result, NULL, NULL);
    pDocs = result.pdispVal;

    if (pDocs) {
        OLECHAR* openName = L"Open";
        pDocs->GetIDsOfNames(IID_NULL, &openName, 1, LOCALE_USER_DEFAULT, &dispid);

        VARIANT arg;
        VariantInit(&arg);
        arg.vt = VT_BSTR;
        arg.bstrVal = SysAllocString(file);

        DISPPARAMS dp = { &arg, NULL, 1, 0 };
        pDocs->Invoke(dispid, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &dp, NULL, NULL, NULL);

        VariantClear(&arg);
        pDocs->Release();
    }
}

// 保存当前文档
void SaveDoc()
{
    DISPID dispid;
    OLECHAR* name = L"ActiveDocument";
    pWpsApp->GetIDsOfNames(IID_NULL, &name, 1, LOCALE_USER_DEFAULT, &dispid);

    VARIANT result;
    VariantInit(&result);
    DISPPARAMS dpNoArgs = { NULL, NULL, 0, 0 };
    pWpsApp->Invoke(dispid, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, &dpNoArgs, &result, NULL, NULL);

    if (result.vt == VT_DISPATCH && result.pdispVal) {
        IDispatch* pDoc = result.pdispVal;

        OLECHAR* saveName = L"Save";
        pDoc->GetIDsOfNames(IID_NULL, &saveName, 1, LOCALE_USER_DEFAULT, &dispid);

        DISPPARAMS dp = { NULL, NULL, 0, 0 };
        pDoc->Invoke(dispid, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &dp, NULL, NULL, NULL);
        pDoc->Release();
    }
}

// 查找并嵌入 WPS 窗口
void EmbedWpsWindow()
{
    // 查找 WPS 主窗口类名（通常是 KWpsMainFrame）
    hWpsWnd = FindWindow(L"KWpsMainFrame", NULL);
    if (hWpsWnd) {
        SetParent(hWpsWnd, hPanel);
        MoveWindow(hWpsWnd, 0, 0, 600, 400, TRUE);
    }
}

// Win32 窗口过程
LRESULT CALLBACK WndProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam)
{
    switch (msg) {
    case WM_CREATE:
        CreateWindow(L"BUTTON", L"打开文档", WS_VISIBLE | WS_CHILD, 10, 10, 100, 30, hwnd, (HMENU)1, NULL, NULL);
        CreateWindow(L"BUTTON", L"保存文档", WS_VISIBLE | WS_CHILD, 10, 50, 100, 30, hwnd, (HMENU)2, NULL, NULL);
        hPanel = CreateWindow(L"STATIC", NULL, WS_VISIBLE | WS_CHILD | WS_BORDER, 120, 10, 600, 400, hwnd, NULL, NULL, NULL);

        InitWpsCOM();
        EmbedWpsWindow();
        break;
    case WM_COMMAND:
        if (LOWORD(wParam) == 1) {
            OpenDoc(L"C:\\test.docx");
        }
        else if (LOWORD(wParam) == 2) {
            SaveDoc();
        }
        break;
    case WM_SIZE:
        if (hWpsWnd && hPanel) {
            RECT rc;
            GetClientRect(hPanel, &rc);
            MoveWindow(hWpsWnd, rc.left, rc.top, rc.right - rc.left, rc.bottom - rc.top, TRUE);
        }
        break;
    case WM_DESTROY:
        if (pWpsApp) pWpsApp->Release();
        CoUninitialize();
        PostQuitMessage(0);
        break;
    }
    return DefWindowProc(hwnd, msg, wParam, lParam);
}

// WinMain
int WINAPI WinMain(HINSTANCE hInstance, HINSTANCE hPrevInstance, LPSTR lpCmdLine, int nCmdShow)
{
    WNDCLASS wc = { 0 };
    wc.lpfnWndProc = WndProc;
    wc.hInstance = hInstance;
    wc.lpszClassName = L"MyAppClass";
    RegisterClass(&wc);

    HWND hwnd = CreateWindow(L"MyAppClass", L"WPS 嵌入 Demo",
        WS_OVERLAPPEDWINDOW, CW_USEDEFAULT, CW_USEDEFAULT, 800, 500,
        NULL, NULL, hInstance, NULL);

    ShowWindow(hwnd, nCmdShow);
    UpdateWindow(hwnd);

    MSG msg;
    while (GetMessage(&msg, NULL, 0, 0)) {
        TranslateMessage(&msg);
        DispatchMessage(&msg);
    }
    return 0;
}
```