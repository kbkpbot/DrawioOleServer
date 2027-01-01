// Custom in-process OLE handler for DrawioOle.Document (x64).
// See docs/superpowers/plans/2027-01-02-custom-ole-handler.md.
#include <windows.h>
#include <ole2.h>
#include <oleidl.h>
#include <objidl.h>
#include <cstdio>

static const GUID CLSID_DRAWIO_SERVER =
    { 0x9c4a6e10, 0x3b7d, 0x4f25, { 0x8a, 0x91, 0x2e, 0x6d, 0x5b, 0x8c, 0x0f, 0x13 } };
static const GUID CLSID_DRAWIO_HANDLER =
    { 0xc8b2e4d0, 0x7a1f, 0x4c6b, { 0x9e, 0x3a, 0x5d, 0x2f, 0x1b, 0x8c, 0x7a, 0x11 } };

static long g_locks = 0;

extern "C" BOOL WINAPI DllMain(HINSTANCE, DWORD, LPVOID) { return TRUE; }

STDAPI DllCanUnloadNow() { return g_locks == 0 ? S_OK : S_FALSE; }

STDAPI DllGetClassObject(REFCLSID rclsid, REFIID riid, LPVOID* ppv)
{
    if (!ppv) return E_POINTER;
    *ppv = nullptr;
    if (rclsid != CLSID_DRAWIO_HANDLER) return CLASS_E_CLASSNOTAVAILABLE;
    return E_NOINTERFACE;
}

STDAPI DllRegisterServer() { return S_OK; }
STDAPI DllUnregisterServer() { return S_OK; }
