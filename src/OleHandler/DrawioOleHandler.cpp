// Experimental in-process OLE handler for DrawioOle.Document (x64), opt-in only.
// Aggregates OleCreateDefaultHandler for OLE cache/advise holders and forwards
// IPersistStorage / IOleObject calls; DoVerb deliberately delegates to the default
// handler (routing directly to the eager EXE server hung Word SaveAs2, see
// docs/acceptance-notes.md). Not enabled by default; see
// docs/superpowers/plans/2027-01-02-custom-ole-handler.md.
#include <windows.h>
#include <ole2.h>
#include <oleidl.h>
#include <objidl.h>
#include <cstdio>
#include <cstring>

static const GUID CLSID_DRAWIO_SERVER =
    { 0x9c4a6e10, 0x3b7d, 0x4f25, { 0x8a, 0x91, 0x2e, 0x6d, 0x5b, 0x8c, 0x0f, 0x13 } };
static const GUID CLSID_DRAWIO_HANDLER =
    { 0xc8b2e4d0, 0x7a1f, 0x4c6b, { 0x9e, 0x3a, 0x5d, 0x2f, 0x1b, 0x8c, 0x7a, 0x11 } };

static long g_refs = 0;

static void Log(const char* msg, HRESULT hr = S_OK)
{
    if (GetEnvironmentVariableA("DRAWIO_OLE_HANDLER_LOG", nullptr, 0) == 0) return;
    char path[MAX_PATH];
    if (GetTempPathA(MAX_PATH, path) == 0 || strlen(path) + strlen("drawio-ole-handler.log") >= MAX_PATH) return;
    strcat_s(path, "drawio-ole-handler.log");
    FILE* f = nullptr;
    if (fopen_s(&f, path, "a") == 0 && f)
    {
        SYSTEMTIME st;
        GetLocalTime(&st);
        fprintf(f, "%02u:%02u:%02u.%03u [%lu:%lu] %s hr=0x%08lX\n",
            st.wHour, st.wMinute, st.wSecond, st.wMilliseconds,
            GetCurrentProcessId(), GetCurrentThreadId(), msg, (unsigned long)hr);
        fclose(f);
    }
}

class CDrawioOleHandler : public IPersistStorage, public IOleObject
{
    // Non-delegating IUnknown for aggregation
    struct INonDelegatingUnknown
    {
        virtual STDMETHODIMP NonDelegatingQueryInterface(REFIID riid, void** ppv) = 0;
        virtual STDMETHODIMP_(ULONG) NonDelegatingAddRef() = 0;
        virtual STDMETHODIMP_(ULONG) NonDelegatingRelease() = 0;
    };

    class CNDUnknown : public INonDelegatingUnknown
    {
        CDrawioOleHandler* m_owner;
    public:
        explicit CNDUnknown(CDrawioOleHandler* o) : m_owner(o) {}
        STDMETHODIMP NonDelegatingQueryInterface(REFIID riid, void** ppv) override
        { return m_owner->NDQueryInterface(riid, ppv); }
        STDMETHODIMP_(ULONG) NonDelegatingAddRef() override
        { return m_owner->NDAddRef(); }
        STDMETHODIMP_(ULONG) NonDelegatingRelease() override
        { return m_owner->NDRelease(); }
    } m_nd;

    long m_ref = 1;
    IUnknown* m_defUnk = nullptr;      // aggregated default handler (non-delegating outer = &m_nd)
    IPersistStorage* m_defPS = nullptr;
    IOleObject* m_defOle = nullptr;
    IOleClientSite* m_site = nullptr;
    IStorage* m_stg = nullptr;
    IPersistStorage* m_serverPS = nullptr;
    IOleObject* m_serverOle = nullptr;

    HRESULT EnsureServer(bool initNew)
    {
        if (m_serverPS && m_serverOle) return S_OK;
        HRESULT hr = CoCreateInstance(CLSID_DRAWIO_SERVER, nullptr, CLSCTX_LOCAL_SERVER,
            IID_IPersistStorage, (void**)&m_serverPS);
        Log("CoCreateInstance(EXE server)", hr);
        if (FAILED(hr)) { m_serverPS = nullptr; return hr; }
        if (m_stg)
        {
            hr = initNew ? m_serverPS->InitNew(m_stg) : m_serverPS->Load(m_stg);
            Log(initNew ? "EXE server IPersistStorage::InitNew" : "EXE server IPersistStorage::Load", hr);
            if (FAILED(hr)) { m_serverPS->Release(); m_serverPS = nullptr; return hr; }
        }
        hr = m_serverPS->QueryInterface(IID_IOleObject, (void**)&m_serverOle);
        Log("EXE server QI(IOleObject)", hr);
        if (FAILED(hr)) { m_serverPS->Release(); m_serverPS = nullptr; m_serverOle = nullptr; return hr; }
        if (m_site) m_serverOle->SetClientSite(m_site);
        return S_OK;
    }

public:
    CDrawioOleHandler() : m_nd(this) { InterlockedIncrement(&g_refs); }
    ~CDrawioOleHandler()
    {
        if (m_serverOle) m_serverOle->Release();
        if (m_serverPS) m_serverPS->Release();
        if (m_stg) m_stg->Release();
        if (m_site) m_site->Release();
        if (m_defOle) m_defOle->Release();
        if (m_defPS) m_defPS->Release();
        if (m_defUnk) m_defUnk->Release();
    }

    HRESULT Init()
    {
        IUnknown* outer = reinterpret_cast<IUnknown*>(static_cast<INonDelegatingUnknown*>(&m_nd));
        HRESULT hr = OleCreateDefaultHandler(CLSID_DRAWIO_SERVER,
            outer, IID_IUnknown, (void**)&m_defUnk);
        Log("OleCreateDefaultHandler", hr);
        if (FAILED(hr)) return hr;
        hr = m_defUnk->QueryInterface(IID_IPersistStorage, (void**)&m_defPS);
        if (FAILED(hr)) return hr;
        hr = m_defUnk->QueryInterface(IID_IOleObject, (void**)&m_defOle);
        Log("default handler QI(IOleObject)", hr);
        return hr;
    }

    STDMETHODIMP NDQueryInterface(REFIID riid, void** ppv)
    {
        if (!ppv) return E_POINTER;
        *ppv = nullptr;
        if (riid == IID_IUnknown) { *ppv = static_cast<INonDelegatingUnknown*>(&m_nd); AddRef(); return S_OK; }
        if (riid == IID_IPersistStorage) { *ppv = static_cast<IPersistStorage*>(this); AddRef(); return S_OK; }
        if (riid == IID_IOleObject) { *ppv = static_cast<IOleObject*>(this); AddRef(); return S_OK; }
        if (m_defUnk) return m_defUnk->QueryInterface(riid, ppv);
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) NDAddRef() { InterlockedIncrement(&g_refs); return InterlockedIncrement(&m_ref); }
    STDMETHODIMP_(ULONG) NDRelease()
    {
        long r = InterlockedDecrement(&m_ref);
        InterlockedDecrement(&g_refs);
        if (r == 0) delete this;
        return r;
    }
    // Delegating IUnknown (outer)
    STDMETHODIMP QueryInterface(REFIID riid, void** ppv) override { return NDQueryInterface(riid, ppv); }
    STDMETHODIMP_(ULONG) AddRef() override { return NDAddRef(); }
    STDMETHODIMP_(ULONG) Release() override { return NDRelease(); }

    // --- IPersistStorage ---
    STDMETHODIMP GetClassID(CLSID* pClassID) override
    { if (!pClassID) return E_POINTER; *pClassID = CLSID_DRAWIO_SERVER; return S_OK; }

    STDMETHODIMP IsDirty() override
    {
        HRESULT hr = m_defPS ? m_defPS->IsDirty() : S_FALSE;
        if (hr == S_FALSE && m_serverPS) hr = m_serverPS->IsDirty();
        return hr;
    }

    STDMETHODIMP InitNew(IStorage* pStg) override
    {
        if (m_stg) { m_stg->Release(); m_stg = nullptr; }
        m_stg = pStg; if (m_stg) m_stg->AddRef();
        HRESULT hr = m_defPS ? m_defPS->InitNew(pStg) : S_OK;
        Log("handler InitNew", hr);
        if (SUCCEEDED(hr)) hr = EnsureServer(true);
        return hr;
    }

    STDMETHODIMP Load(IStorage* pStg) override
    {
        if (m_stg) { m_stg->Release(); m_stg = nullptr; }
        m_stg = pStg; if (m_stg) m_stg->AddRef();
        HRESULT hr = m_defPS ? m_defPS->Load(pStg) : S_OK;
        Log("handler Load (default handler)", hr);
        if (FAILED(hr)) return hr;
        hr = EnsureServer(false);
        Log("handler Load (EXE server ready)", hr);
        return hr;
    }

    STDMETHODIMP Save(IStorage* pStgSave, BOOL fSameAsLoad) override
    {
        HRESULT hr = m_defPS ? m_defPS->Save(pStgSave, fSameAsLoad) : S_OK;
        Log("handler Save (default handler)", hr);
        if (FAILED(hr)) return hr;
        if (m_serverPS) { hr = m_serverPS->Save(pStgSave, fSameAsLoad); Log("handler Save (EXE server)", hr); }
        return hr;
    }

    STDMETHODIMP SaveCompleted(IStorage* pStgNew) override
    {
        if (m_stg) { m_stg->Release(); m_stg = nullptr; }
        m_stg = pStgNew; if (m_stg) m_stg->AddRef();
        HRESULT hr = m_defPS ? m_defPS->SaveCompleted(pStgNew) : S_OK;
        if (m_serverPS) m_serverPS->SaveCompleted(pStgNew);
        return hr;
    }

    STDMETHODIMP HandsOffStorage() override
    {
        // Word's default handler enters HandsOff mode for its own cache; the EXE server
        // must keep its IStorage so SaveStorageNow can write edited XML into Word's CFB.
        if (m_defPS) m_defPS->HandsOffStorage();
        Log("handler HandsOffStorage (EXE server keeps IStorage)");
        return S_OK;
    }

    // --- IOleObject (21 methods in exact oleidl.h order) ---
    STDMETHODIMP SetClientSite(IOleClientSite* pClientSite) override
    {
        if (m_site) { m_site->Release(); m_site = nullptr; }
        m_site = pClientSite; if (m_site) m_site->AddRef();
        HRESULT hr = m_defOle ? m_defOle->SetClientSite(pClientSite) : S_OK;
        if (m_serverOle) m_serverOle->SetClientSite(pClientSite);
        return hr;
    }
    STDMETHODIMP GetClientSite(IOleClientSite** ppClientSite) override
    { return m_defOle ? m_defOle->GetClientSite(ppClientSite) : E_NOTIMPL; }
    STDMETHODIMP SetHostNames(LPCOLESTR szContainerApp, LPCOLESTR szContainerObj) override
    {
        if (m_defOle) m_defOle->SetHostNames(szContainerApp, szContainerObj);
        if (m_serverOle) m_serverOle->SetHostNames(szContainerApp, szContainerObj);
        return S_OK;
    }
    STDMETHODIMP Close(DWORD dwSaveOption) override
    {
        if (m_serverOle) m_serverOle->Close(dwSaveOption);
        HRESULT hr = m_defOle ? m_defOle->Close(dwSaveOption) : S_OK;
        Log("handler Close", hr);
        return hr;
    }
    STDMETHODIMP SetMoniker(DWORD dwWhichMoniker, IMoniker* pmk) override
    { return m_defOle ? m_defOle->SetMoniker(dwWhichMoniker, pmk) : S_OK; }
    STDMETHODIMP GetMoniker(DWORD dwAssign, DWORD dwWhichMoniker, IMoniker** ppmk) override
    { return m_defOle ? m_defOle->GetMoniker(dwAssign, dwWhichMoniker, ppmk) : E_NOTIMPL; }
    STDMETHODIMP InitFromData(IDataObject* pDataObject, BOOL fCreation, DWORD dwReserved) override
    { return m_defOle ? m_defOle->InitFromData(pDataObject, fCreation, dwReserved) : E_NOTIMPL; }
    STDMETHODIMP GetClipboardData(DWORD dwReserved, IDataObject** ppDataObject) override
    { return m_defOle ? m_defOle->GetClipboardData(dwReserved, ppDataObject) : E_NOTIMPL; }
    STDMETHODIMP DoVerb(LONG iVerb, LPMSG lpmsg, IOleClientSite* pActiveSite, LONG lindex,
        HWND hwndParent, LPCRECT lprcPosRect) override
    {
        Log("handler DoVerb START", iVerb);
        HRESULT hr = EnsureServer(false);
        Log("handler DoVerb EnsureServer", hr);
        if (FAILED(hr)) return hr;
        if (pActiveSite) SetClientSite(pActiveSite);
        // Let the aggregated default handler manage the OLE running state/cache, then
        // ensure the EXE server it activates receives IPersistStorage::Load from m_stg.
        hr = m_defOle->DoVerb(iVerb, lpmsg, pActiveSite ? pActiveSite : m_site, lindex,
            hwndParent, lprcPosRect);
        Log("handler DoVerb -> default handler", hr);
        return hr;
    }
    STDMETHODIMP EnumVerbs(IEnumOLEVERB** ppEnumOleVerb) override
    { return m_defOle ? m_defOle->EnumVerbs(ppEnumOleVerb) : E_NOTIMPL; }
    STDMETHODIMP Update() override
    { return m_defOle ? m_defOle->Update() : S_OK; }
    STDMETHODIMP IsUpToDate() override
    { return m_defOle ? m_defOle->IsUpToDate() : S_OK; }
    STDMETHODIMP GetUserClassID(CLSID* pClsid) override
    { if (!pClsid) return E_POINTER; *pClsid = CLSID_DRAWIO_SERVER; return S_OK; }
    STDMETHODIMP GetUserType(DWORD dwFormOfType, LPOLESTR* pszUserType) override
    { return m_defOle ? m_defOle->GetUserType(dwFormOfType, pszUserType) : E_NOTIMPL; }
    STDMETHODIMP SetExtent(DWORD dwDrawAspect, SIZEL* psizel) override
    { return m_defOle ? m_defOle->SetExtent(dwDrawAspect, psizel) : E_NOTIMPL; }
    STDMETHODIMP GetExtent(DWORD dwDrawAspect, SIZEL* psizel) override
    { return m_defOle ? m_defOle->GetExtent(dwDrawAspect, psizel) : E_NOTIMPL; }
    STDMETHODIMP Advise(IAdviseSink* pAdvSink, DWORD* pdwConnection) override
    { return m_defOle ? m_defOle->Advise(pAdvSink, pdwConnection) : E_NOTIMPL; }
    STDMETHODIMP Unadvise(DWORD dwConnection) override
    { return m_defOle ? m_defOle->Unadvise(dwConnection) : E_NOTIMPL; }
    STDMETHODIMP EnumAdvise(IEnumSTATDATA** ppenumAdvise) override
    { return m_defOle ? m_defOle->EnumAdvise(ppenumAdvise) : E_NOTIMPL; }
    STDMETHODIMP GetMiscStatus(DWORD dwAspect, DWORD* pdwStatus) override
    { return m_defOle ? m_defOle->GetMiscStatus(dwAspect, pdwStatus) : E_NOTIMPL; }
    STDMETHODIMP SetColorScheme(LOGPALETTE* pLogpal) override
    { return m_defOle ? m_defOle->SetColorScheme(pLogpal) : S_OK; }
};

class CDrawioHandlerFactory : public IClassFactory
{
    long m_ref = 1;
public:
    CDrawioHandlerFactory() { InterlockedIncrement(&g_refs); }
    STDMETHODIMP QueryInterface(REFIID riid, void** ppv) override
    {
        if (!ppv) return E_POINTER;
        *ppv = nullptr;
        if (riid == IID_IUnknown || riid == IID_IClassFactory) { *ppv = this; AddRef(); return S_OK; }
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() override { InterlockedIncrement(&g_refs); return InterlockedIncrement(&m_ref); }
    STDMETHODIMP_(ULONG) Release() override
    { long r = InterlockedDecrement(&m_ref); InterlockedDecrement(&g_refs); if (!r) delete this; return r; }
    STDMETHODIMP CreateInstance(IUnknown* pUnkOuter, REFIID riid, void** ppvObject) override
    {
        if (!ppvObject) return E_POINTER;
        *ppvObject = nullptr;
        if (pUnkOuter) return CLASS_E_NOAGGREGATION;
        auto* h = new CDrawioOleHandler();
        HRESULT hr = h->Init();
        if (FAILED(hr)) { h->Release(); return hr; }
        hr = h->QueryInterface(riid, ppvObject);
        h->Release();
        return hr;
    }
    STDMETHODIMP LockServer(BOOL fLock) override
    {
        if (fLock) InterlockedIncrement(&g_refs);
        else if (InterlockedDecrement(&g_refs) < 0) InterlockedIncrement(&g_refs);
        return S_OK;
    }
};

extern "C" BOOL WINAPI DllMain(HINSTANCE, DWORD, LPVOID) { return TRUE; }
STDAPI DllCanUnloadNow() { return g_refs == 0 ? S_OK : S_FALSE; }
STDAPI DllGetClassObject(REFCLSID rclsid, REFIID riid, LPVOID* ppv)
{
    if (!ppv) return E_POINTER;
    *ppv = nullptr;
    // OLE calls DllGetClassObject on InprocHandler32 with the embedded object's CLSID.
    if (rclsid != CLSID_DRAWIO_SERVER && rclsid != CLSID_DRAWIO_HANDLER)
        return CLASS_E_CLASSNOTAVAILABLE;
    auto* f = new CDrawioHandlerFactory();
    HRESULT hr = f->QueryInterface(riid, ppv);
    f->Release();
    return hr;
}
STDAPI DllRegisterServer() { return S_OK; }
STDAPI DllUnregisterServer() { return S_OK; }
