/*
 * ImgComment.exe — Excel 图片批注工具 (v1.3.1)
 *
 * v1.3：新增自动更新。启动后后台检查一次，也可点窗口里的「检查更新」手动检查；
 *       发现新版本时询问（是=立即更新 / 否=跳过此版本 / 取消=稍后再说）。
 * v1.3.1：运行日志超过 512KB 时自动轮转为 .old，避免长期使用后无限增长。
 *
 * 更新地址在编译时注入，仓库里默认是空的（编译出的程序不联网、不会检查更新）：
 *   -DAPP_UPDATE_URL=L"https://<服务器>/api/software/<id>/latest"
 * 服务器返回 version= / url= / sha256= / size= / sig= / notes_b64= 六行文本；
 * 下载地址必须与更新地址同主机同端口（HTTPS），下载后先校验 SHA-256，
 * 再用下面的 RSA-2048 公钥验发布者签名，全部通过才运行安装脚本替换自身。
 *
 * Compile:
 *   cd src && x86_64-w64-mingw32-windres ImgComment.rc -O coff -o icon_res.o
 *   x86_64-w64-mingw32-gcc -o ImgComment.exe imgcomment.c icon_res.o \
 *       -D_WIN32_WINNT=0x0601 \
 *       -lole32 -loleaut32 -luuid -lgdi32 -lgdiplus -lcomdlg32 -lshell32 \
 *       -lcomctl32 -lwinhttp -lbcrypt -ladvapi32 -static-libgcc -Os -s -mwindows
 */

#ifndef _WIN32_WINNT
#define _WIN32_WINNT 0x0601
#endif
#define WIN32_LEAN_AND_MEAN
#define _WIN32_IE 0x0600
#include <windows.h>
#include <commctrl.h>
#include <oleauto.h>
#include <commdlg.h>
#include <gdiplus.h>
#include <shellapi.h>
#include <winhttp.h>
#include <bcrypt.h>
#include <stdio.h>
#include <stdlib.h>
#include <stdarg.h>
#include <string.h>

#define APP_VERSION     L"1.3.1"
#ifndef APP_UPDATE_URL
#define APP_UPDATE_URL  L""          /* 仓库默认留空：不联网、不检查更新；编译时 -DAPP_UPDATE_URL=L"https://..." 注入 */
#endif

#define C_BG      RGB(240, 243, 248)
#define C_LINK    RGB(40, 100, 230)

static HINSTANCE g_hInst = NULL;
static HFONT g_fnt = NULL;
static HCURSOR g_hand = NULL;
static HWND g_hwnd = NULL;
static HWND g_status = NULL;

/* ============================================================== */
/*  日志（%TEMP%\imgcomment_debug.log，出问题时便于排查）          */
/* ============================================================== */
static FILE *g_log = NULL;
static void log_open(void)
{
    WCHAR p[MAX_PATH], old[MAX_PATH];
    WIN32_FILE_ATTRIBUTE_DATA fa;
    if(g_log) return;
    GetTempPathW(MAX_PATH, p);
    wcscat(p, L"imgcomment_debug.log");
    /* 日志超过 512KB 就轮转成 .old，避免长期使用后无限增长 */
    if(GetFileAttributesExW(p, GetFileExInfoStandard, &fa) &&
       ((((DWORDLONG)fa.nFileSizeHigh << 32) | fa.nFileSizeLow) > (512u * 1024u))) {
        swprintf(old, MAX_PATH, L"%ls.old", p);
        DeleteFileW(old);
        MoveFileW(p, old);
    }
    g_log = _wfopen(p, L"ab");
}
static void log_msg(const WCHAR *fmt, ...)
{
    SYSTEMTIME st;
    WCHAR buf[1024];
    char utf8[3072];
    int n;
    va_list ap;
    if(!g_log) return;
    GetLocalTime(&st);
    va_start(ap, fmt);
    _vsnwprintf(buf, 1023, fmt, ap);
    va_end(ap);
    buf[1023] = 0;
    n = WideCharToMultiByte(CP_UTF8, 0, buf, -1, utf8, sizeof(utf8) - 1, NULL, NULL);
    if(n <= 1) return;
    utf8[n - 1] = 0;
    fprintf(g_log, "[%02u-%02u %02u:%02u:%02u] %s\r\n",
            st.wMonth, st.wDay, st.wHour, st.wMinute, st.wSecond, utf8);
    fflush(g_log);
}

/* ============================================================== */
/*  Crash handler                                                  */
/* ============================================================== */
static LONG WINAPI crash_handler(EXCEPTION_POINTERS *ep)
{
    WCHAR buf[512];
    log_msg(L"CRASH code=0x%08X addr=%p", (unsigned)ep->ExceptionRecord->ExceptionCode,
            ep->ExceptionRecord->ExceptionAddress);
    swprintf(buf, 512,
        L"ImgComment 发生意外错误\nUnexpected error\n\n"
        L"Exception: 0x%08X\nAddress: 0x%p\n\n"
        L"请截图发给开发者。\nScreenshot & send to developer.",
        ep->ExceptionRecord->ExceptionCode,
        ep->ExceptionRecord->ExceptionAddress);
    MessageBoxW(NULL, buf, L"ImgComment · 崩溃 / Crash", MB_OK|MB_ICONERROR);
    return EXCEPTION_EXECUTE_HANDLER;
}

/* ============================================================== */
/*  COM                                                           */
/* ============================================================== */
static IDispatch *g_xl = NULL;
static ULONG_PTR g_gp = 0;

static VARIANT vb(const WCHAR *s){VARIANT v;VariantInit(&v);v.vt=VT_BSTR;v.bstrVal=SysAllocString(s);return v;}
static VARIANT vi(int i){VARIANT v;VariantInit(&v);v.vt=VT_I4;v.lVal=i;return v;}
static VARIANT vd(double d){VARIANT v;VariantInit(&v);v.vt=VT_R8;v.dblVal=d;return v;}

static HRESULT xc(IDispatch *o,WORD f,VARIANT *r,const WCHAR *n,UINT c,VARIANT *a){
    if(!o)return E_POINTER;DISPID id;WCHAR *ns[]={(WCHAR*)n};
    HRESULT h=o->lpVtbl->GetIDsOfNames(o,&IID_NULL,ns,1,LOCALE_USER_DEFAULT,&id);
    if(FAILED(h))return h;
    DISPPARAMS p={a,NULL,c,0};DISPID pd=DISPID_PROPERTYPUT;
    if(f==DISPATCH_PROPERTYPUT){p.cNamedArgs=1;p.rgdispidNamedArgs=&pd;}
    EXCEPINFO ex={0};return o->lpVtbl->Invoke(o,id,&IID_NULL,LOCALE_USER_DEFAULT,f,&p,r,&ex,NULL);
}
#define XG(o,p,r) xc(o,DISPATCH_PROPERTYGET,r,p,0,NULL)
#define XP(o,p,a) xc(o,DISPATCH_PROPERTYPUT,NULL,p,1,a)
#define XM(o,m)   xc(o,DISPATCH_METHOD,NULL,m,0,NULL)

static int gpi(void){if(g_gp)return 1;GdiplusStartupInput in={1};return GdiplusStartup(&g_gp,&in,NULL)==Ok?1:0;}
static int gsz(const WCHAR *p,UINT *w,UINT *h){
    if(!gpi())return 0;GpImage *im=NULL;
    if(GdipLoadImageFromFile(p,&im)!=Ok)return 0;
    GdipGetImageWidth(im,w);GdipGetImageHeight(im,h);GdipDisposeImage(im);return 1;
}

static void msg(const WCHAR *t,const WCHAR *s){MessageBoxW(NULL,t,s,MB_OK|MB_ICONWARNING);}

static int xci(void){
    if(g_xl)return 1;
    CLSID c;if(FAILED(CLSIDFromProgID(L"Excel.Application",&c))){msg(L"无法找到 Excel\nFailed to find Excel.",L"错误 / Error");return 0;}
    IUnknown *u=NULL;
    if(SUCCEEDED(GetActiveObject(&c,NULL,&u))&&u){
        HRESULT h=u->lpVtbl->QueryInterface(u,&IID_IDispatch,(void**)&g_xl);u->lpVtbl->Release(u);
        if(SUCCEEDED(h)&&g_xl)return 1;
    }
    if(FAILED(CoCreateInstance(&c,NULL,CLSCTX_LOCAL_SERVER,&IID_IDispatch,(void**)&g_xl))){
        msg(L"无法启动 Excel。请先打开 Excel 再试。\nCannot start Excel.",L"错误 / Error");return 0;
    }
    VARIANT vt;VariantInit(&vt);vt.vt=VT_BOOL;vt.boolVal=VARIANT_TRUE;XP(g_xl,L"Visible",&vt);
    vt.boolVal=VARIANT_FALSE;XP(g_xl,L"DisplayAlerts",&vt);return 1;
}

/* ============================================================== */
/*  Insert (with full NULL checks)                                */
/* ============================================================== */
static int x_ins(const WCHAR *path){
    if(!xci())return 0;
    VARIANT c;VariantInit(&c);XG(g_xl,L"ActiveCell",&c);
    if(c.vt!=VT_DISPATCH||!c.pdispVal){msg(L"请先在 Excel 中选中一个单元格\nPlease select a cell first.",L"提示 / Notice");return 0;}
    VARIANT m;VariantInit(&m);XG(c.pdispVal,L"Comment",&m);
    if(m.vt==VT_DISPATCH&&m.pdispVal){XM(m.pdispVal,L"Delete");m.pdispVal->lpVtbl->Release(m.pdispVal);}
    VariantInit(&m);xc(c.pdispVal,DISPATCH_METHOD,&m,L"AddComment",0,NULL);
    if(m.vt!=VT_DISPATCH||!m.pdispVal){if(c.pdispVal)c.pdispVal->lpVtbl->Release(c.pdispVal);msg(L"添加批注失败。请检查是否关闭「新式批注」\nAddComment failed.",L"错误 / Error");return 0;}
    VARIANT e=vb(L"");XP(m.pdispVal,L"Text",&e);VariantClear(&e);
    VARIANT s;VariantInit(&s);XG(m.pdispVal,L"Shape",&s);
    if(s.vt==VT_DISPATCH&&s.pdispVal){
        UINT iw=0,ih=0;if(gsz(path,&iw,&ih)&&iw>0&&ih>0){VARIANT vw=vd(iw*0.75);XP(s.pdispVal,L"Width",&vw);VARIANT vh=vd(ih*0.75);XP(s.pdispVal,L"Height",&vh);}
        VARIANT vk=vi(-1);XP(s.pdispVal,L"LockAspectRatio",&vk);
        VARIANT f;VariantInit(&f);XG(s.pdispVal,L"Fill",&f);
        if(f.vt==VT_DISPATCH&&f.pdispVal){VARIANT vt=vi(-1);XP(f.pdispVal,L"Visible",&vt);VARIANT p=vb(path);xc(f.pdispVal,DISPATCH_METHOD,NULL,L"UserPicture",1,&p);VariantClear(&p);f.pdispVal->lpVtbl->Release(f.pdispVal);}
        s.pdispVal->lpVtbl->Release(s.pdispVal);
    }
    if(m.pdispVal)m.pdispVal->lpVtbl->Release(m.pdispVal);
    if(c.pdispVal)c.pdispVal->lpVtbl->Release(c.pdispVal);
    return 1;
}

/* ============================================================== */
/*  Paste                                                         */
/* ============================================================== */
static int x_paste(void){
    if(!OpenClipboard(NULL)){msg(L"无法打开剪贴板\nCannot open clipboard.",L"错误 / Error");return 0;}
    HBITMAP h=(HBITMAP)GetClipboardData(CF_BITMAP);
    if(!h){CloseClipboard();msg(L"剪贴板中没有图片。请先截图或复制。\nNo image in clipboard.",L"提示 / Notice");return 0;}
    CloseClipboard();
    WCHAR t[MAX_PATH];GetTempPathW(MAX_PATH,t);wcscat(t,L"ib.bmp");
    BITMAP bm;GetObject(h,sizeof(bm),&bm);HDC dc=GetDC(NULL);
    if(!dc){msg(L"获取屏幕 DC 失败",L"错误");return 0;}
    BITMAPINFO bi={0};bi.bmiHeader.biSize=sizeof(BITMAPINFOHEADER);bi.bmiHeader.biWidth=bm.bmWidth;bi.bmiHeader.biHeight=-bm.bmHeight;
    bi.bmiHeader.biPlanes=1;bi.bmiHeader.biBitCount=24;bi.bmiHeader.biCompression=BI_RGB;
    DWORD r=((bm.bmWidth*24+31)/32)*4,tb=r*bm.bmHeight;void *d=malloc(tb);
    if(!d){ReleaseDC(NULL,dc);msg(L"内存不足\nOut of memory.",L"错误");return 0;}
    GetDIBits(dc,h,0,bm.bmHeight,d,&bi,DIB_RGB_COLORS);
    BITMAPFILEHEADER bf={0};bf.bfType=0x4D42;bf.bfSize=sizeof(bf)+sizeof(BITMAPINFOHEADER)+tb;bf.bfOffBits=sizeof(bf)+sizeof(BITMAPINFOHEADER);
    HANDLE hf=CreateFileW(t,GENERIC_WRITE,0,NULL,CREATE_ALWAYS,FILE_ATTRIBUTE_NORMAL,NULL);
    if(hf!=INVALID_HANDLE_VALUE){DWORD w;WriteFile(hf,&bf,sizeof(bf),&w,NULL);WriteFile(hf,&bi.bmiHeader,sizeof(BITMAPINFOHEADER),&w,NULL);WriteFile(hf,d,tb,&w,NULL);CloseHandle(hf);}
    else{free(d);ReleaseDC(NULL,dc);msg(L"无法写入临时文件",L"错误");return 0;}
    free(d);ReleaseDC(NULL,dc);int r2=x_ins(t);DeleteFileW(t);return r2;
}


/* ============================================================== */
/*  Help                                                          */
/* ============================================================== */
static void show_help(void){
    WCHAR t[600];
    swprintf(t, 600,
        L"📖 ImgComment 使用帮助\n\n"
        L"1️⃣ 选中 Excel 单元格\n"
        L"2️⃣ 点击「插入」选择图片\n"
        L"   或「粘贴」从剪贴板粘贴\n\n"
        L"%ls"
        L"⚠ Excel→文件→选项→常规→取消「新式批注」\n\n",
        APP_UPDATE_URL[0] ? L"🔄 自动更新：本版启动后会在后台检查，\n   也可点「检查更新」手动检查。\n\n" : L"");
    MessageBoxW(NULL, t, L"ImgComment · 帮助", MB_OK|MB_ICONINFORMATION);
}

/* ============================================================== */
/*  自动更新                                                      */
/* ============================================================== */
#define UPD_TMP_NAME    L"ImgCommentUpd"
#define UPD_SIG_HEX_LEN 512
#define UPD_NOTES_MAX   900
#define WM_APP_UPD      (WM_APP + 5)

/* 发布者公钥（RSA-2048，仅公钥，用于校验安装包签名） */
#ifndef APP_UPD_PUBKEY_MOD
#define APP_UPD_PUBKEY_MOD L"c04d8ea0ec57bf0c1e10648036c38f999603b82ab81349588131c843494882db" \
    L"55424b4a68228d284a59d19cf9196f6452fd137ae6fe2b520ee92d189d202d13" \
    L"7c6197542bb1b6cee06817721343cc0cd44b1c21dafd882d6b004e258385b1b9" \
    L"5143ee384d365c162c8c9372bc6167bd92f317f9cf9d5536af1dad1fe37ae2b5" \
    L"548d3daeb83b02d4e61df26ce2b6ddaaf7978ad695b82262b6d44ad6f933b71e" \
    L"3614e7cde3bcd8472724aa00577a50a593e104a13226396a46d0e173a3d62824" \
    L"b2e1c1420e9a941c16e3dfaa8268ebe4d71daa49e38a00193bc8fe372681e978" \
    L"e8b6410f8581deee7a36ad4e0b0f55c1b0ceaad141f46438c03a75cc3230a4cb"
#endif
#ifndef APP_UPD_PUBKEY_EXP
#define APP_UPD_PUBKEY_EXP L"010001"
#endif

typedef struct {
    WCHAR ver[32];
    WCHAR url[1024];
    WCHAR sha[80];
    WCHAR sig[UPD_SIG_HEX_LEN + 8];
    WCHAR notes[UPD_NOTES_MAX];
} UpdInfo;

static UpdInfo g_upd;
static int  g_upd_have = 0;
static int  g_upd_busy = 0;
static WCHAR g_upd_err[256];

static void upd_copy(WCHAR *dst, int cap, const WCHAR *src)
{
    int n = 0;
    if(src) for(; src[n] && n < cap - 1; n++) dst[n] = src[n];
    dst[n] = 0;
}

/* ---- 注册表（HKCU\Software\ImgComment） ---- */
static int reg_get_sz(const WCHAR *name, WCHAR *out, DWORD capchars)
{
    HKEY k; DWORD type = 0, cb = capchars * sizeof(WCHAR);
    out[0] = 0;
    if(RegOpenKeyExW(HKEY_CURRENT_USER, L"Software\\ImgComment", 0, KEY_READ, &k) != ERROR_SUCCESS) return 0;
    if(RegQueryValueExW(k, name, NULL, &type, (LPBYTE)out, &cb) != ERROR_SUCCESS || type != REG_SZ) out[0] = 0;
    RegCloseKey(k);
    out[capchars - 1] = 0;
    return out[0] != 0;
}
static void reg_set_sz(const WCHAR *name, const WCHAR *val)
{
    HKEY k;
    if(RegCreateKeyExW(HKEY_CURRENT_USER, L"Software\\ImgComment", 0, NULL, 0, KEY_WRITE, NULL, &k, NULL) != ERROR_SUCCESS) return;
    RegSetValueExW(k, name, 0, REG_SZ, (const BYTE *)val, (DWORD)((wcslen(val) + 1) * sizeof(WCHAR)));
    RegCloseKey(k);
}

/* ---- 版本号比较（按数字段） ---- */
static int ver_cmp(const WCHAR *a, const WCHAR *b)
{
    for(;;) {
        long x = 0, y = 0; int nx = 0, ny = 0;
        while(*a >= L'0' && *a <= L'9') { x = x * 10 + (*a - L'0'); a++; nx = 1; }
        while(*b >= L'0' && *b <= L'9') { y = y * 10 + (*b - L'0'); b++; ny = 1; }
        if(!nx && !ny) break;
        if(x != y) return x < y ? -1 : 1;
        if(*a == L'.') a++;
        if(*b == L'.') b++;
        if(!*a && !*b) break;
    }
    return 0;
}

/* ---- HTTP GET 取文本（UA 带 ImgCommentUpdate/，便于服务器统计更新量） ---- */
static int http_get_text(const WCHAR *url, char *out, DWORD cap)
{
    int ret = -1;
    HINTERNET hs = NULL, hc = NULL, hq = NULL;
    URL_COMPONENTS uc;
    WCHAR host[256], path[1024];
    memset(&uc, 0, sizeof(uc));
    uc.dwStructSize = sizeof(uc);
    uc.lpszHostName = host; uc.dwHostNameLength = 256;
    uc.lpszUrlPath = path; uc.dwUrlPathLength = 1024;
    if(!WinHttpCrackUrl(url, 0, 0, &uc)) return -1;
    hs = WinHttpOpen(L"ImgCommentUpdate/1.0", WINHTTP_ACCESS_TYPE_DEFAULT_PROXY,
                     WINHTTP_NO_PROXY_NAME, WINHTTP_NO_PROXY_BYPASS, 0);
    if(!hs) return -1;
    hc = WinHttpConnect(hs, host, uc.nPort, 0);
    if(!hc) goto done;
    {
        DWORD flags = (uc.nScheme == INTERNET_SCHEME_HTTPS) ? WINHTTP_FLAG_SECURE : 0;
        hq = WinHttpOpenRequest(hc, L"GET", path, NULL, WINHTTP_NO_REFERER,
                                WINHTTP_DEFAULT_ACCEPT_TYPES, flags);
        if(!hq) goto done;
        if(!WinHttpSendRequest(hq, WINHTTP_NO_ADDITIONAL_HEADERS, 0,
                               WINHTTP_NO_REQUEST_DATA, 0, 0, 0)) goto done;
        if(!WinHttpReceiveResponse(hq, NULL)) goto done;
        DWORD status = 0, sl = sizeof(status);
        if(!WinHttpQueryHeaders(hq, WINHTTP_QUERY_STATUS_CODE | WINHTTP_QUERY_FLAG_NUMBER,
                                WINHTTP_HEADER_NAME_BY_INDEX, &status, &sl, WINHTTP_NO_HEADER_INDEX))
            goto done;
        if(status != 200) goto done;
        DWORD total = 0;
        for(;;) {
            if(total + 1 >= cap) break;
            DWORD got = 0;
            if(!WinHttpReadData(hq, out + total, cap - 1 - total, &got)) goto done;
            if(got == 0) break;
            total += got;
        }
        out[total] = 0;
        ret = (int)total;
    }
done:
    if(hq) WinHttpCloseHandle(hq);
    if(hc) WinHttpCloseHandle(hc);
    if(hs) WinHttpCloseHandle(hs);
    return ret;
}

/* ---- 取 "key=value" 一行 ---- */
static int txt_field(const char *buf, const char *key, WCHAR *out, int cap)
{
    size_t kl = strlen(key);
    const char *p = buf;
    if(cap <= 0) return 0;
    out[0] = 0;
    if(strncmp(p, key, kl) != 0) {
        char pat[64];
        if(kl + 2 > sizeof(pat)) return 0;
        snprintf(pat, sizeof(pat), "\n%s", key);
        p = strstr(buf, pat);
        if(!p) return 0;
        p += 1;
    }
    p += kl;
    const char *e = strchr(p, '\n');
    size_t len = e ? (size_t)(e - p) : strlen(p);
    while(len && (p[len - 1] == '\r' || p[len - 1] == ' ' || p[len - 1] == '\t')) len--;
    int nw = MultiByteToWideChar(CP_UTF8, 0, p, (int)len, out, cap - 1);
    if(nw < 0) nw = 0;
    out[nw] = 0;
    return nw > 0;
}

static int upd_sha_valid(const WCHAR *s)
{
    if(wcslen(s) != 64) return 0;
    for(const WCHAR *p = s; *p; p++) {
        WCHAR c = *p;
        if(!((c >= L'0' && c <= L'9') || (c >= L'a' && c <= L'f') || (c >= L'A' && c <= L'F'))) return 0;
    }
    return 1;
}

static void to_hex(const unsigned char *in, DWORD n, WCHAR *out)
{
    static const WCHAR H[] = L"0123456789abcdef";
    for(DWORD i = 0; i < n; i++) {
        out[i * 2] = H[in[i] >> 4];
        out[i * 2 + 1] = H[in[i] & 15];
    }
    out[n * 2] = 0;
}

static int upd_hex_nibble(WCHAR c)
{
    if(c >= L'0' && c <= L'9') return (int)(c - L'0');
    if(c >= L'a' && c <= L'f') return (int)(c - L'a') + 10;
    if(c >= L'A' && c <= L'F') return (int)(c - L'A') + 10;
    return -1;
}

static int upd_hex_valid(const WCHAR *s, int n)
{
    if(!s || (int)wcslen(s) != n) return 0;
    for(const WCHAR *p = s; *p; p++)
        if(upd_hex_nibble(*p) < 0) return 0;
    return 1;
}

static int upd_hex_bytes(const WCHAR *s, unsigned char *out, int max)
{
    int n = s ? (int)wcslen(s) : -1;
    if(n < 0 || (n & 1) || n / 2 > max) return -1;
    for(int i = 0; i < n / 2; i++) {
        int hi = upd_hex_nibble(s[i * 2]), lo = upd_hex_nibble(s[i * 2 + 1]);
        if(hi < 0 || lo < 0) return -1;
        out[i] = (unsigned char)((hi << 4) | lo);
    }
    return n / 2;
}

/* 下载地址必须与更新地址同源（HTTPS、同主机、同端口），防止 /latest 被改写 */
static int upd_url_trusted(const WCHAR *u)
{
    URL_COMPONENTS a, b;
    WCHAR ah[256], uh[256], ap[1024], up[1024];
    if(!u || !u[0] || !APP_UPDATE_URL[0]) return 0;
    memset(&a, 0, sizeof(a));
    memset(&b, 0, sizeof(b));
    a.dwStructSize = sizeof(a);
    b.dwStructSize = sizeof(b);
    a.lpszHostName = ah; a.dwHostNameLength = 256; a.lpszUrlPath = ap; a.dwUrlPathLength = 1024;
    b.lpszHostName = uh; b.dwHostNameLength = 256; b.lpszUrlPath = up; b.dwUrlPathLength = 1024;
    if(!WinHttpCrackUrl(APP_UPDATE_URL, 0, 0, &a)) return 0;
    if(!WinHttpCrackUrl(u, 0, 0, &b)) return 0;
    ah[a.dwHostNameLength < 256 ? a.dwHostNameLength : 255] = 0;
    uh[b.dwHostNameLength < 256 ? b.dwHostNameLength : 255] = 0;
    up[b.dwUrlPathLength < 1024 ? b.dwUrlPathLength : 1023] = 0;
    if(a.nScheme != INTERNET_SCHEME_HTTPS || b.nScheme != INTERNET_SCHEME_HTTPS) return 0;
    if(a.nPort != b.nPort) return 0;
    if(_wcsicmp(ah, uh) != 0) return 0;
    if(up[0] != L'/') return 0;
    return 1;
}

/* RSA-2048 / PKCS#1 v1.5 / SHA-256 验签（hash32 = 安装包 SHA-256 摘要） */
static int upd_verify_sig(const unsigned char *hash32, const WCHAR *sig_hex)
{
    int ok = 0, modlen, explen;
    unsigned char mod[512], expb[16], sig[256], *blob = NULL;
    BCRYPT_ALG_HANDLE hAlg = NULL;
    BCRYPT_KEY_HANDLE hKey = NULL;
    size_t bloblen;
    if(!hash32 || !upd_hex_valid(sig_hex, UPD_SIG_HEX_LEN)) return 0;
    modlen = upd_hex_bytes(APP_UPD_PUBKEY_MOD, mod, sizeof(mod));
    explen = upd_hex_bytes(APP_UPD_PUBKEY_EXP, expb, sizeof(expb));
    if(modlen != 256 || explen < 1) return 0;
    if(upd_hex_bytes(sig_hex, sig, sizeof(sig)) != modlen) return 0;
    bloblen = sizeof(BCRYPT_RSAKEY_BLOB) + (size_t)explen + (size_t)modlen;
    blob = (unsigned char *)malloc(bloblen);
    if(!blob) return 0;
    {
        BCRYPT_RSAKEY_BLOB hdr;
        memset(&hdr, 0, sizeof(hdr));
        hdr.Magic = BCRYPT_RSAPUBLIC_MAGIC;
        hdr.BitLength = (ULONG)modlen * 8;
        hdr.cbPublicExp = (ULONG)explen;
        hdr.cbModulus = (ULONG)modlen;
        memcpy(blob, &hdr, sizeof(hdr));
        memcpy(blob + sizeof(hdr), expb, (size_t)explen);
        memcpy(blob + sizeof(hdr) + explen, mod, (size_t)modlen);
    }
    if(BCryptOpenAlgorithmProvider(&hAlg, BCRYPT_RSA_ALGORITHM, NULL, 0) >= 0 &&
       BCryptImportKeyPair(hAlg, NULL, BCRYPT_RSAPUBLIC_BLOB, &hKey, blob, (ULONG)bloblen, 0) >= 0) {
        BCRYPT_PKCS1_PADDING_INFO pi;
        pi.pszAlgId = BCRYPT_SHA256_ALGORITHM;
        ok = BCryptVerifySignature(hKey, &pi, (PUCHAR)hash32, 32, sig, (ULONG)modlen, BCRYPT_PAD_PKCS1) >= 0;
    }
    if(hKey) BCryptDestroyKey(hKey);
    if(hAlg) BCryptCloseAlgorithmProvider(hAlg, 0);
    free(blob);
    return ok;
}

/* ---- base64（notes_b64：更新说明） ---- */
static int b64val(WCHAR c)
{
    if(c >= L'A' && c <= L'Z') return (int)(c - L'A');
    if(c >= L'a' && c <= L'z') return (int)(c - L'a') + 26;
    if(c >= L'0' && c <= L'9') return (int)(c - L'0') + 52;
    if(c == L'+') return 62;
    if(c == L'/') return 63;
    return -1;
}
static unsigned char *b64_decode(const WCHAR *s, size_t *outlen)
{
    size_t n = wcslen(s);
    unsigned char *out = (unsigned char *)malloc(n / 4 * 3 + 8);
    if(!out) return NULL;
    size_t o = 0;
    int acc = 0, bits = 0;
    for(size_t i = 0; i < n; i++) {
        WCHAR c = s[i];
        if(c == L'=') break;
        int v = b64val(c);
        if(v < 0) continue;
        acc = ((acc << 6) | v) & 0xFFFFFF;
        bits += 6;
        if(bits >= 8) {
            bits -= 8;
            out[o++] = (unsigned char)((acc >> bits) & 0xFF);
        }
    }
    *outlen = o;
    return out;
}

static void upd_latest_url(WCHAR *out, size_t cap)
{
    WCHAR sep = wcschr(APP_UPDATE_URL, L'?') ? L'&' : L'?';
    swprintf(out, cap, L"%ls%lcfrom=%ls", APP_UPDATE_URL, sep, APP_VERSION);
}

/* ---- 检查线程 ---- */
static DWORD WINAPI upd_check_thread(LPVOID arg)
{
    int manual = (int)(INT_PTR)arg;
    static char buf[16384];
    static WCHAR nb64[8192];
    UpdInfo tmp;
    WCHAR szw[32], skip[32], uurl[1200];

#define UPD_CHECK_FAIL(m) do { upd_copy(g_upd_err, 256, (m)); \
        log_msg(L"检查更新失败: %ls", g_upd_err); \
        PostMessageW(g_hwnd, WM_APP_UPD, manual ? 11 : 10, 0); return 0; } while(0)

    memset(&tmp, 0, sizeof(tmp));
    upd_latest_url(uurl, 1200);
    log_msg(L"检查更新: %ls", uurl);
    if(http_get_text(uurl, buf, sizeof(buf)) <= 0)
        UPD_CHECK_FAIL(L"无法连接更新服务器，请检查网络或稍后再试。");
    if(!txt_field(buf, "version=", tmp.ver, 32) || !txt_field(buf, "url=", tmp.url, 1024) ||
       !txt_field(buf, "sha256=", tmp.sha, 80) || !txt_field(buf, "size=", szw, 32) ||
       !upd_sha_valid(tmp.sha) || !tmp.url[0])
        UPD_CHECK_FAIL(L"服务器返回的更新信息不完整，暂时无法更新。");

    log_msg(L"服务器版本 %ls (当前 %ls)", tmp.ver, APP_VERSION);
    if(ver_cmp(tmp.ver, APP_VERSION) == 0) {
        PostMessageW(g_hwnd, WM_APP_UPD, manual ? 21 : 20, 0);
        return 0;
    }
    if(!manual) {
        reg_get_sz(L"UpdSkip", skip, 32);
        if(wcscmp(skip, tmp.ver) == 0) {   /* 跳过此版本：必须清 busy，否则本次运行里手动「检查更新」会没反应 */
            log_msg(L"已跳过版本 %ls", tmp.ver);
            PostMessageW(g_hwnd, WM_APP_UPD, 20, 0);
            return 0;
        }
    }
    if(!upd_url_trusted(tmp.url)) UPD_CHECK_FAIL(L"更新信息里的下载地址不受信任，已停止更新。");
    if(!txt_field(buf, "sig=", tmp.sig, UPD_SIG_HEX_LEN + 8) || !upd_hex_valid(tmp.sig, UPD_SIG_HEX_LEN))
        UPD_CHECK_FAIL(L"服务器上的安装包没有签名，已拒绝更新。");
    if(txt_field(buf, "notes_b64=", nb64, 8192)) {
        size_t nb = 0;
        unsigned char *raw = b64_decode(nb64, &nb);
        if(raw) {
            int nw = MultiByteToWideChar(CP_UTF8, 0, (char *)raw, (int)nb, tmp.notes, UPD_NOTES_MAX - 1);
            if(nw < 0) nw = 0;
            tmp.notes[nw] = 0;
            for(WCHAR *p = tmp.notes; *p; p++) if(*p == L'\r') *p = L' ';
            free(raw);
        }
    }
    g_upd = tmp;
    g_upd_have = 1;
    PostMessageW(g_hwnd, WM_APP_UPD, 30, manual);
    return 0;
#undef UPD_CHECK_FAIL
}

/* ---- 写 PowerShell 更新脚本（UTF-8 BOM）：等主程序退出 → 解压 → 替换 exe → 重开 ---- */
static void wappend(WCHAR *buf, size_t cap, const WCHAR *s)
{
    size_t n = wcslen(buf);
    while(*s && n + 1 < cap) buf[n++] = *s++;
    buf[n] = 0;
}
static void upd_ps_esc(const WCHAR *src, WCHAR *dst, size_t cap)
{
    size_t o = 0;
    for(const WCHAR *p = src ? src : L""; *p && o + 3 < cap; p++) {
        if(*p == L'\'') { dst[o++] = L'\''; dst[o++] = L'\''; }
        else if(*p == L'\r' || *p == L'\n') dst[o++] = L' ';
        else dst[o++] = *p;
    }
    dst[o] = 0;
}
static int upd_write_script(const WCHAR *zip, WCHAR *ps_path, size_t cap)
{
    WCHAR tmpd[MAX_PATH], dir[MAX_PATH * 2], target[MAX_PATH * 2], ez[1024], tz[1024], dz[1024], line[2400];
    WCHAR *sl;
    size_t sc_cap = 16000;
    WCHAR *sc;

    GetTempPathW(MAX_PATH, tmpd);
    swprintf(dir, MAX_PATH * 2, L"%ls%ls", tmpd, UPD_TMP_NAME);
    CreateDirectoryW(dir, NULL);
    swprintf(ps_path, cap, L"%ls\\update.ps1", dir);
    if(!GetModuleFileNameW(NULL, target, MAX_PATH * 2)) return 0;
    upd_ps_esc(zip, ez, 1024);
    upd_ps_esc(target, tz, 1024);
    wcscpy(dz, tz);
    sl = wcsrchr(dz, L'\\');
    if(sl) sl[1] = 0;                 /* dz = 程序所在目录（带结尾反斜杠） */
    upd_ps_esc(dz, dz, 1024);

    sc = (WCHAR *)malloc(sc_cap * sizeof(WCHAR));
    if(!sc) return 0;
    sc[0] = 0;
    wappend(sc, sc_cap, L"$ErrorActionPreference = 'SilentlyContinue'\r\n");
    swprintf(line, 2400, L"try { Wait-Process -Id %lu -Timeout 45 -ErrorAction SilentlyContinue } catch {}\r\n",
             GetCurrentProcessId());
    wappend(sc, sc_cap, line);
    wappend(sc, sc_cap, L"Start-Sleep -Milliseconds 600\r\n");
    swprintf(line, 2400, L"$zip = '%ls'\r\n$target = '%ls'\r\n$dir = '%ls'\r\n", ez, tz, dz);
    wappend(sc, sc_cap, line);
    wappend(sc, sc_cap,
        L"$bak = $target + '.bak'\r\n"
        L"$stage = Join-Path $dir ('stage_' + (Get-Date -Format 'HHmmss'))\r\n"
        L"if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Recurse -Force }\r\n"
        L"try { Expand-Archive -LiteralPath $zip -DestinationPath $stage -Force -ErrorAction Stop } catch {}\r\n"
        L"$new = Get-ChildItem -LiteralPath $stage -Filter '*.exe' -File -ErrorAction SilentlyContinue | Select-Object -First 1\r\n"
        L"$ok = $false\r\n"
        L"if ($new) {\r\n"
        L"  for ($i = 0; $i -lt 40; $i++) {\r\n"
        L"    try {\r\n"
        L"      if (Test-Path -LiteralPath $bak) { Remove-Item -LiteralPath $bak -Force -ErrorAction Stop }\r\n"
        L"      if (Test-Path -LiteralPath $target) { Move-Item -LiteralPath $target -Destination $bak -Force -ErrorAction Stop }\r\n"
        L"      Copy-Item -LiteralPath $new.FullName -Destination $target -Force -ErrorAction Stop\r\n"
        L"      $ok = $true\r\n"
        L"      break\r\n"
        L"    } catch { Start-Sleep -Milliseconds 500 }\r\n"
        L"  }\r\n"
        L"}\r\n"
        L"if (-not $ok) {\r\n"
        L"  if ((-not (Test-Path -LiteralPath $target)) -and (Test-Path -LiteralPath $bak)) {\r\n"
        L"    try { Move-Item -LiteralPath $bak -Destination $target -Force } catch {}\r\n"
        L"  }\r\n"
        L"}\r\n"
        L"if (Test-Path -LiteralPath $target) { Start-Process -FilePath $target }\r\n"
        L"Start-Sleep -Seconds 2\r\n"
        L"try { Remove-Item -LiteralPath $stage -Recurse -Force } catch {}\r\n"
        L"try { Remove-Item -LiteralPath $zip -Force } catch {}\r\n"
        L"try { Remove-Item -LiteralPath $bak -Force } catch {}\r\n"
        L"try { Remove-Item -LiteralPath $PSCommandPath -Force } catch {}\r\n");
    {
        HANDLE hf = CreateFileW(ps_path, GENERIC_WRITE, 0, NULL, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
        int ok = 0;
        if(hf != INVALID_HANDLE_VALUE) {
            int need = WideCharToMultiByte(CP_UTF8, 0, sc, -1, NULL, 0, NULL, NULL);
            if(need > 0) {
                char *u = (char *)malloc((size_t)need + 3);
                if(u) {
                    u[0] = (char)0xEF; u[1] = (char)0xBB; u[2] = (char)0xBF;   /* UTF-8 BOM：PS 5.1 才能正确读中文路径 */
                    int n = WideCharToMultiByte(CP_UTF8, 0, sc, -1, u + 3, need, NULL, NULL);
                    if(n > 0) {
                        DWORD wr = 0;
                        ok = WriteFile(hf, u, (DWORD)(n - 1 + 3), &wr, NULL) && wr == (DWORD)(n - 1 + 3);
                    }
                    free(u);
                }
            }
            CloseHandle(hf);
        }
        free(sc);
        if(!ok) { DeleteFileW(ps_path); return 0; }
    }
    return 1;
}

/* ---- 下载线程 ---- */
static DWORD WINAPI upd_dl_thread(LPVOID unused)
{
    (void)unused;
    WCHAR errbuf[256];
    WCHAR tmpd[MAX_PATH], dir[MAX_PATH * 2], zip[MAX_PATH * 2], ps1[MAX_PATH * 2];
    WCHAR host[256], path[1024], hex[80];
    URL_COMPONENTS uc;
    HINTERNET hs = NULL, hc = NULL, hq = NULL;
    HANDLE f = INVALID_HANDLE_VALUE;
    BCRYPT_ALG_HANDLE hAlg = NULL;
    BCRYPT_HASH_HANDLE hHash = NULL;
    BYTE *buf = NULL;
    DWORD clen = 0;
    int ok = 0;

    errbuf[0] = 0;
    GetTempPathW(MAX_PATH, tmpd);
    swprintf(dir, MAX_PATH * 2, L"%ls%ls", tmpd, UPD_TMP_NAME);
    CreateDirectoryW(dir, NULL);
    swprintf(zip, MAX_PATH * 2, L"%ls\\update.zip", dir);
    DeleteFileW(zip);

    memset(&uc, 0, sizeof(uc));
    uc.dwStructSize = sizeof(uc);
    uc.lpszHostName = host; uc.dwHostNameLength = 256;
    uc.lpszUrlPath = path; uc.dwUrlPathLength = 1024;
    if(!upd_url_trusted(g_upd.url)) { upd_copy(errbuf, 256, L"更新下载地址不受信任，已拒绝"); goto out; }
    if(!WinHttpCrackUrl(g_upd.url, 0, 0, &uc)) { upd_copy(errbuf, 256, L"更新地址无效"); goto out; }
    hs = WinHttpOpen(L"ImgCommentUpdate/1.0", WINHTTP_ACCESS_TYPE_DEFAULT_PROXY,
                     WINHTTP_NO_PROXY_NAME, WINHTTP_NO_PROXY_BYPASS, 0);
    if(!hs) { upd_copy(errbuf, 256, L"无法初始化网络"); goto out; }
    hc = WinHttpConnect(hs, host, uc.nPort, 0);
    if(!hc) { upd_copy(errbuf, 256, L"无法连接更新服务器"); goto out; }
    {
        DWORD flags = (uc.nScheme == INTERNET_SCHEME_HTTPS) ? WINHTTP_FLAG_SECURE : 0;
        hq = WinHttpOpenRequest(hc, L"GET", path, NULL, WINHTTP_NO_REFERER,
                                WINHTTP_DEFAULT_ACCEPT_TYPES, flags);
    }
    if(!hq || !WinHttpSendRequest(hq, WINHTTP_NO_ADDITIONAL_HEADERS, 0, WINHTTP_NO_REQUEST_DATA, 0, 0, 0) ||
       !WinHttpReceiveResponse(hq, NULL)) {
        upd_copy(errbuf, 256, L"下载请求失败，请检查网络");
        goto out;
    }
    {
        DWORD status = 0, sl = sizeof(status);
        if(!WinHttpQueryHeaders(hq, WINHTTP_QUERY_STATUS_CODE | WINHTTP_QUERY_FLAG_NUMBER,
                                WINHTTP_HEADER_NAME_BY_INDEX, &status, &sl, WINHTTP_NO_HEADER_INDEX) ||
           status != 200) {
            upd_copy(errbuf, 256, L"下载失败（服务器返回错误）");
            goto out;
        }
        DWORD cl = 0, cll = sizeof(cl);
        if(WinHttpQueryHeaders(hq, WINHTTP_QUERY_CONTENT_LENGTH | WINHTTP_QUERY_FLAG_NUMBER,
                               WINHTTP_HEADER_NAME_BY_INDEX, &cl, &cll, WINHTTP_NO_HEADER_INDEX)) clen = cl;
    }
    f = CreateFileW(zip, GENERIC_WRITE, 0, NULL, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
    if(f == INVALID_HANDLE_VALUE) { upd_copy(errbuf, 256, L"无法写入临时文件"); goto out; }
    if(BCryptOpenAlgorithmProvider(&hAlg, BCRYPT_SHA256_ALGORITHM, NULL, 0) < 0 ||
       BCryptCreateHash(hAlg, &hHash, NULL, 0, NULL, 0, 0) < 0) {
        upd_copy(errbuf, 256, L"无法初始化校验算法");
        goto out;
    }
    buf = (BYTE *)malloc(65536);
    if(!buf) { upd_copy(errbuf, 256, L"内存不足"); goto out; }
    {
        unsigned long long total = 0;
        int lastpct = -1;
        for(;;) {
            DWORD got = 0;
            if(!WinHttpReadData(hq, buf, 65536, &got)) { upd_copy(errbuf, 256, L"下载中断，请重试"); goto out; }
            if(got == 0) break;
            DWORD wr = 0;
            if(!WriteFile(f, buf, got, &wr, NULL) || wr != got) {
                upd_copy(errbuf, 256, L"写入临时文件失败");
                goto out;
            }
            BCryptHashData(hHash, buf, got, 0);
            total += got;
            if(total > 20ULL * 1024 * 1024) { upd_copy(errbuf, 256, L"更新包过大"); goto out; }
            if(clen > 0) {
                int pct = (int)(total * 100 / clen);
                if(pct > 100) pct = 100;
                if(pct != lastpct) {
                    lastpct = pct;
                    if(g_hwnd) PostMessageW(g_hwnd, WM_APP_UPD, 1, (LPARAM)pct);
                }
            }
        }
        CloseHandle(f); f = INVALID_HANDLE_VALUE;
        UCHAR hash[32];
        if(BCryptFinishHash(hHash, hash, 32, 0) < 0) { upd_copy(errbuf, 256, L"计算校验值失败"); goto out; }
        to_hex(hash, 32, hex);
        if(!g_upd.sha[0] || _wcsicmp(hex, g_upd.sha) != 0) {
            upd_copy(errbuf, 256, L"下载文件校验失败（SHA-256 不匹配），请重试");
            goto out;
        }
        if(!upd_verify_sig(hash, g_upd.sig)) {
            upd_copy(errbuf, 256, L"更新包签名校验失败，已拒绝安装");
            goto out;
        }
        if(clen > 0 && total != clen) { upd_copy(errbuf, 256, L"下载不完整，请重试"); goto out; }
        ok = 1;
    }

out:
    if(buf) free(buf);
    if(hHash) BCryptDestroyHash(hHash);
    if(hAlg) BCryptCloseAlgorithmProvider(hAlg, 0);
    if(f != INVALID_HANDLE_VALUE) CloseHandle(f);
    if(hq) WinHttpCloseHandle(hq);
    if(hc) WinHttpCloseHandle(hc);
    if(hs) WinHttpCloseHandle(hs);
    if(!ok) {
        DeleteFileW(zip);
        upd_copy(g_upd_err, 256, errbuf[0] ? errbuf : L"更新失败");
        log_msg(L"下载/校验失败: %ls", g_upd_err);
        if(g_hwnd) PostMessageW(g_hwnd, WM_APP_UPD, 3, 0);
        return 0;
    }
    if(!upd_write_script(zip, ps1, MAX_PATH * 2)) {
        upd_copy(g_upd_err, 256, L"无法写入更新脚本");
        if(g_hwnd) PostMessageW(g_hwnd, WM_APP_UPD, 3, 0);
        return 0;
    }
    {
        WCHAR root[MAX_PATH], psexe[MAX_PATH * 2], cmd[MAX_PATH * 4];
        STARTUPINFOW si;
        PROCESS_INFORMATION pi;
        if(!GetEnvironmentVariableW(L"SystemRoot", root, MAX_PATH)) wcscpy(root, L"C:\\Windows");
        swprintf(psexe, MAX_PATH * 2, L"%ls\\System32\\WindowsPowerShell\\v1.0\\powershell.exe", root);
        swprintf(cmd, MAX_PATH * 4,
                 L"\"%ls\" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File \"%ls\"",
                 psexe, ps1);
        memset(&si, 0, sizeof(si)); si.cb = sizeof(si);
        memset(&pi, 0, sizeof(pi));
        if(!CreateProcessW(psexe, cmd, NULL, NULL, FALSE, CREATE_NO_WINDOW, NULL, NULL, &si, &pi)) {
            upd_copy(g_upd_err, 256, L"无法启动更新脚本");
            log_msg(L"无法启动更新脚本: %ls", psexe);
            if(g_hwnd) PostMessageW(g_hwnd, WM_APP_UPD, 3, 0);
            return 0;
        }
        CloseHandle(pi.hThread);
        CloseHandle(pi.hProcess);
    }
    log_msg(L"已启动更新脚本，准备退出");
    if(g_hwnd) {
        PostMessageW(g_hwnd, WM_APP_UPD, 4, 0);
        Sleep(400);
        PostMessageW(g_hwnd, WM_APP_UPD, 2, 0);
    }
    return 0;
}

static void upd_check(int manual)
{
    HANDLE t;
    if(g_upd_busy) return;
    if(!APP_UPDATE_URL[0]) {                 /* 仓库默认构建：没有更新服务器 */
        if(manual) MessageBoxW(g_hwnd,
            L"当前版本未配置更新服务器，无法自动更新。\n请到项目主页获取新版本。",
            L"ImgComment · 检查更新", MB_OK | MB_ICONINFORMATION);
        return;
    }
    g_upd_busy = 1;
    g_upd_err[0] = 0;
    if(manual && g_status) SetWindowTextW(g_status, L"正在检查更新…");
    t = CreateThread(NULL, 0, upd_check_thread, (LPVOID)(INT_PTR)manual, 0, NULL);
    if(t) CloseHandle(t);
    else {
        g_upd_busy = 0;
        upd_copy(g_upd_err, 256, L"无法启动检查线程");
        if(manual) {
            if(g_status) SetWindowTextW(g_status, L"");
            if(g_hwnd) PostMessageW(g_hwnd, WM_APP_UPD, 11, 0);
        }
    }
}

static void upd_start_install(void)
{
    HANDLE t;
    if(!g_upd_have || !g_upd_busy) return;
    g_upd_err[0] = 0;
    if(g_status) SetWindowTextW(g_status, L"正在下载更新… 0%");
    t = CreateThread(NULL, 0, upd_dl_thread, NULL, 0, NULL);
    if(t) CloseHandle(t);
    else {
        g_upd_busy = 0;
        upd_copy(g_upd_err, 256, L"无法启动下载线程");
        if(g_status) SetWindowTextW(g_status, L"");
        if(g_hwnd) PostMessageW(g_hwnd, WM_APP_UPD, 3, 0);
    }
}

/* ============================================================== */
/*  Owner-draw helpers                                            */
/* ============================================================== */
static void draw_round_rect(HDC dc,RECT *r,COLORREF clr,int rad){
    HPEN pn=CreatePen(PS_SOLID,0,clr),op=SelectObject(dc,pn);
    HBRUSH br=CreateSolidBrush(clr),ob=SelectObject(dc,br);
    RoundRect(dc,r->left,r->top,r->right,r->bottom,rad*2,rad*2);
    SelectObject(dc,ob);DeleteObject(br);SelectObject(dc,op);DeleteObject(pn);
}

/* Simple font (system default, bold) */
static void mkfnt(void){
    NONCLIENTMETRICSW nm={sizeof(nm)};SystemParametersInfoW(SPI_GETNONCLIENTMETRICS,sizeof(nm),&nm,0);
    nm.lfMessageFont.lfHeight=-13;nm.lfMessageFont.lfWeight=FW_BOLD;nm.lfMessageFont.lfQuality=CLEARTYPE_QUALITY;
    g_fnt=CreateFontIndirectW(&nm.lfMessageFont);g_hand=LoadCursorW(NULL,(LPCWSTR)IDC_HAND);
}

#define BN_INS 301
#define BN_PST 302
#define BN_UPD 303
#define BN_INF 304
#define BN_EXT 305
#define BN_LNK 306
#define BN_STS 307

static const WCHAR *B[]={L"📷  插入 / Insert",L"📋  粘贴 / Paste",L"🔄  检查更新 / Update",L"ℹ   帮助 / Help",L"✕   退出 / Exit"};
static int    BID[]={BN_INS,BN_PST,BN_UPD,BN_INF,BN_EXT};
static COLORREF BCLR[]={RGB(75,130,220),RGB(75,130,220),RGB(95,140,185),RGB(130,140,155),RGB(170,120,110)};
static COLORREF BHVR[]={RGB(95,150,240),RGB(95,150,240),RGB(115,160,205),RGB(150,160,175),RGB(190,140,130)};
#define NBTN 5
#define BH 32
#define BG 6

/* ============================================================== */
/*  WndProc                                                       */
/* ============================================================== */
static LRESULT CALLBACK WndProc(HWND h,UINT m,WPARAM w,LPARAM l)
{
    static int hover=-1;
    switch(m){
    case WM_CREATE:{
        mkfnt();HWND p=h;int y=10;g_hwnd=h;
        for(int i=0;i<NBTN;i++){
            CreateWindowW(L"BUTTON",B[i],WS_VISIBLE|WS_CHILD|BS_OWNERDRAW,10,y,200,BH,p,(HMENU)(INT_PTR)BID[i],g_hInst,NULL);
            if(g_fnt)SendMessageW(GetDlgItem(p,BID[i]),WM_SETFONT,(WPARAM)g_fnt,TRUE);y+=BH+BG;
        }
        y+=2;CreateWindowW(L"STATIC",L"",WS_VISIBLE|WS_CHILD|SS_ETCHEDHORZ,10,y,200,2,p,NULL,NULL,NULL);y+=8;
        HWND hl=CreateWindowW(L"STATIC",L"https://github.com/xiaoyu7044/imgcomment",WS_VISIBLE|WS_CHILD|SS_NOTIFY|SS_CENTER,10,y,200,18,p,(HMENU)(INT_PTR)BN_LNK,g_hInst,NULL);
        if(g_fnt)SendMessageW(hl,WM_SETFONT,(WPARAM)g_fnt,TRUE);
        y+=20;
        g_status=CreateWindowW(L"STATIC",L"",WS_VISIBLE|WS_CHILD|SS_CENTER,10,y,200,18,p,(HMENU)(INT_PTR)BN_STS,g_hInst,NULL);
        if(g_status&&g_fnt)SendMessageW(g_status,WM_SETFONT,(WPARAM)g_fnt,TRUE);
        return 0;
    }
    case WM_CTLCOLORSTATIC:{
        HDC dc=(HDC)w;
        SetBkMode(dc,TRANSPARENT);
        SetDCBrushColor(dc,C_BG);
        if(GetDlgCtrlID((HWND)l)==BN_LNK){SetTextColor(dc,C_LINK);return (LRESULT)GetStockObject(DC_BRUSH);}
        SetTextColor(dc,RGB(80,90,105));
        return (LRESULT)GetStockObject(DC_BRUSH);
    }
    case WM_APP_UPD:{
        int code=(int)w;
        if(code==1){
            WCHAR st[128];
            if(g_status){wsprintfW(st,L"正在下载更新… %d%%",(int)l);SetWindowTextW(g_status,st);}
        }else if(code==2){
            PostQuitMessage(0);
        }else if(code==3){
            WCHAR st[600];
            swprintf(st,600,L"更新失败：%ls\n\n请稍后重试，或重新下载完整安装包。",g_upd_err);
            g_upd_busy=0;
            if(g_status)SetWindowTextW(g_status,L"");
            MessageBoxW(h,st,L"ImgComment · 更新失败",MB_OK|MB_ICONERROR);
        }else if(code==4){
            if(g_status)SetWindowTextW(g_status,L"正在安装更新，程序即将重启…");
        }else if(code==10){
            g_upd_busy=0;
        }else if(code==11){
            WCHAR st[600];
            g_upd_busy=0;
            if(g_status)SetWindowTextW(g_status,L"");
            swprintf(st,600,L"%ls",g_upd_err[0]?g_upd_err:L"检查更新失败");
            MessageBoxW(h,st,L"ImgComment · 检查更新",MB_OK|MB_ICONWARNING);
        }else if(code==20){
            g_upd_busy=0;
        }else if(code==21){
            WCHAR st[256];
            g_upd_busy=0;
            if(g_status)SetWindowTextW(g_status,L"");
            swprintf(st,256,L"当前已是最新版本 v%ls",APP_VERSION);
            MessageBoxW(h,st,L"ImgComment · 检查更新",MB_OK|MB_ICONINFORMATION);
        }else if(code==30){
            int manual=(int)l;
            WCHAR st[1600];
            int r;
            const WCHAR *nt=g_upd.notes[0]?g_upd.notes:L"（没有填写更新说明）";
            if(ver_cmp(g_upd.ver,APP_VERSION)<0)
                swprintf(st,1600,L"服务器已把发布版本切换为 v%ls（当前 v%ls）。\n\n%ls\n\n「是」立即更新\n「否」跳过此版本\n「取消」稍后再说",g_upd.ver,APP_VERSION,nt);
            else
                swprintf(st,1600,L"发现新版本 v%ls（当前 v%ls）。\n\n%ls\n\n「是」立即更新\n「否」跳过此版本\n「取消」稍后再说",g_upd.ver,APP_VERSION,nt);
            r=MessageBoxW(h,st,L"ImgComment · 发现新版本",MB_YESNOCANCEL|MB_ICONINFORMATION);
            if(r==IDYES){
                upd_start_install();
            }else{
                g_upd_busy=0;
                if(r==IDNO)reg_set_sz(L"UpdSkip",g_upd.ver);
                if(g_status)SetWindowTextW(g_status,L"");
            }
        }
        return 0;
    }
    case WM_SETCURSOR:{
        HWND cw=(HWND)w;
        if(cw==GetDlgItem(h,BN_LNK)){SetCursor(g_hand);SetWindowLongPtrW(h,DWLP_MSGRESULT,TRUE);return TRUE;}
        return DefWindowProcW(h,m,w,l);
    }
    case WM_DRAWITEM:{
        LPDRAWITEMSTRUCT is=(LPDRAWITEMSTRUCT)l;int idx=-1;
        for(int j=0;j<NBTN;j++)if(BID[j]==is->CtlID){idx=j;break;}
        if(idx<0)return TRUE;
        BOOL hv=(hover==is->CtlID);COLORREF bg=hv?BHVR[idx]:BCLR[idx];
        draw_round_rect(is->hDC,&is->rcItem,bg,4);
        SetBkMode(is->hDC,TRANSPARENT);SetTextColor(is->hDC,RGB(255,255,255));
        RECT tr=is->rcItem;tr.left+=8;
        DrawTextW(is->hDC,B[idx],(int)wcslen(B[idx]),&tr,DT_VCENTER|DT_SINGLELINE|DT_LEFT);return TRUE;
    }
    case WM_MOUSEMOVE:{
        POINT pt={LOWORD(l),HIWORD(l)};HWND c=ChildWindowFromPoint(h,pt);int nh=-1;
        if(c){int id=GetDlgCtrlID(c);for(int j=0;j<NBTN;j++)if(BID[j]==id){nh=id;break;}}
        if(nh!=hover){hover=nh;for(int j=0;j<NBTN;j++){HWND b=GetDlgItem(h,BID[j]);if(b)InvalidateRect(b,NULL,TRUE);}}
        return 0;
    }
    case WM_COMMAND:
        switch(LOWORD(w)){
        case BN_INS:{
            OPENFILENAMEW of={sizeof(of),0};WCHAR p[MAX_PATH]={0};
            of.lpstrFilter=L"Images (*.jpg;*.png;*.bmp)\0*.jpg;*.jpeg;*.png;*.bmp\0All\0*.*\0";
            of.lpstrFile=p;of.nMaxFile=MAX_PATH;of.lpstrTitle=L"选择图片 / Select Image";
            of.Flags=OFN_FILEMUSTEXIST|OFN_HIDEREADONLY;
            if(GetOpenFileNameW(&of))x_ins(p);return 0;
        }
        case BN_PST:x_paste();return 0;
        case BN_UPD:upd_check(1);return 0;
        case BN_INF:show_help();return 0;
        case BN_LNK:ShellExecuteW(NULL,L"open",L"https://github.com/xiaoyu7044/imgcomment",NULL,NULL,SW_SHOW);return 0;
        case BN_EXT:PostQuitMessage(0);return 0;
        }
        return 0;
    case WM_DESTROY:case WM_CLOSE:PostQuitMessage(0);return 0;
    }
    return DefWindowProcW(h,m,w,l);
}

/* ============================================================== */
/*  Entry                                                         */
/* ============================================================== */
int WINAPI WinMain(HINSTANCE h,HINSTANCE,LPSTR,int s)
{
    SetUnhandledExceptionFilter(crash_handler);
    g_hInst=h;CoInitializeEx(NULL,COINIT_APARTMENTTHREADED);InitCommonControls();
    log_open();log_msg(L"启动 ImgComment v%ls",APP_VERSION);
    WNDCLASSW wc={0};wc.lpfnWndProc=WndProc;wc.hInstance=h;
    wc.hIcon=LoadIconW(h,MAKEINTRESOURCEW(1));
    wc.hCursor=LoadCursorW(NULL,(LPCWSTR)IDC_ARROW);
    wc.hbrBackground=CreateSolidBrush(C_BG);wc.lpszClassName=L"ICV11";
    if(!RegisterClassW(&wc)){CoUninitialize();return 1;}
    int W=220,H=10+NBTN*(BH+BG)+2+8+20+18+4;RECT r={0,0,W,H};
    AdjustWindowRectEx(&r,WS_OVERLAPPED|WS_CAPTION|WS_SYSMENU|WS_MINIMIZEBOX,FALSE,WS_EX_TOPMOST);
    HWND hw=CreateWindowExW(WS_EX_TOPMOST,L"ICV11",L"ImgComment v" APP_VERSION L" · Excel 图片批注工具",
        WS_OVERLAPPED|WS_CAPTION|WS_SYSMENU|WS_VISIBLE|WS_MINIMIZEBOX,
        CW_USEDEFAULT,CW_USEDEFAULT,r.right-r.left,r.bottom-r.top,NULL,NULL,h,NULL);
    if(!hw){CoUninitialize();return 1;}
    SetWindowPos(hw,HWND_TOPMOST,0,0,0,0,SWP_NOMOVE|SWP_NOSIZE);ShowWindow(hw,s);
    upd_check(0);                       /* 启动后后台检查一次（未注入更新地址时为空操作） */
    MSG msg;while(GetMessageW(&msg,NULL,0,0)){TranslateMessage(&msg);DispatchMessageW(&msg);}
    if(g_xl){g_xl->lpVtbl->Release(g_xl);}
    if(g_gp)GdiplusShutdown(g_gp);if(g_fnt)DeleteObject(g_fnt);
    if(g_log)fclose(g_log);
    CoUninitialize();return 0;
}
