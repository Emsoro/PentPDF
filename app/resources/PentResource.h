// PentPdf resource ids. Framework code never includes this file.
#pragma once

#define WAML_RESOURCE_TYPE  L"WAML_DOC"
#define IDR_WAML_PENT       301
#define IDI_APP             303

#ifndef WUI_VERSION_MAJOR
#define WUI_VERSION_MAJOR 1
#endif
#ifndef WUI_VERSION_MINOR
#define WUI_VERSION_MINOR 0
#endif
#ifndef WUI_VERSION_PATCH
#define WUI_VERSION_PATCH 0
#endif
#ifndef WUI_VERSION_BUILD
#define WUI_VERSION_BUILD 0
#endif

#define WUI_VERSION_COMMA WUI_VERSION_MAJOR, WUI_VERSION_MINOR, WUI_VERSION_PATCH, WUI_VERSION_BUILD
#define WUI_STR2(x) #x
#define WUI_STR(x) WUI_STR2(x)
#define WUI_VERSION_STR WUI_STR(WUI_VERSION_MAJOR) "." WUI_STR(WUI_VERSION_MINOR) "." \
                        WUI_STR(WUI_VERSION_PATCH) "." WUI_STR(WUI_VERSION_BUILD)
