// PentPdf resource ids. Framework code never includes this file.
#pragma once

#define WAML_RESOURCE_TYPE  L"WAML_DOC"
#define IDR_WAML_PENT       301
#define IDI_APP             303

#define IDR_SVG_ZOOM_OUT    401
#define IDR_SVG_ZOOM_IN     402
#define IDR_SVG_PAGE_PREV   403
#define IDR_SVG_PAGE_NEXT   404
#define IDR_SVG_PEN_FINE    405
#define IDR_SVG_PEN_MEDIUM  406
#define IDR_SVG_PEN_BOLD    407
#define IDR_SVG_EXPAND_ALL  408
#define IDR_SVG_COLLAPSE_ALL 409
#define IDR_SVG_EDIT_NOTE   410
#define IDR_SVG_DELETE      411

#ifndef WUI_VERSION_MAJOR
#define WUI_VERSION_MAJOR 1
#endif
#ifndef WUI_VERSION_MINOR
#define WUI_VERSION_MINOR 1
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
