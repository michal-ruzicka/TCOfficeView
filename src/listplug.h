// SPDX-License-Identifier: Apache-2.0
// Copyright 2026 Michal Růžička <ruzicka.mich@gmail.com>

/*
 * Total Commander Lister Plugin API.
 * Minimal subset — see the official TC writers' guide for the full spec:
 * https://www.ghisler.ch/wiki/index.php?title=Lister_plugin_writers_guide
 */
#ifndef LISTPLUG_H
#define LISTPLUG_H

#include <windows.h>

// Show flags
#define lcp_wraptext     1
#define lcp_fittowindow  2
#define lcp_ansi         4
#define lcp_ascii        8
#define lcp_variable     12
#define lcp_forceshow    16
#define lcp_fitlargeronly 32
#define lcp_center        64
#define lcp_darkmode      128   // Total Commander runs in dark mode
#define lcp_darkmodenative 256  // ... and the plugin may use native dark controls

// The values follow Total Commander's listplug.h, as mirrored by Double
// Commander's sdk/wlxplugin.pas. Nothing in TCOfficeView reads them yet.

// Commands
#define lc_copy        1
#define lc_newparams   2
#define lc_selectall   3
#define lc_setpercent  4

// ListLoadNext return codes.  Per the TC plugin writers' guide:
//
//   LISTPLUGIN_OK    (0)  — file was loaded successfully; TC keeps the
//                           Lister window and displays it.
//   LISTPLUGIN_ERROR (1)  — file could not be loaded; TC CLOSES the
//                           Lister window and re-opens the file with
//                           the next configured Lister plugin or its
//                           built-in viewer.
//
// ListSendCommand answers with the same two values: LISTPLUGIN_OK when
// the command was carried out, LISTPLUGIN_ERROR otherwise.
//
// Note: these constants are NOT in TC's stock listplug.h — they live
// only in the prose documentation — but the numeric convention is
// what TC enforces at run time.
#define LISTPLUGIN_OK    0
#define LISTPLUGIN_ERROR 1

// Passed to ListSetDefaultParams.  DefaultIniName is ANSI and lies in the
// directory of Total Commander's wincmd.ini.
typedef struct {
    int   size;
    DWORD PluginInterfaceVersionLow;
    DWORD PluginInterfaceVersionHi;
    char  DefaultIniName[MAX_PATH];
} ListDefaultParamStruct;

#ifdef __cplusplus
extern "C" {
#endif

HWND  __stdcall ListLoad(HWND ParentWin, char* FileToLoad, int ShowFlags);
HWND  __stdcall ListLoadW(HWND ParentWin, wchar_t* FileToLoad, int ShowFlags);
int   __stdcall ListLoadNext(HWND ParentWin, HWND PluginWin, char* FileToLoad, int ShowFlags);
int   __stdcall ListLoadNextW(HWND ParentWin, HWND PluginWin, wchar_t* FileToLoad, int ShowFlags);
void  __stdcall ListCloseWindow(HWND ListWin);
void  __stdcall ListGetDetectString(char* DetectString, int maxlen);
int   __stdcall ListSendCommand(HWND ListWin, int Command, int Parameter);
void  __stdcall ListSetDefaultParams(ListDefaultParamStruct* dps);

#ifdef __cplusplus
}
#endif

#endif // LISTPLUG_H
