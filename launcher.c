#define UNICODE
#define _UNICODE
#include <windows.h>
#include <commdlg.h>
#include <wchar.h>
#include <stdio.h>

#ifdef LSA_300S
#define RULE_ARG L" --300s"
#define APP_TITLE L"LSA 报告筛选工具 v1.3.2-300s"
#else
#define RULE_ARG L""
#define APP_TITLE L"LSA 报告筛选工具 v1.3.2"
#endif

int WINAPI wWinMain(HINSTANCE hi,HINSTANCE prev,LPWSTR args,int show){
    static wchar_t base[32768],files[65536]={0},output[32768]=L"LSA筛选报告.xlsx",cmd[131072],python[32768],script[32768],selected[3][32768];
    GetModuleFileNameW(NULL,base,32768);wchar_t *slash=wcsrchr(base,L'\\');if(!slash)return 1;*slash=0;
#ifdef LSA_300S
    wcscpy(output,L"LSA筛选报告-300s.xlsx");
    MessageBoxW(NULL,L"请选择三份 LSA Excel 报告（按住 Ctrl 多选）。\n\nC 取样品最高浓度（M），ka、kd 按表头读取。\n筛选：最高浓度 Response≥10；1 ≤ (ka×C+kd)×300 ≤ 3；Res sd<10%×Rmax。\n多份通过时选最高浓度最低的一份。\n各报告最高浓度 Response 均<10 RU：标记无结合。\n任何样品无合格结果时均保留1000 nM原结果，并标记结论。\n最终样品数量和标识必须与原报告一致，请在版本对比页查看差异。\n\n曲线自动按 Excel 2021 兼容格式导出，请在结果汇总中排序。源文件不会被修改。",L"LSA 报告筛选工具 v1.3.2-300s",MB_OK|MB_ICONINFORMATION);
#else
    MessageBoxW(NULL,L"请选择三份 LSA Excel 报告（按住 Ctrl 多选）。\n\n自动检索KD表头，不固定列。\n筛选：最高浓度 Response≥10；最高浓度≥10×KD；Res sd<10%×Rmax。\n多份通过时选最高浓度最低的一份。\n各报告最高浓度 Response 均<10 RU：标记无结合。\n任何样品无合格结果时均保留1000 nM原结果，并标记结论。\n最终样品数量和标识必须与原报告一致，可在数量核对页查看。\n\n曲线自动按 Excel 2021 兼容格式导出，请在结果汇总中排序。源文件不会被修改。",L"LSA 报告筛选工具 v1.3.2",MB_OK|MB_ICONINFORMATION);
#endif
    OPENFILENAMEW ofn={0};ofn.lStructSize=sizeof(ofn);ofn.lpstrFilter=L"Excel 报告 (*.xlsx)\0*.xlsx\0\0";ofn.lpstrFile=files;ofn.nMaxFile=65536;ofn.Flags=OFN_ALLOWMULTISELECT|OFN_EXPLORER|OFN_FILEMUSTEXIST|OFN_NOCHANGEDIR;ofn.lpstrTitle=L"选择三份 LSA 报告";
    if(!GetOpenFileNameW(&ofn))return 0;
    wchar_t *p=files+wcslen(files)+1;int n=0;
    if(!*p){MessageBoxW(NULL,L"需要同时选择三份不同报告。",L"选择错误",MB_OK|MB_ICONERROR);return 1;}
    while(*p && n<3){_snwprintf(selected[n],32768,L"%ls\\%ls",files,p);n++;p+=wcslen(p)+1;}
    if(n!=3||*p){MessageBoxW(NULL,L"请恰好选择三份报告。",L"选择错误",MB_OK|MB_ICONERROR);return 1;}
    ofn.lpstrFile=output;ofn.nMaxFile=32768;ofn.Flags=OFN_OVERWRITEPROMPT|OFN_PATHMUSTEXIST|OFN_NOCHANGEDIR;ofn.lpstrDefExt=L"xlsx";ofn.lpstrTitle=L"保存筛选后的报告";
    if(!GetSaveFileNameW(&ofn))return 0;
    for(int i=0;i<3;i++)if(_wcsicmp(output,selected[i])==0){MessageBoxW(NULL,L"输出不能覆盖输入报告。",L"保存错误",MB_OK|MB_ICONERROR);return 1;}
    _snwprintf(python,32768,L"%ls\\runtime\\python.exe",base);_snwprintf(script,32768,L"%ls\\processor.py",base);
    _snwprintf(cmd,131072,L"\"%ls\" -I \"%ls\" \"%ls\" \"%ls\" \"%ls\" \"%ls\"" RULE_ARG,python,script,output,selected[0],selected[1],selected[2]);
    STARTUPINFOW si={0};si.cb=sizeof(si);PROCESS_INFORMATION pi={0};
    if(!CreateProcessW(python,cmd,NULL,NULL,FALSE,CREATE_NO_WINDOW,NULL,base,&si,&pi)){MessageBoxW(NULL,L"无法启动处理程序。请完整解压压缩包，保留 runtime 文件夹。",L"启动失败",MB_OK|MB_ICONERROR);return 1;}
    HWND wait=CreateWindowExW(WS_EX_TOPMOST,L"STATIC",L"正在筛选并生成报告，请稍候……",WS_VISIBLE|WS_CAPTION|SS_CENTER, CW_USEDEFAULT,CW_USEDEFAULT,420,90,NULL,NULL,hi,NULL);
    DWORD rc;while(WaitForSingleObject(pi.hProcess,100)==WAIT_TIMEOUT){MSG msg;while(PeekMessageW(&msg,NULL,0,0,PM_REMOVE)){TranslateMessage(&msg);DispatchMessageW(&msg);}}
    GetExitCodeProcess(pi.hProcess,&rc);CloseHandle(pi.hProcess);CloseHandle(pi.hThread);DestroyWindow(wait);
    MessageBoxW(NULL,rc?L"处理失败。请查看输出文件同名的 .log.txt 获取原因。":L"处理完成！已生成筛选报告及同名 .log.txt 统计文件。",APP_TITLE,MB_OK|(rc?MB_ICONERROR:MB_ICONINFORMATION));return rc?1:0;
}
