# Wine 11.0 with patches for Microsoft Access

This branch is Wine 11.0 (tag `wine-11.0`) with nine patches that let the Microsoft Access 2016 runtime, 32-bit and
64-bit, run applications with VBA code: form and report modules compile and their event procedures run, Access's own
functions work in queries, and `WScript.Shell.RegDelete` works. Everything else is upstream Wine 11.0, unchanged.

None of these patches has been reviewed upstream.

| Commit | Change | Origin |
|---|---|---|
| oleaut32: Treat interfaces with TYPEFLAG_FDISPATCHABLE as an IDispatch | VBA sees a dual class interface's real function count and vtable size | wine-staging (`oleaut32_typelib_dispatch`, Wine bug 31675) |
| oleaut32: Let ICreateTypeInfo2 on a dual interface's other view change the interface | class members VBA adds through the other view are kept | ours; follows Windows' behaviour as observed through VBA, not documentation |
| oleaut32: Implement SetFuncCustData, SetParamCustData, SetVarCustData and SetImplTypeCustData | VBA's custom data on class members | ours |
| oleaut32: Accept more VARTYPEs as type library custom data | custom data values other than VT_I4 and VT_BSTR | ours |
| oleaut32: Look up an imported type library for the process's own bitness too | a 64-bit process loading a win32 type library (the x64 runtime's MSACC.OLB) finds the libraries it imports | ours |
| oleaut32: Implement ICreateTypeLib2::DeleteTypeInfo | 64-bit VBA rebuilding a form module | ours |
| oleaut32: Scale cbSizeVft of a loaded type library of the other bitness | 64-bit VBA adding members to an interface from a win32 library | ours; follows Windows' behaviour as observed through VBA, not documentation |
| wshom: Implement WshShell.RegDelete | applications that remove registry entries they added | ours |
| oleaut32: Give application object coclasses an instance variable for AddressOfMember | Access's functions (Nz, DLookup, DCount, Eval, CurrentUser) in SQL | ours; derived by comparing AddressOfMember on an application object coclass with Windows 7's oleaut32.dll and Wine's, not from documentation |

Only `dlls/oleaut32` and `dlls/wshom.ocx` change. A build of those two DLLs from this branch can replace the ones of a
Wine 11.0 installation.
