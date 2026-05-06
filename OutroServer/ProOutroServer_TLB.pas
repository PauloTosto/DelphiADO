unit ProOutroServer_TLB;

// ************************************************************************ //
// WARNING
// -------
// The types declared in this file were generated from data read from a
// Type Library. If this type library is explicitly or indirectly (via
// another type library referring to this type library) re-imported, or the
// 'Refresh' command of the Type Library Editor activated while editing the
// Type Library, the contents of this file will be regenerated and all
// manual modifications will be lost.
// ************************************************************************ //

// $Rev: 31855 $
// File generated on 25/10/2012 16:47:44 from Type Library described below.

// ************************************************************************  //
// Type Lib: C:\PROJ_2002\DELPHI6_ADO\OutroServer\ProOutroServer (1)
// LIBID: {AC36BCA3-76D0-4CBF-82C8-6A86F9740B83}
// LCID: 0
// Helpfile:
// HelpString:
// DepndLst:
//   (1) v2.0 stdole, (C:\Windows\system32\stdole2.tlb)
//   (2) v1.0 Midas, (C:\Windows\system32\midas.dll)
//   (3) v4.0 StdVCL, (C:\Windows\system32\stdvcl40.dll)
//   (4) v6.0 ADODB, (C:\Program Files\Common Files\System\ado\msado15.dll)
//   (5) v6.0 ADOR, (C:\Program Files\Common Files\System\ado\msador15.dll)
//   (6) v6.0 ADOX, (C:\Program Files\Common Files\System\ado\msadox.dll)
// ************************************************************************ //
{$TYPEDADDRESS OFF} // Unit must be compiled without type-checked pointers.
{$WARN SYMBOL_PLATFORM OFF}
{$WRITEABLECONST ON}
{$VARPROPSETTER ON}
{$ALIGN 4}
interface

uses Windows, ActiveX, ADODB_TLB, ADOR_TLB, ADOX_TLB, Classes, Graphics, Midas,
OleServer, StdVCL, Variants;


// *********************************************************************//
// GUIDS declared in the TypeLibrary. Following prefixes are used:
//   Type Libraries     : LIBID_xxxx
//   CoClasses          : CLASS_xxxx
//   DISPInterfaces     : DIID_xxxx
//   Non-DISP interfaces: IID_xxxx
// *********************************************************************//
const
  // TypeLibrary Major and minor versions
  ProOutroServerMajorVersion = 1;
  ProOutroServerMinorVersion = 0;

  LIBID_ProOutroServer: TGUID = '{AC36BCA3-76D0-4CBF-82C8-6A86F9740B83}';

  IID_IOutroServer: TGUID = '{A0B1B4B7-142A-4E17-96AE-60F4942BF43A}';
  CLASS_OutroServer: TGUID = '{32BBF90B-E7AE-423C-8AAB-0BA7EE890429}';
type

// *********************************************************************//
// Forward declaration of types defined in TypeLibrary
// *********************************************************************//
  IOutroServer = interface;
  IOutroServerDisp = dispinterface;

// *********************************************************************//
// Declaration of CoClasses defined in Type Library
// (NOTE: Here we map each CoClass to its Default Interface)
// *********************************************************************//
  OutroServer = IOutroServer;


// *********************************************************************//
// Interface: IOutroServer
// Flags:     (4416) Dual OleAutomation Dispatchable
// GUID:      {A0B1B4B7-142A-4E17-96AE-60F4942BF43A}
// *********************************************************************//
  IOutroServer = interface(IAppServer)
    ['{A0B1B4B7-142A-4E17-96AE-60F4942BF43A}']
    function Method1(const strsql: WideString): Recordset; stdcall;
  end;

// *********************************************************************//
// DispIntf:  IOutroServerDisp
// Flags:     (4416) Dual OleAutomation Dispatchable
// GUID:      {A0B1B4B7-142A-4E17-96AE-60F4942BF43A}
// *********************************************************************//
  IOutroServerDisp = dispinterface
    ['{A0B1B4B7-142A-4E17-96AE-60F4942BF43A}']
    function Method1(const strsql: WideString): Recordset; dispid 301;
    function AS_ApplyUpdates(const ProviderName: WideString; Delta: OleVariant; MaxErrors: Integer;
                             out ErrorCount: Integer; var OwnerData: OleVariant): OleVariant; dispid 20000000;
    function AS_GetRecords(const ProviderName: WideString; Count: Integer; out RecsOut: Integer;
                           Options: Integer; const CommandText: WideString; var Params: OleVariant;
                           var OwnerData: OleVariant): OleVariant; dispid 20000001;
    function AS_DataRequest(const ProviderName: WideString; Data: OleVariant): OleVariant; dispid 20000002;
    function AS_GetProviderNames: OleVariant; dispid 20000003;
    function AS_GetParams(const ProviderName: WideString; var OwnerData: OleVariant): OleVariant; dispid 20000004;
    function AS_RowRequest(const ProviderName: WideString; Row: OleVariant; RequestType: Integer;
                           var OwnerData: OleVariant): OleVariant; dispid 20000005;
    procedure AS_Execute(const ProviderName: WideString; const CommandText: WideString;
                         var Params: OleVariant; var OwnerData: OleVariant); dispid 20000006;
  end;

// *********************************************************************//
// The Class CoOutroServer provides a Create and CreateRemote method to
// create instances of the default interface IOutroServer exposed by
// the CoClass OutroServer. The functions are intended to be used by
// clients wishing to automate the CoClass objects exposed by the
// server of this typelibrary.
// *********************************************************************//
  CoOutroServer = class
    class function Create: IOutroServer;
    class function CreateRemote(const MachineName: string): IOutroServer;
  end;

implementation

uses ComObj;

class function CoOutroServer.Create: IOutroServer;
begin
  Result := CreateComObject(CLASS_OutroServer) as IOutroServer;
end;

class function CoOutroServer.CreateRemote(const MachineName: string): IOutroServer;
begin
  Result := CreateRemoteComObject(MachineName, CLASS_OutroServer) as IOutroServer;
end;

end.

