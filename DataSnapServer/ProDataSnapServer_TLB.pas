unit ProDataSnapServer_TLB;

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
// File generated on 25/10/2012 07:59:44 from Type Library described below.

// ************************************************************************  //
// Type Lib: C:\PROJ_2002\DELPHI6_ADO\DataSnapServer\ProDataSnapServer (1)
// LIBID: {00514833-4D14-4877-A43D-D8BC495122B7}
// LCID: 0
// Helpfile:
// HelpString:
// DepndLst:
//   (1) v2.0 stdole, (C:\Windows\system32\stdole2.tlb)
//   (2) v1.0 Midas, (C:\Windows\system32\midas.dll)
//   (3) v4.0 StdVCL, (C:\Windows\system32\stdvcl40.dll)
// ************************************************************************ //
{$TYPEDADDRESS OFF} // Unit must be compiled without type-checked pointers.
{$WARN SYMBOL_PLATFORM OFF}
{$WRITEABLECONST ON}
{$VARPROPSETTER ON}
{$ALIGN 4}
interface

uses Windows, ActiveX, Classes, Graphics, Midas, OleServer, StdVCL, Variants;



// *********************************************************************//
// GUIDS declared in the TypeLibrary. Following prefixes are used:
//   Type Libraries     : LIBID_xxxx
//   CoClasses          : CLASS_xxxx
//   DISPInterfaces     : DIID_xxxx
//   Non-DISP interfaces: IID_xxxx
// *********************************************************************//
const
  // TypeLibrary Major and minor versions
  ProDataSnapServerMajorVersion = 1;
  ProDataSnapServerMinorVersion = 0;

  LIBID_ProDataSnapServer: TGUID = '{00514833-4D14-4877-A43D-D8BC495122B7}';

  IID_IServerParceiro: TGUID = '{C81A9EA9-188B-447C-96F1-89F9B0E4B0A5}';
  CLASS_ServerParceiro: TGUID = '{D6ED424F-FBFA-45D3-B0AC-1CB32CE8CFEF}';
type

// *********************************************************************//
// Forward declaration of types defined in TypeLibrary
// *********************************************************************//
  IServerParceiro = interface;
  IServerParceiroDisp = dispinterface;

// *********************************************************************//
// Declaration of CoClasses defined in Type Library
// (NOTE: Here we map each CoClass to its Default Interface)
// *********************************************************************//
  ServerParceiro = IServerParceiro;


// *********************************************************************//
// Interface: IServerParceiro
// Flags:     (4416) Dual OleAutomation Dispatchable
// GUID:      {C81A9EA9-188B-447C-96F1-89F9B0E4B0A5}
// *********************************************************************//
  IServerParceiro = interface(IAppServer)
    ['{C81A9EA9-188B-447C-96F1-89F9B0E4B0A5}']
  end;

// *********************************************************************//
// DispIntf:  IServerParceiroDisp
// Flags:     (4416) Dual OleAutomation Dispatchable
// GUID:      {C81A9EA9-188B-447C-96F1-89F9B0E4B0A5}
// *********************************************************************//
  IServerParceiroDisp = dispinterface
    ['{C81A9EA9-188B-447C-96F1-89F9B0E4B0A5}']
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
// The Class CoServerParceiro provides a Create and CreateRemote method to
// create instances of the default interface IServerParceiro exposed by
// the CoClass ServerParceiro. The functions are intended to be used by
// clients wishing to automate the CoClass objects exposed by the
// server of this typelibrary.
// *********************************************************************//
  CoServerParceiro = class
    class function Create: IServerParceiro;
    class function CreateRemote(const MachineName: string): IServerParceiro;
  end;

implementation

uses ComObj;

class function CoServerParceiro.Create: IServerParceiro;
begin
  Result := CreateComObject(CLASS_ServerParceiro) as IServerParceiro;
end;

class function CoServerParceiro.CreateRemote(const MachineName: string): IServerParceiro;
begin
  Result := CreateRemoteComObject(MachineName, CLASS_ServerParceiro) as IServerParceiro;
end;

end.

