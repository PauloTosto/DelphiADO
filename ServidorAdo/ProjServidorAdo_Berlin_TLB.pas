unit ProjServidorAdo_Berlin_TLB;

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
// File generated on 25/10/2012 11:54:22 from Type Library described below.

// ************************************************************************  //
// Type Lib: PROJSERVIDORADO.ridl (1)
// LIBID: {8F789FEB-59A2-4B03-897B-69E9AE1105B8}
// LCID: 0
// Helpfile: 
// HelpString: 
// DepndLst: 
//   (1) v2.0 stdole, (C:\Windows\system32\stdole2.tlb)
//   (2) v1.0 Midas, (midas.dll)
//   (3) v4.0 StdVCL, (stdvcl40.dll)
//   (4) v6.0 ADODB, (C:\Program Files\Common Files\System\ado\msado15.dll)
//   (5) v6.0 ADOR, (C:\Program Files\Common Files\System\ado\msador15.dll)
// Cmdline:
//   gentlb  PROJSERVIDORADO.ridl -P
// ************************************************************************ //
{$TYPEDADDRESS OFF} // Unit must be compiled without type-checked pointers. 
{$WARN SYMBOL_PLATFORM OFF}
{$WRITEABLECONST ON}
{$VARPROPSETTER ON}
{$ALIGN 4}
interface

uses Windows, ActiveX, ADODB_TLB, ADOR_TLB, Classes, Graphics, Midas, OleServer, 
StdVCL, Variants;
  

// *********************************************************************//
// GUIDS declared in the TypeLibrary. Following prefixes are used:        
//   Type Libraries     : LIBID_xxxx                                      
//   CoClasses          : CLASS_xxxx                                      
//   DISPInterfaces     : DIID_xxxx                                       
//   Non-DISP interfaces: IID_xxxx                                        
// *********************************************************************//
const
  // TypeLibrary Major and minor versions
  ProjServidorAdoMajorVersion = 1;
  ProjServidorAdoMinorVersion = 0;

  LIBID_ProjServidorAdo: TGUID = '{8F789FEB-59A2-4B03-897B-69E9AE1105B8}';

  IID_IServidorAdo: TGUID = '{A59D8EED-1822-4B0D-ADBF-7FC4E42E654E}';
  CLASS_ServidorAdo: TGUID = '{319E4F83-42DE-4C98-A847-C8002C89EE5B}';
type

// *********************************************************************//
// Forward declaration of types defined in TypeLibrary                    
// *********************************************************************//
  IServidorAdo = interface;
  IServidorAdoDisp = dispinterface;

// *********************************************************************//
// Declaration of CoClasses defined in Type Library
// (NOTE: Here we map each CoClass to its Default Interface)
// *********************************************************************//
  ServidorAdo = IServidorAdo;


// *********************************************************************//
// Interface: IServidorAdo
// Flags:     (4416) Dual OleAutomation Dispatchable
// GUID:      {A59D8EED-1822-4B0D-ADBF-7FC4E42E654E}
// *********************************************************************//
  IServidorAdo = interface(IAppServer)
    ['{A59D8EED-1822-4B0D-ADBF-7FC4E42E654E}']
    function MovestAdo(const strsql: WideString): _Recordset; stdcall;
  end;

// *********************************************************************//
// DispIntf:  IServidorAdoDisp
// Flags:     (4416) Dual OleAutomation Dispatchable
// GUID:      {A59D8EED-1822-4B0D-ADBF-7FC4E42E654E}
// *********************************************************************//
  IServidorAdoDisp = dispinterface
    ['{A59D8EED-1822-4B0D-ADBF-7FC4E42E654E}']
    function MovestAdo(const strsql: WideString): _Recordset; dispid 301;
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
// The Class CoServidorAdo provides a Create and CreateRemote method to
// create instances of the default interface IServidorAdo exposed by
// the CoClass ServidorAdo. The functions are intended to be used by
// clients wishing to automate the CoClass objects exposed by the
// server of this typelibrary.
// *********************************************************************//
  CoServidorAdo = class
    class function Create: IServidorAdo;
    class function CreateRemote(const MachineName: string): IServidorAdo;
  end;

implementation

uses ComObj;

class function CoServidorAdo.Create: IServidorAdo;
begin
  Result := CreateComObject(CLASS_ServidorAdo) as IServidorAdo;
end;

class function CoServidorAdo.CreateRemote(const MachineName: string): IServidorAdo;
begin
  Result := CreateRemoteComObject(MachineName, CLASS_ServidorAdo) as IServidorAdo;
end;

end.
