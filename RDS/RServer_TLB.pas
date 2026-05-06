unit RServer_TLB;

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

// PASTLWTR : 1.2
// File generated on 16/10/2012 15:41:45 from Type Library described below.

// ************************************************************************  //
// Type Lib: C:\PROJ_2002\DELPHI6_ADO\RDS\rdsserver.tlb (1)
// LIBID: {3C464A20-1DB2-11D3-931D-00C04FB17A5E}
// LCID: 0
// Helpfile: 
// HelpString: RDSServer Library
// DepndLst: 
//   (1) v2.0 stdole, (C:\Windows\system32\stdole2.tlb)
//   (2) v2.1 ADODB, (C:\Program Files\Common Files\System\ado\msado21.tlb)
// ************************************************************************ //
{$TYPEDADDRESS OFF} // Unit must be compiled without type-checked pointers. 
{$WARN SYMBOL_PLATFORM OFF}
{$WRITEABLECONST ON}
{$VARPROPSETTER ON}
interface

uses Windows, ActiveX, ADODB_TLB, Classes, Graphics, StdVCL, Variants;
  

// *********************************************************************//
// GUIDS declared in the TypeLibrary. Following prefixes are used:        
//   Type Libraries     : LIBID_xxxx                                      
//   CoClasses          : CLASS_xxxx                                      
//   DISPInterfaces     : DIID_xxxx                                       
//   Non-DISP interfaces: IID_xxxx                                        
// *********************************************************************//
const
  // TypeLibrary Major and minor versions
  RServerMajorVersion = 1;
  RServerMinorVersion = 0;

  LIBID_RServer: TGUID = '{3C464A20-1DB2-11D3-931D-00C04FB17A5E}';

  IID_IRDSAppServer: TGUID = '{3C464A21-1DB2-11D3-931D-00C04FB17A5E}';
  CLASS_RDSAppServer: TGUID = '{3C464A23-1DB2-11D3-931D-00C04FB17A5E}';
type

// *********************************************************************//
// Forward declaration of types defined in TypeLibrary                    
// *********************************************************************//
  IRDSAppServer = interface;
  IRDSAppServerDisp = dispinterface;

// *********************************************************************//
// Declaration of CoClasses defined in Type Library                       
// (NOTE: Here we map each CoClass to its Default Interface)              
// *********************************************************************//
  RDSAppServer = IRDSAppServer;


// *********************************************************************//
// Interface: IRDSAppServer
// Flags:     (4416) Dual OleAutomation Dispatchable
// GUID:      {3C464A21-1DB2-11D3-931D-00C04FB17A5E}
// *********************************************************************//
  IRDSAppServer = interface(IDispatch)
    ['{3C464A21-1DB2-11D3-931D-00C04FB17A5E}']
    function Get_Employee: _Recordset; safecall;
    function Get_MovestSaida: Recordset; safecall;
    property Employee: _Recordset read Get_Employee;
    property MovestSaida: Recordset read Get_MovestSaida;
  end;

// *********************************************************************//
// DispIntf:  IRDSAppServerDisp
// Flags:     (4416) Dual OleAutomation Dispatchable
// GUID:      {3C464A21-1DB2-11D3-931D-00C04FB17A5E}
// *********************************************************************//
  IRDSAppServerDisp = dispinterface
    ['{3C464A21-1DB2-11D3-931D-00C04FB17A5E}']
    property Employee: _Recordset readonly dispid 3;
    property MovestSaida: Recordset readonly dispid 201;
  end;

// *********************************************************************//
// The Class CoRDSAppServer provides a Create and CreateRemote method to          
// create instances of the default interface IRDSAppServer exposed by              
// the CoClass RDSAppServer. The functions are intended to be used by             
// clients wishing to automate the CoClass objects exposed by the         
// server of this typelibrary.                                            
// *********************************************************************//
  CoRDSAppServer = class
    class function Create: IRDSAppServer;
    class function CreateRemote(const MachineName: string): IRDSAppServer;
  end;

implementation

uses ComObj;

class function CoRDSAppServer.Create: IRDSAppServer;
begin
  Result := CreateComObject(CLASS_RDSAppServer) as IRDSAppServer;
end;

class function CoRDSAppServer.CreateRemote(const MachineName: string): IRDSAppServer;
begin
  Result := CreateRemoteComObject(MachineName, CLASS_RDSAppServer) as IRDSAppServer;
end;

end.
