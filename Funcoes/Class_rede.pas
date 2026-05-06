unit Class_rede;
interface

uses
  Windows, Graphics, Forms, Buttons, ExtCtrls, Messages, SysUtils, Classes,
  Controls, stdctrls, Checklst, comctrls, mask;
 //  funcoes_conversao, funcoes_class, criteriaClass, funcoesfiltro, DB,
 // funcoes_server,formdlg;

type



TQTXNetworkPath = Class(TObject)
  Private
    FHostName:    String;
    FRemotePath:  String;
    FUser:        String;
    FPassword:    String;
    FConnected:   Boolean;
    FOwned:       Boolean;
    FLastError:   String;
    FFailed:      Boolean;
    FUNCData:     packed array[0..4096] of char;
    FURI:         String;
  protected
    procedure     ClearLastError;
    Procedure     setLastError(aValue:String);
  Public
    Property      Active:Boolean read FConnected;
    Property      HostName:String read FHostName;
    Property      NetworkPath:String read FRemotePath;
    Property      LastError:String read FLastError;
    Property      Failed:Boolean read FFailed;

    Function      getRelativePath(aFilename:String):String;

    Function      Connect(aHostName:String;
                  aNetworkPath:String;
                  const aUsername:String='';
                  const aPassword:String=''):Boolean;
    Procedure     Disconnect(const aForce:Boolean=False);
    Destructor    Destroy;override;
  End;


TQTXNetworkDriveList = Class(TObject)
  Private
    FObjects:   TStringList;
    Function    GetCount:Integer;
    Function    GetItem(index:Integer):String;
    Function    GetDriveLetter(index:Integer):String;
    Function    GetMapPath(index:Integer):String;
  Public
    Property    Count:Integer read GetCount;
    Property    DriveLetter[index:Integer]:String read GetDriveLetter;
    Property    MapPath[index:Integer]:String read GetMapPath;
    Property    Items[index:Integer]:String read GetItem;default;
  Public
    Procedure   Refresh;
    function    toString:String;override;
    Procedure   AfterConstruction;override;
    Constructor Create;
    Destructor  Destroy;Override;
  End;

function   GetNextUserDrive:string;
function   CheckFreeSpaceResult(const e:longint):boolean;
procedure FreeUserDrive(drive:string);


//##########################################################################
// TQTXNetworkPath
//##########################################################################
implementation

Destructor TQTXNetworkPath.Destroy;
Begin
  if FConnected then
  Disconnect(True);
  inherited;
end;

function TQTXNetworkPath.Connect(aHostName, aNetworkPath: String;
         const aUsername, aPassword: String): Boolean;
var
  mNet: TNetResource;
  mRes: Cardinal;
  mTxt: String;
begin
  clearLastError;
  result:=False;
  aHostName:=trim(aHostName);
  aNetworkPath:=trim(aNetworkPath);

  if length(aHostName)>0 then
  Begin
    (* Already connected? Disconnect and force closing of all files *)
    if FConnected then
    Disconnect(true);

    (* Build complete network path *)
    if length(aNetworkPath)>0 then
    FURI:='\\' + aHostname else
    FURI:=format('\\%s\%s',[aHostName,aNetworkPath]);

    (* Initialize UNC path *)
    ZeroMemory(@FUNCData,SizeOf(FUNCData));
    Move(pointer(@FURI[1])^,pointer(@FUNCData)^,length(FURI) * SizeOf(char) );

    (* initialize network resource data *)
    ZeroMemory(@mNet,SizeOf(mNet));
    mNet.dwScope:=RESOURCE_GLOBALNET;
    mNet.dwType:=RESOURCETYPE_DISK;
    mNet.dwDisplayType:=RESOURCEDISPLAYTYPE_GENERIC;
    mNet.dwUsage:=RESOURCEUSAGE_CONNECTABLE;
    mNet.lpRemoteName:=@FUNCData;

    (* Now attempt to connect the sucker *)
    mRes:=WNetAddConnection2(mNet,
          pchar(aPassword),
          pchar(aUserName),CONNECT_TEMPORARY);
    if mRes<>NO_ERROR then
    Begin
      ZeroMemory(@FUNCData,SizeOf(FUNCData));
      setLength(FURI,0);

      Case mRes of
      ERROR_ACCESS_DENIED:            mTxt:='Access_denied:';
      ERROR_ALREADY_ASSIGNED:         mTxt:='Already assigned:';
      ERROR_BAD_DEV_TYPE:             mTxt:='Bad device type:';
      ERROR_BAD_DEVICE:               mTxt:='Bad device:';
      ERROR_BAD_NET_NAME:             mTxt:='Bad network Name:';
      ERROR_BAD_PROFILE:              mTxt:='Bad profile:';
      ERROR_BAD_PROVIDER:             mTxt:='Bad provider:';
      ERROR_BUSY:                     mTxt:='Busy:';
      ERROR_CANCELLED:                mTxt:='Canceled:';
      ERROR_CANNOT_OPEN_PROFILE:      mTxt:='Cannot_open_profile:';
      ERROR_DEVICE_ALREADY_REMEMBERED:mTxt:='Device_already_remembered:';
      ERROR_EXTENDED_ERROR:           mTxt:='Extended error:';
      ERROR_INVALID_PASSWORD:         mTxt:='Invalid password:';
      ERROR_NO_NET_OR_BAD_PATH:       mTxt:='No_Net_or_bad_path:';
      ERROR_NO_NETWORK:               mTxt:='No_Network:';
      end;
      setLastError(Format('Failed to connect [%s], %s',
      [mTxt,SysErrorMessage(mRes)]));
    end else
    Begin
      FOwned:=True;
      FConnected:=True;
      FHostName:=aHostName;
      FUser:=aUserName;
      FPassword:=aPassword;
      FRemotePath:=aNetworkPath;
    end;
  end else
  setLastError('Failed to connect, invalid hostname error');
end;

procedure TQTXNetworkPath.Disconnect(const aForce: Boolean);
var
  mRes: Integer;
  mCount: Integer;
Begin
  (* Close network connection if connected *)
  If (FConnected=True) and (FOwned=True) then
  Begin

    (* Attempt to close the connection *)
    mRes:=WNetCancelConnection(@FUNCData,aForce);

    (* Since files can be open temporarily, we try to
       wait a little before we re-try to close again.
       A maximum of 100 attempts is set *)
    if mRes=ERROR_OPEN_FILES then
    Begin
      mCount:=0;
      While mRes=ERROR_OPEN_FILES do
      Begin
        inc(mCount);
        if mCount=100 then
        break;
        Sleep(100);
        mRes:=WNetCancelConnection(@FUNCData,aForce);
      end;
    end;

    FConnected:=False;
    FOwned:=False;
    setLength(FHostName,0);
    setLength(FRemotePath,0);
    setLength(FUser,0);
    setLength(FPassword,0);
    setLength(FURI,0);
  end;
end;

procedure TQTXNetworkPath.ClearLastError;
Begin
  FFailed:=False;
  setLength(FLastError,0);
end;

Procedure TQTXNetworkPath.setLastError(aValue:String);
Begin
  FLastError:=trim(aValue);
  FFailed:=Length(FLastError)>0;
end;

Function TQTXNetworkPath.getRelativePath(aFilename:String):String;
Begin
  if FConnected then
  result:=FURI + aFilename else
  result:=aFilename;
end;

//##########################################################################
// TQTXNetworkDriveList
//##########################################################################

Constructor TQTXNetworkDriveList.Create;
Begin
  inherited;
  FObjects:=TStringList.Create;
end;

Destructor TQTXNetworkDriveList.Destroy;
Begin
  FObjects.free;
  inherited;
end;

Procedure TQTXNetworkDriveList.AfterConstruction;
Begin
  inherited;
  Refresh;
end;

function TQTXNetworkDriveList.toString:String;
begin
  result:=FObjects.Text;
end;

Function TQTXNetworkDriveList.GetDriveLetter(index:Integer):String;
Begin
  result:=FObjects.Names[index] + ':';
end;

Function TQTXNetworkDriveList.GetMapPath(index:Integer):String;
Begin
  result:=FObjects.Values[FObjects.Names[index]];
end;

Function TQTXNetworkDriveList.GetCount:Integer;
Begin
  result:=FObjects.Count;
end;

Function TQTXNetworkDriveList.GetItem(index:Integer):String;
Begin
  result:=GetDriveLetter(index) + getMapPath(index);
end;

Procedure TQTXNetworkDriveList.Refresh;
const
  CNT_DRIVEMASK = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
  //CNT_DRIVEMASK = 'STUVWXYZ';
var
  i,j:      integer;
  mPath:  string;
  mLen:   DWord;
  mDrive: String;
Begin
  FObjects.Clear;
  for i:=1 to length(CNT_DRIVEMASK) do
  Begin
   // ZeroMemory(@mpath,SizeOf(mpath));

    mDrive:=CNT_DRIVEMASK[i] + ':';
    mLen := MAX_PATH;
    SetLength(mPath,MAX_PATH);
    //If NO_ERROR=WNetGetConnection(PChar(mDrive),PChar(mPath),mLen) then
    //FObjects.Values[CNT_DRIVEMASK[i]]:=copy(mPath,1,mLen);
    j := WNetGetConnection(PChar(mDrive),PChar(mPath),mLen);
    if j = 1201 then
      FObjects.Values[CNT_DRIVEMASK[i]]:=copy(mPath,1,mLen);
  end;
end;


function   GetNextUserDrive:string;
var
   i:integer;
   s:string;
   t:string;
   l:longint;
   e1,e2:Longint;
   mLen:   DWord;
   mDrive,mPath: String;
begin
   result:='';
   for i:=ord('C') to ord('Z') do
   begin
       //SetLength(t,512);
       //l:=512;
       s:=char(i)+':\';
       e2:=GetDriveType(PChar(s));
       s:=ExtractFileDrive(s);
       mLen := MAX_PATH;
       SetLength(mPath,MAX_PATH);

     //  e1:=WNetGetConnection(PChar(s),@t[1],l);
       e1:=WNetGetConnection(PChar(s),PChar(mPath),mLen);
       //WNetGetConnection(PChar(mDrive),PChar(mPath),mLen);
       if (e1=Error_Not_Connected) and (e2=1) then
       begin
           result:=s;
           break;
       end;
   end;
end;


// Error function for FreeUserDrive and MapTempDrive
function   CheckFreeSpaceResult(const e:longint):boolean;
var
   s:string;
begin
   result:=False;
   case e of
       No_Error:   begin s:='OK'; result:=True; end;
       ERROR_ACCESS_DENIED:              s:='ERROR_ACCESS_DENIED';
       ERROR_ALREADY_ASSIGNED:           s:='ERROR_ALREADY_ASSIGNED';
       ERROR_BAD_DEV_TYPE:               s:='ERROR_BAD_DEV_TYPE';
       ERROR_BAD_DEVICE:                 s:='ERROR_BAD_DEVICE';
       ERROR_BAD_NET_NAME:               s:='ERROR_BAD_NET_NAME';
       ERROR_BAD_PROFILE:                s:='ERROR_BAD_PROFILE';
       ERROR_BAD_PROVIDER:               s:='ERROR_BAD_PROVIDER';
       ERROR_BUSY:                       s:='ERROR_BUSY';
       ERROR_CANCELLED:                  s:='ERROR_CANCELLED';
       ERROR_CANNOT_OPEN_PROFILE:
s:='ERROR_CANNOT_OPEN_PROFILE';
       ERROR_DEVICE_ALREADY_REMEMBERED:
s:='ERROR_DEVICE_ALREADY_REMEMBERED';
       ERROR_INVALID_PASSWORD:           s:='ERROR_INVALID_PASSWORD';
       ERROR_NO_NET_OR_BAD_PATH:
s:='ERROR_NO_NET_OR_BAD_PATH';
       ERROR_NO_NETWORK:                 s:='ERROR_NO_NETWORK';
       ERROR_DEVICE_IN_USE:
s:='ERROR_DEVICE_IN_USE';
       ERROR_EXTENDED_ERROR:
s:='ERROR_EXTENDED_ERROR';
       ERROR_NOT_CONNECTED:                s:='ERROR_NOT_CONNECTED';
       ERROR_OPEN_FILES:                       s:='ERROR_OPEN_FILES';
   else
       s:='Unknown Error: '+IntToStr(e);
   end;
   if not result then raise ERangeError.CreateFmt('Error Message',[]);
  //  EDriveMappingError.CreateFmt('Mapping'+
  //'Operation resulted in '+s);
end;


procedure FreeUserDrive(drive:string);
var
   e:longint;
begin
   e:=WNetCancelConnection2(PChar(drive),0,True);
   CheckFreeSpaceResult(e);
end;


function   MapTempDrive(drive,path:string):boolean;
var
   nr:TNetResource;
   e:longint;
begin
   with nr do
   begin
       dwType:=RESOURCETYPE_DISK;
       lpLocalName:=PChar(drive);
       lpRemoteName:=PChar(path);
       lpProvider:=Nil;
   end;
   e:=WNetAddConnection2(nr,nil, nil, 0);  //connect_update_profile);
   result:=CheckFreeSpaceResult(e);
end;



end.
