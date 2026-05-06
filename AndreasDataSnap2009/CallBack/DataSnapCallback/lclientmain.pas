unit lclientmain;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, WideStrings, DbxDatasnap, FMTBcd, DB, SqlExpr, StdCtrls, DBXJSON,
  ComCtrls, Buttons, ExtDlgs, ExtCtrls, JPEG, DSTCPServerTransport,JSON,
  IPPeerClient, Data.DBXCommon, Data.DbxHTTPLayer;

type
  TUpdateBar = reference to function(PercentComplete: Integer): Boolean;

  TProgressBarCallback = class(TDBXCallback)
  private
    UpdateMethod: TUpdateBar;
  public
    constructor Create(LUpdateMethod: TUpdateBar);
    function Execute(const Args: TJSONValue): TJSONValue; override;
  end;

  TCallbackClientForm = class(TForm)
    InvokeButton: TButton;
    SQLConnection1: TSQLConnection;
    Label1: TLabel;
    ProgressBar1: TProgressBar;
    Edit1: TEdit;
    SpeedButton1: TSpeedButton;
    OpenDialog1: TOpenDialog;
    Image1: TImage;
    Image2: TImage;
    Label2: TLabel;
    UseProxy: TCheckBox;
    Button1: TButton;
    UseHTTP: TCheckBox;
    procedure InvokeButtonClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure Button1Click(Sender: TObject);
  private
    { Private declarations }
    IsProcessing, DoAbort: Boolean;
    function CopyLargeStream(Source: TStream): TStream;
  public
    { Public declarations }
  end;

var
  CallbackClientForm: TCallbackClientForm;

implementation

uses lclientproxy;

{$R *.dfm}

{ TProgressBarCallback }

constructor TProgressBarCallback.Create(LUpdateMethod: TUpdateBar);
begin
  UpdateMethod := LUpdateMethod;
end;

function TProgressBarCallback.Execute(const Args: TJSONValue): TJSONValue;
var
  DoAbort: Boolean;
begin
  DoAbort := UpdateMethod(StrToInt(Args.Value));
//  Result := TJSONString.Create('Sent '+ Args.Value + ' bytes');
  Result := TJSONObject.Create;
  if DoAbort then
    TJSONObject(Result).AddPair(TJSONPair.Create('Abort', TJSONTrue.Create))
  else
    TJSONObject(Result).AddPair(TJSONPair.Create('Abort', TJSONFalse.Create));
end;

procedure TCallbackClientForm.Button1Click(Sender: TObject);
begin
  if IsProcessing then
  begin
    DoAbort := True;
    Label1.Caption := 'Aborting...';
    Application.ProcessMessages;
  end;
  InvokeButton.Enabled := True;
end;

function TCallbackClientForm.CopyLargeStream(Source: TStream): TStream;
var
  BytesRead: Integer;
  Buffer: PByte;
const
  MaxBufSize = $F000;
begin
  Result := TMemoryStream.Create;
  Source.Seek(0, TSeekOrigin.soBeginning);
  Source.Position := 0;
  GetMem(Buffer, MaxBufSize);
  repeat
    BytesRead := Source.Read(Buffer^, MaxBufSize);
    if BytesRead > 0 then
      Result.WriteBuffer(Buffer^, BytesRead);
  until BytesRead < MaxBufSize;
  Result.Seek(0, TSeekOrigin.soBeginning);
end;

procedure TCallbackClientForm.FormCreate(Sender: TObject);
begin
  ProgressBar1.Min := 0;
  ProgressBar1.Max := 100;
end;

procedure TCallbackClientForm.InvokeButtonClick(Sender: TObject);
var
  ProxyClient: TCallbacksServerModuleClient;
  SQLServerMethod1: TSQLServerMethod;
  UpdateProc: TUpdateBar;
  ImageStream: TMemoryStream;
  JPGImage: TJPEGImage;
  ProcessedStream: TStream;
  BytesSent: Int64;
const
  NL = #13#10;
  DSParams = 'drivername=datasnap' + NL + 'hostname=localhost' + NL + 'port=211';
  DSHTTPParams = 'drivername=datasnap' + NL + 'hostname=localhost' + NL + 'port=8081' + NL + 'communicationprotocol=http';
begin
  UpdateProc := function(a: Integer): Boolean
  begin
    BytesSent := BytesSent + a;
    ProgressBar1.Position := (Trunc(100*(BytesSent/ImageStream.Size)));
    Application.ProcessMessages;
    Result := DoAbort;
  end;
  Assert(Edit1.Text <> '', 'No file specified');

  ImageStream := TMemoryStream.Create;
  JPGImage := TJPEGImage.Create;
  ProcessedStream := nil;
  try
    IsProcessing := True;
    InvokeButton.Enabled := False;
    DoAbort := False;
    BytesSent := 0;
    ProgressBar1.Position := 0;
    Application.ProcessMessages;
    ImageStream.LoadFromFile(Edit1.Text);
    Assert(ImageStream.Size > 0, 'Image size error');
    Image2.Picture := nil;
    Label2.Caption := '';
    Label1.Caption := 'Sending...';

    if SQLConnection1.Connected then
      SQLConnection1.Close;
    SQLConnection1.DriverName := 'DataSnap';
    if UseHTTP.Checked then
      SQLConnection1.Params.Text := DSHTTPParams
    else
      SQLConnection1.Params.Text := DSParams;
    SQLConnection1.LoginPrompt := False;
    SQLConnection1.LoadParamsOnConnect := False;
    SQLConnection1.Open;
    if UseProxy.Checked then
    begin
      //ProxyClient := TCallbacksServerModuleClient.Create(SQLConnection1.DBXConnection, True); //has pointer operation on sqlconnection.close (internal dbxconnection is nil'd) on second runthrough
      ProxyClient := TCallbacksServerModuleClient.Create(SQLConnection1.DBXConnection, False);
      if not DoAbort then
        ProcessedStream := CopyLargeStream(ProxyClient.RetProcessImage(TProgressBarCallback.Create(UpdateProc), ImageStream));
    end
    else
    begin
      SQLServerMethod1 := TSQLServerMethod.Create(nil);
      SQLServerMethod1.SQLConnection:= SQLConnection1;
      SQLServerMethod1.ServerMethodName:= 'TCallbacksServerModule.RetProcessImage';
      SQLServerMethod1.Params[0].AsObject := TProgressBarCallback.Create(UpdateProc);
      SQLServerMethod1.Params[1].AsStream := ImageStream;
      SQLServerMethod1.ExecuteMethod;
      if not DoAbort then
        ProcessedStream := CopyLargeStream(sqlservermethod1.Params[2].AsStream);
    end;
    if not DoAbort then
    begin
      JPGImage.LoadFromStream(ProcessedStream);
      Image2.Picture.Assign(JPGImage);
    end;
  finally
    Label1.Caption := 'IDLE';
    IsProcessing := False;
    InvokeButton.Enabled := True;
    if DoAbort then
    begin
      Label2.Caption := 'Process aborted';
      Label2.Font.Color := clFuchsia
    end
    else
    begin
      if Image2.Picture.Graphic = nil then
      begin
        Label2.Caption := 'Process failed';
        Label2.Font.Color := clRed;
      end
      else
      begin
        Label2.Caption := 'Complete success';
        Label2.Font.Color := clGreen;
      end;
    end;
    if Assigned(ProcessedStream) then
      FreeAndNil(ProcessedStream);
    if Assigned(JPGImage) then
      FreeAndNil(JPGImage);
    if Assigned(ImageStream) then
      FreeAndNil(ImageStream);
    if UseProxy.Checked then
    begin
      if Assigned(ProxyClient) then
        ProxyClient.Free;
    end
    else
      if Assigned(SQLServerMethod1) then
        FreeAndNil(SQLServerMethod1);
    if SQLConnection1.Connected then
      SQLConnection1.Close;
  end;
end;

procedure TCallbackClientForm.SpeedButton1Click(Sender: TObject);
begin
  if OpenDialog1.Execute then
  begin
    Image1.Picture.LoadFromFile(OpenDialog1.FileName);
    if Image1.Picture.Graphic <> nil then
      Edit1.Text := OpenDialog1.FileName;
  end;
end;

end.
