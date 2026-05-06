unit lservermodule;

interface

uses
  SysUtils, Classes, DSServer, DBXJSON,
  Windows, Graphics, JPEG,Datasnap.DSProviderDataModuleAdapter,JSon;

const
  PixelMax = 32768;

type
  pPixelArray = ^TPixelArray;
  TPixelArray = Array[0..PixelMax-1] Of TRGBTriple;

  TCallbacksServerModule = class(TDSServerModule)
  private
    { Private declarations }
    procedure RotateBitmap(SourceBitmap: TBitmap; out DestBitmap: TBitmap; Center: TPoint; Angle: Double);

  public
    { Public declarations }
    function InvokeCallback(Args: TDBXCallback; LStream: TStream; StreamSize: Int64): String;
    procedure OutProcessImage(Args: TDBXCallback; LStream: TStream; out OutStream: TStream);
    function RetProcessImage(Args: TDBXCallback; LStream: TStream): TStream;
  end;


var
  CallbacksServerModule: TCallbacksServerModule;

implementation

{$R *.dfm}

{ TDSServerModule4 }

procedure TCallbacksServerModule.RotateBitmap(SourceBitmap: TBitmap; out DestBitmap: TBitmap; Center: TPoint; Angle: Double);
var
   cosRadians: Double;
   inX: Integer;
   inXOriginal: Integer;
   inXPrime: Integer;
   inXPrimeRotated: Integer;
   inY: Integer;
   inYOriginal: Integer;
   inYPrime: Integer;
   inYPrimeRotated: Integer;
   OriginalRow: pPixelArray;
   Radians: Double;
   RotatedRow: pPixelArray;
   sinRadians: Double;
begin
   DestBitmap.Width := SourceBitmap.Width;
   DestBitmap.Height := SourceBitmap.Height;
   DestBitmap.PixelFormat := pf24bit;
   Radians := -(Angle) * PI / 180;
   sinRadians := Sin(Radians) ;
   cosRadians := Cos(Radians) ;
   for inX := DestBitmap.Height-1 downto 0 do
   begin
     RotatedRow := DestBitmap.Scanline[inX];
     inXPrime := 2*(inX - Center.y) + 1;
     for inY := DestBitmap.Width-1 downto 0 do
     begin
       inYPrime := 2*(inY - Center.x) + 1;
       inYPrimeRotated := Round(inYPrime * CosRadians - inXPrime * sinRadians) ;
       inXPrimeRotated := Round(inYPrime * sinRadians + inXPrime * cosRadians) ;
       inYOriginal := (inYPrimeRotated - 1) div 2 + Center.x;
       inXOriginal := (inXPrimeRotated - 1) div 2 + Center.y;
       if
         (inYOriginal >= 0) and
         (inYOriginal <= SourceBitmap.Width-1) and
         (inXOriginal >= 0) and
         (inXOriginal <= SourceBitmap.Height-1)
       then
       begin
         OriginalRow := SourceBitmap.Scanline[inXOriginal];
         RotatedRow[inY] := OriginalRow[inYOriginal]
       end
       else
       begin
         RotatedRow[inY].rgbtBlue := 255;
         RotatedRow[inY].rgbtGreen := 0;
         RotatedRow[inY].rgbtRed := 0
       end;
     end;
   end;
end;

function TCallbacksServerModule.InvokeCallback(Args: TDBXCallback; LStream: TStream; StreamSize: Int64): String;
var
  Buffer: TBytes;
  Amount: Integer;
begin
  SetLength(Buffer, StreamSize);
  for Amount := 0 to StreamSize - 1 do
  begin
    Assert(1 = LStream.Read(Buffer[Amount], 1));
    Result := Args.Execute(TJSONNumber.Create(Round(100*(Amount/StreamSize)))).ToString;
  end;
end;

procedure TCallbacksServerModule.OutProcessImage(Args: TDBXCallback; LStream: TStream; out OutStream: TStream);
var
  Buffer: PByte;
  NewStream: TMemoryStream;
  BytesRead: Integer;
  Bitmap, ProcessedBitmap: TBitmap;
  CenterPoint: TPoint;
  JPGImage: TJPEGImage;
const
  OrigFile = 'orig_img.jpg';
//  MaxBufSize = $F000;
  MaxBufSize = 50; //slow it down to fake processing for callbacks
begin
  NewStream := TMemoryStream.Create; //for copying from incoming stream
  LStream.Seek(0, TSeekOrigin.soBeginning);
  LStream.Position := 0;
  GetMem(Buffer, MaxBufSize);
  repeat
    BytesRead := LStream.Read(Buffer^, MaxBufSize);
    //callback to report back progress receiving
    Args.Execute(TJSONNumber.Create(BytesRead));
    if BytesRead > 0 then
      NewStream.WriteBuffer(Buffer^, BytesRead);
  until BytesRead < MaxBufSize;
  Newstream.SaveToFile(OrigFile);

  //image was completely received, now process it
  JPGImage := TJPEGImage.Create;
  JPGImage.LoadFromFile(OrigFile);
  //convert into bitmap to rotate
  Bitmap := TBitmap.Create;
  Bitmap.Assign(JPGImage);
  CenterPoint.X := BitMap.Width div 2;
  CenterPoint.Y := BitMap.Height div 2;
  ProcessedBitmap := TBitmap.Create;
  RotateBitmap(Bitmap, ProcessedBitmap, CenterPoint, 180);
  JPGImage.Assign(ProcessedBitmap);
  OutStream := TMemoryStream.Create;
  OutStream.Seek(0, TSeekOrigin.soBeginning);
  OutStream.Position := 0;
  JPGImage.SaveToStream(OutStream);
  OutStream.Seek(0, TSeekOrigin.soBeginning);
  OutStream.Position := 0;
  TMemoryStream(OutStream).SaveToFile('c:\latestout.jpg');
end;

function TCallbacksServerModule.RetProcessImage(Args: TDBXCallback; LStream: TStream): TStream;
var
  ClientInstruction: TJSONObject;
  DoAbort: Boolean;
  Buffer: PByte;
  NewStream: TMemoryStream;
  BytesRead: Integer;
  Bitmap, ProcessedBitmap: TBitmap;
  CenterPoint: TPoint;
  JPGImage: TJPEGImage;
const
  OrigFile = 'orig_img.jpg';
//  MaxBufSize = $F000;
  MaxBufSize = 50; //slow it down to fake processing for callbacks
begin
  JPGImage := nil;
  Bitmap := nil;
  ProcessedBitmap := nil;
  Result := TMemoryStream.Create;
  NewStream := TMemoryStream.Create; //for copying from incoming stream
  LStream.Seek(0, TSeekOrigin.soBeginning);
  LStream.Position := 0;
  GetMem(Buffer, MaxBufSize);
  repeat
    BytesRead := LStream.Read(Buffer^, MaxBufSize);

    //callback to report back progress receiving
    ClientInstruction := Args.Execute(TJSONNumber.Create(BytesRead)) as TJSONObject;
    if ClientInstruction.Get(0).JsonString.Value = 'Abort' then
    begin
      if ClientInstruction.Get(0).JsonValue.ToString = 'true' then
      begin
        DoAbort := True;
        FreeAndNil(ClientInstruction);
        break;
      end;
    end
    else FreeAndNil(ClientInstruction);

    if BytesRead > 0 then
      NewStream.WriteBuffer(Buffer^, BytesRead);
  until BytesRead < MaxBufSize;

  if not DoAbort then
  begin
    Newstream.SaveToFile(OrigFile);

    //image was completely received, now process it
    JPGImage := TJPEGImage.Create;
    JPGImage.LoadFromFile(OrigFile);
    //convert into bitmap to rotate
    Bitmap := TBitmap.Create;
    Bitmap.Assign(JPGImage);
    CenterPoint.X := BitMap.Width div 2;
    CenterPoint.Y := BitMap.Height div 2;
    ProcessedBitmap := TBitmap.Create;
    RotateBitmap(Bitmap, ProcessedBitmap, CenterPoint, 180);
    JPGImage.Assign(ProcessedBitmap);
    Result.Seek(0, TSeekOrigin.soBeginning);
    Result.Position := 0;
    JPGImage.SaveToStream(Result);
    Result.Seek(0, TSeekOrigin.soBeginning);
    Result.Position := 0;
    TMemoryStream(Result).SaveToFile('c:\latestret.jpg');
  end;
  if Assigned(NewStream) then
    FreeAndNil(NewStream);
  if Assigned(JPGImage) then
    FreeAndNil(JPGImage);
  if Assigned(Bitmap) then
    FreeAndNil(Bitmap);
  if Assigned(ProcessedBitmap) then
    FreeAndNil(ProcessedBitmap);
end;

end.