unit fTESTEASSYNCCALL;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, AsyncCalls, Vcl.StdCtrls, Vcl.ComCtrls,
  Vcl.Buttons, ADODb,WinApi.ActiveX;

type
  TCalcThread = class(TThread)
  private
//    procedure RefreshCount;
  protected
    procedure Execute; override;
  public
    ConnStr: widestring;
    SQLString: widestring;
    adoClient: TAdoDAtaSet;
    Priority: TThreadPriority;
    TicksLabel: TLabel;
    Ticks: Cardinal;
  end;

  TFrmTestandoAsyncCalls = class(TForm)
    MemoFiles: TMemo;
    ProgressBar1: TProgressBar;
    Button1: TButton;
    SpeedButton1: TSpeedButton;
    procedure Button1Click(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    // procedure MainProc(const S: string);
  private
    procedure MainProc;
   function RunThread(SQLString:widestring; Priority: TThreadPriority; AdoDAtaSetRetorno:TadoDataSet): TCalcThread;
   procedure exemploCalcThread;

    { Private declarations }
  public
    { Public declarations }
  end;



procedure GetFiles(const Directory: string; Filenames: TStrings); cdecl;

var
  FrmTestandoAsyncCalls: TFrmTestandoAsyncCalls;

implementation

{$R *.dfm}

{ The cdecl function GetFiles() has two arguments, a string and an object which are declared like normal arguments. }
procedure GetFiles(const Directory: string; Filenames: TStrings); cdecl;
var
  h: THandle;
  FindData: TWin32FindData;
begin
  h := FindFirstFile(PChar(Directory + '\*.*'), FindData);
  if h <> INVALID_HANDLE_VALUE then
  begin
    repeat
      if (StrComp(FindData.cFileName, '.') <> 0) and
        (StrComp(FindData.cFileName, '..') <> 0) then
      begin
        Filenames.Add(Directory + '\' + FindData.cFileName);
        if FindData.dwFileAttributes and FILE_ATTRIBUTE_DIRECTORY <> 0 then
          GetFiles(Filenames[Filenames.Count - 1], Filenames);
      end;
    until not FindNextFile(h, FindData);
    Winapi.Windows.FindClose(h);
  end;
end;

procedure TFrmTestandoAsyncCalls.Button1Click(Sender: TObject);
var
  Dir1, Dir2, Dir3: IAsyncCall;
  Dir1Files, Dir2Files, Dir3Files: TStrings;
begin
  { Dir1Files := TStringList.Create;
    Dir2Files := TStringList.Create;
    Dir3Files := TStringList.Create;
    Button1.Enabled := False;
    try
    // Call the cdecl function GetFiles() with two arguments, a string and an object.
    Dir1 := AsyncCall(@GetFiles, ['S:\NOVO\DADOS', Dir1Files]);
    // Call the cdecl function GetFiles() with two arguments, a string and an object.
    Dir2 := AsyncCall(@GetFiles, ['C:\NOVO\DADOS', Dir2Files]);
    // Call the cdecl function GetFiles() with two arguments, a string and an object.
    Dir3 := AsyncCall(@GetFiles, ['C:\ANDROID', Dir3Files]);

    // Wait until both async functions have finished their work. While waiting make the UI reacting on user interaction.
    while AsyncMultiSync([Dir1, Dir2], True, 10) = WAIT_TIMEOUT do
    Application.ProcessMessages;
    Dir3.Sync; // Force the Dir3 function to finish here

    MemoFiles.Lines.Assign(Dir1Files);
    MemoFiles.Lines.AddStrings(Dir2Files);
    MemoFiles.Lines.AddStrings(Dir3Files);
    finally
    Button1.Enabled := True;
    Dir3Files.Free;
    Dir2Files.Free;
    Dir1Files.Free;
    end;
  }
  MainProc;
end;

{ procedure TFrmTestandoAsyncCalls.MainProc;
  procedure DoSomething;

  procedure UpdateProgressBar(Percentage: Integer);
  begin
  ProgressBar1.Position := Percentage;
  Sleep(20); // This delay does not affect the time for the 0..100 loop
  // because UpdateProgressBar is non-blocking.
  end;

  procedure Finished;
  begin
  ShowMessage('Finished');
  end;

  var
  I: Integer;
  begin
  for I := 0 to 100 do
  begin
  // Do some time consuming stuff
  Sleep(30);
  LocalAsyncVclCall(@UpdateProgressBar, I); // non-blocking
  end;
  LocalVclCall(@Finished); // blocking
  end;

  var
  a: IAsyncCall;
  begin
  a := LocalAsyncCall(@DoSomething);
  // a.ForceDifferentThread; // Do not execute in the main thread because this will
  // change LocalAyncVclCall into a blocking LocalVclCall
  // do something
  a.Sync; //The Compiler will call this for us in the Interface._Release method
  end;
}

procedure TFrmTestandoAsyncCalls.SpeedButton1Click(Sender: TObject);
var
  Value: Integer;
begin
  TAsyncCalls.Invoke(
    procedure
    begin
      Value := 10;
      TAsyncCalls.VCLInvoke(
        procedure
        begin

          ShowMessage('The value may not equal 10: ' + IntToStr(Value));
        end);
      Value := 20;
      TAsyncCalls.VCLSync(
        procedure
        begin
          ShowMessage('The value equals 20: ' + IntToStr(Value));
        end);
      Value := 30;
    end);

end;

{ procedure TFrmTestandoAsyncCalls.MainProc(const S: string);
  var
  Value: Integer;
  a: IAsyncCall;

  function DoSomething: Integer;
  begin
  if S = 'Abc' then
  Value := 1;
  Result := 0;
  end;

  begin
  a := LocalAsyncCall(@DoSomething);
  // do something
  a.Sync;
  LocalAsyncExec(@DoSomething, Application.ProcessMessages);
  end; }


procedure TFrmTestandoAsyncCalls.MainProc;

  procedure DoSomething;

    procedure UpdateProgressBar(Percentage: Integer);
    begin
      ProgressBar1.Position := Percentage;
      Sleep(20); // This delay does not affect the time for the 0..100 loop
      // because UpdateProgressBar is non-blocking.
    end;

    procedure Finished;
    begin
      ShowMessage('Finished');
    end;

  var
    I: Integer;
  begin
    for I := 0 to 100 do
    begin
      // Do some time consuming stuff
      Sleep(30);
      LocalAsyncVclCall(@UpdateProgressBar, I);
    end;
    LocalVclCall(@Finished); // blocking
  end;

var
  a: IAsyncCall;
begin
  a := LocalAsyncCall(@DoSomething);
  a.ForceDifferentThread; // Do not execute in the main thread because this will
  // change LocalAyncVclCall into a blocking LocalVclCall
  // do something
  // a.Sync; The Compiler will call this for us in the Interface._Release method

end;

{

  type   TCalcThread = class(TThread)
  private
  procedure RefreshCount;
  protected
  procedure Execute; override;
  public     ConnStr : widestring;
  SQLString : widestring;
  ListBox : TListBox;
  Priority: TThreadPriority;
  TicksLabel : TLabel;
  Ticks : Cardinal;
  end;
}

{ TCalcThread }

procedure TCalcThread.Execute;
var
  AdoDAtaSet1: TAdoDAtaSet;
  k: Integer;
begin
  inherited;
  CoInitialize(nil); // CoInitialize was not called
  AdoDAtaSet1 := TADODataSet.Create(nil);
  try
    // MUST USE OWN CONNECTION // Qry.Connection := Form1.ADOConnection1;
    AdoDAtaSet1.ConnectionString := ConnStr;
    AdoDAtaSet1.CursorLocation := clUseServer;
    AdoDAtaSet1.LockType := ltReadOnly;
    AdoDAtaSet1.CursorType := ctOpenForwardOnly;
    AdoDAtaSet1.CommandText := SQLString;

    AdoDAtaSet1.Active := true;
    adoClient.Clone(AdoDAtaSet1);
    while NOT AdoDAtaSet1.Eof and NOT Terminated do
    begin
      //ListBox.Items.Insert(0, Format('%s - %d', [AdoDAtaSet1.Fields[0].asString,
       // AdoDAtaSet1.Fields[1].AsInteger]));
      // Canvas Does NOT Allow Drawing if not called through Synchronize
      //Synchronize(RefreshCount);
      AdoDAtaSet1.Next;
    end;
  finally
    AdoDAtaSet1.Free;
  end;
  CoUninitialize();

end;


function TFrmTestandoAsyncCalls.RunThread(SQLString: widestring;  Priority: TThreadPriority; AdoDAtaSetRetorno:TadoDataSet): TCalcThread;
var
  CalcThread : TCalcThread;
begin
   CalcThread := TCalcThread.Create(true) ;
   CalcThread.FreeOnTerminate := true;
   CalcThread.ConnStr := '';//colocar a coonection string.....
   CalcThread.SQLString := SQLString;
 //  CalcThread.ListBox := LB;
   CalcThread.Priority := Priority;
   CalcThread.adoClient := AdoDAtaSetRetorno;
  // CalcThread.OnTerminate := ThreadTerminated;
   CalcThread.Resume;
   Result := CalcThread;
end;

procedure TFrmTestandoAsyncCalls.exemploCalcThread;

var
ct1 : integer;
AdoRetorno:TadoDataSet;
begin
//ct1 := RunThread('SELECT * FROM CLTPONTO',  tpTimeCritical,AdoRetorno) ;
end;



{procedure TCalcThread.RefreshCount;
begin

end;
 }
{

  procedure TCalcThread.Execute; var   Qry : TADOQuery;   k : integer; begin   inherited;
  CoInitialize(nil) ;
  //CoInitialize was not called
  Qry := TADOQuery.Create(nil) ;
  try
  // MUST USE OWN CONNECTION // Qry.Connection := Form1.ADOConnection1;
  Qry.ConnectionString := ConnStr;
  Qry.CursorLocation := clUseServer;
  Qry.LockType := ltReadOnly;
  Qry.CursorType := ctOpenForwardOnly;
  Qry.SQL.Text := SQLString;      Qry.Open;
  while NOT Qry.Eof and NOT Terminated do
  begin
  ListBox.Items.Insert(0, Format('%s - %d', [Qry.Fields[0].asString,Qry.Fields[1].AsInteger])) ;
  //Canvas Does NOT Allow Drawing if not called through Synchronize
  Synchronize(RefreshCount) ;
  Qry.Next;
  end;
  finally
  Qry.Free;
  end;
  CoUninitialize() ;
  end;
}

end.
