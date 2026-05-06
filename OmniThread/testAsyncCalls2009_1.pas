unit testAsyncCalls2009_1;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls, AsyncCalls;

type
  TfrmTestAsyncCalls = class(TForm)
    btnStartThread1: TButton;
    btnStartThread2: TButton;
    btnStopThread1 : TButton;
    lbLog: TListBox;
    procedure btnStartThread1Click(Sender: TObject);
    procedure btnStartThread2Click(Sender: TObject);
    procedure btnStopThread1Click(Sender: TObject);
  private
    FStopThread1: boolean;
    FThreadCall1: IAsyncCall;
    procedure Log(const msg: string);
    procedure ReportProgress(param: integer);
    procedure Finished;
    procedure ThreadProc1(stopFlagInt: integer);
  end;

var
  frmTestAsyncCalls: TfrmTestAsyncCalls;

implementation

{$R *.dfm}

const
  MSG_THREAD_START = 1;
  MSG_THREAD_WORKING = 2;
  MSG_THREAD_STOP = 3;

{ TfrmTestTThread }

procedure TfrmTestAsyncCalls.btnStartThread1Click(Sender: TObject);
begin
  Log('Starting thread ...');
  FStopThread1 := false;
  FThreadCall1 := AsyncCall(ThreadProc1, integer(@FStopThread1));
  Assert(assigned(FThreadCall1));
  Log('Started thread'); // AsyncCalls threads have no IDs
  btnStartThread1.Enabled := false;
  btnStopThread1.Enabled := true;
end;

procedure TfrmTestAsyncCalls.btnStartThread2Click(Sender: TObject);
begin
  Log('Starting thread ...');
  TAsyncCalls.Invoke(procedure begin
    TAsyncCalls.VCLInvoke(procedure begin ReportProgress(MSG_THREAD_START); end);
    TAsyncCalls.VCLInvoke(procedure begin ReportProgress(MSG_THREAD_WORKING); end);
    // some real work could be done here
    Sleep(5000);
    TAsyncCalls.VCLInvoke(procedure begin ReportProgress(MSG_THREAD_STOP); end);
    TAsyncCalls.VCLSync(procedure begin Finished; end);
  end);
  Log('Started thread');
  btnStartThread2.Enabled := false;
end;

procedure TfrmTestAsyncCalls.btnStopThread1Click(Sender: TObject);
begin
  Log('Stopping thread ...');
  FStopThread1 := true;
  FThreadCall1.Sync;
  FThreadCall1 := nil;
  Log('Thread stopped');
  btnStartThread1.Enabled := true;
  btnStopThread1.Enabled := false;
end;

procedure TfrmTestAsyncCalls.Log(const msg: string);
begin
  lbLog.ItemIndex := lbLog.Items.Add(msg);
end;

procedure TfrmTestAsyncCalls.Finished;
begin
  Log('Thread terminated');
  btnStartThread2.Enabled := true;
end;

procedure TfrmTestAsyncCalls.ReportProgress(param: integer);
begin
  case param of
    MSG_THREAD_START:
      Log('Thread started');
    MSG_THREAD_WORKING:
      Log('Thread working ...');
    MSG_THREAD_STOP:
      Log('Thread stopping ...');
  end;
end;

procedure TfrmTestAsyncCalls.ThreadProc1(stopFlagInt: integer);
var
  stopFlag: PBoolean;
begin
  stopFlag := PBoolean(stopFlagInt);
  TAsyncCalls.VCLInvoke(procedure begin ReportProgress(MSG_THREAD_START); end);
  while not stopFlag^ do begin
    // some real work could be done here
    Sleep(1000);
    TAsyncCalls.VCLInvoke(procedure begin ReportProgress(MSG_THREAD_WORKING); end);
  end;
  TAsyncCalls.VCLInvoke(procedure begin ReportProgress(MSG_THREAD_STOP); end);
end;


end.
