unit testOTL1;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls,
  OtlComm,
  OtlTask,
  OtlTaskControl;

type
  TfrmTestOTL = class(TForm)
    btnStartThread1: TButton;
    btnStartThread2: TButton;
    btnStopThread1 : TButton;
    lbLog: TListBox;
    procedure btnStartThread1Click(Sender: TObject);
    procedure btnStartThread2Click(Sender: TObject);
    procedure btnStopThread1Click(Sender: TObject);
  private
    FThread1: IOmniTaskControl;
    FThread2: IOmniTaskControl;
    procedure Log(const msg: string);
    procedure ReportProgress(const task: IOmniTaskControl; const msg: TOmniMessage);
    procedure Thread2Terminated(const task: IOmniTaskControl);
    //async
    procedure ThreadProc1(const task: IOmniTask);
    procedure ThreadProc2(const task: IOmniTask);
  end;

var
  frmTestOTL: TfrmTestOTL;

implementation

{$R *.dfm}

const
  MSG_THREAD_START = 1;
  MSG_THREAD_WORKING = 2;
  MSG_THREAD_STOP = 3;

{ TfrmTestTThread }

procedure TfrmTestOTL.btnStartThread1Click(Sender: TObject);
begin
  Log('Starting thread ...');
  FThread1 := CreateTask(ThreadProc1).OnMessage(ReportProgress).Run;
  Assert(assigned(FThread1));
  Log(Format('Started thread %d', [FThread1.UniqueID])); 
  btnStartThread1.Enabled := false;
  btnStopThread1.Enabled := true;
end;

procedure TfrmTestOTL.btnStartThread2Click(Sender: TObject);
begin
  Log('Starting thread ...');
  FThread2 := CreateTask(ThreadProc2)
    .OnMessage(ReportProgress)
    .OnTerminated(Thread2Terminated);
  Assert(assigned(FThread2));
  FThread2.Run; // just for demo
  Log(Format('Started thread %d', [FThread2.UniqueID])); 
  btnStartThread2.Enabled := false;
end;

procedure TfrmTestOTL.btnStopThread1Click(Sender: TObject);
begin
  Log('Stopping thread ...');
  FThread1.Terminate;
  FThread1 := nil;
  Log('Thread stopped');
  btnStartThread1.Enabled := true;
  btnStopThread1.Enabled := false;
end;

procedure TfrmTestOTL.Log(const msg: string);
begin
  lbLog.ItemIndex := lbLog.Items.Add(msg);
end;

procedure TfrmTestOTL.Thread2Terminated(const task: IOmniTaskControl);
begin
  Log(Format('Thread %d terminated', [task.UniqueID]));
  FThread2 := nil;
  btnStartThread2.Enabled := true;
end;

procedure TfrmTestOTL.ThreadProc1(const task: IOmniTask);
begin
  task.Comm.Send(MSG_THREAD_START);
  while not task.Terminated do begin
    // some real work could be done here
    Sleep(1000);
    task.Comm.Send(MSG_THREAD_WORKING);
  end;
  task.Comm.Send(MSG_THREAD_STOP);
end;

procedure TfrmTestOTL.ThreadProc2(const task: IOmniTask);
begin
  task.Comm.Send(MSG_THREAD_START);
  task.Comm.Send(MSG_THREAD_WORKING);
  // some real work could be done here
  Sleep(5000);
  task.Comm.Send(MSG_THREAD_STOP);
end;

procedure TfrmTestOTL.ReportProgress(const task: IOmniTaskControl; const msg:
  TOmniMessage);
begin
  case msg.MsgID of
    MSG_THREAD_START:
      Log(Format('Thread %d started', [task.UniqueID]));
    MSG_THREAD_WORKING:
      Log(Format('Thread %d working ...', [task.UniqueID]));
    MSG_THREAD_STOP:
      Log(Format('Thread %d stopping ...', [task.UniqueID]));
  end;
end;

end.
