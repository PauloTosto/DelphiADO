unit testTThread1;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls;

type
  TTestThread1 = class(TThread)
  strict private
    FMsg: string;
  protected
    procedure Execute; override;
    procedure Log;
  end;

  TTestThread2 = class(TThread)
  strict private
    FMsg: string;
  protected
    procedure Execute; override;
    procedure Log;
  end;

  TfrmTestTThread = class(TForm)
    btnStartThread1: TButton;
    btnStartThread2: TButton;
    btnStopThread1: TButton;
    lbLog: TListBox;
    procedure btnStartThread1Click(Sender: TObject);
    procedure btnStartThread2Click(Sender: TObject);
    procedure btnStopThread1Click(Sender: TObject);
  private
    FThread1: TTestThread1;
    FThread2: TTestThread2;
    procedure Log(const msg: string);
    procedure ReportThreadTerminated(Sender: TObject);
  end;

var
  frmTestTThread: TfrmTestTThread;

implementation

{$R *.dfm}

{ TfrmTestTThread }

procedure TfrmTestTThread.btnStartThread1Click(Sender: TObject);
begin
  Log('Starting thread ...');
  FThread1 := TTestThread1.Create(false);
  Log(Format('Started thread with ID %d', [FThread1.ThreadID]));
  btnStartThread1.Enabled := false;
  btnStopThread1.Enabled := true;
end;

procedure TfrmTestTThread.btnStartThread2Click(Sender: TObject);
begin
  Log('Creating thread ...');
  FThread2 := TTestThread2.Create(true);
  FThread2.FreeOnTerminate := true;
  FThread2.OnTerminate := ReportThreadTerminated;
  Log(Format('Starting thread with ID %d', [FThread2.ThreadID]));
  FThread2.Resume;
  Log(Format('Started thread with ID %d', [FThread2.ThreadID]));
  btnStartThread2.Enabled := false;
end;

procedure TfrmTestTThread.btnStopThread1Click(Sender: TObject);
begin
  Log(Format('Stopping thread %d ...', [FThread1.ThreadID]));
  FThread1.Terminate;
  FThread1.WaitFor;
  FreeAndNil(FThread1);
  Log('Thread stopped');
  btnStartThread1.Enabled := true;
  btnStopThread1.Enabled := false;
end;

procedure TfrmTestTThread.Log(const msg: string);
begin
  lbLog.ItemIndex := lbLog.Items.Add(msg);
end;

procedure TfrmTestTThread.ReportThreadTerminated(Sender: TObject);
begin
  Log(Format('Thread %d terminated', [TThread(Sender).ThreadID]));
  btnStartThread2.Enabled := true;
end;

{ TTestThread1 }

procedure TTestThread1.Execute;
begin
  FMsg := Format('Thread %d started', [ThreadID]);
  Synchronize(Log);
  while not Terminated do begin
    // some real work could be done here
    Sleep(1000);
    FMsg := Format('Thread %d working ...', [ThreadID]);
    Synchronize(Log);
  end;
  FMsg := Format('Thread %d stopping ...', [ThreadID]);
  Synchronize(Log);
end;

procedure TTestThread1.Log;
begin
  frmTestTThread.Log(FMsg);
end;

{ TTestThread2 }

procedure TTestThread2.Execute;
begin
  FMsg := Format('Thread %d started', [ThreadID]);
  Synchronize(Log);
  FMsg := Format('Thread %d working ...', [ThreadID]);
  Synchronize(Log);
  // some real work could be done here
  Sleep(5000);
  FMsg := Format('Thread %d stopping ...', [ThreadID]);
  Synchronize(Log);
end;

procedure TTestThread2.Log;
begin
  frmTestTThread.Log(FMsg);
end;

end.
