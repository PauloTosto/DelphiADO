unit testWinAPI1;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls;

const
  WM_THREAD_INFO = WM_USER;
  WM_THREAD_DESTROYED = WM_USER + 1;

type
  TfrmTestWinAPI = class(TForm)
    btnStartThread1: TButton;
    btnStartThread2: TButton;
    btnStopThread1 : TButton;
    lbLog: TListBox;
    procedure btnStartThread1Click(Sender: TObject);
    procedure btnStartThread2Click(Sender: TObject);
    procedure btnStopThread1Click(Sender: TObject);
  private
    FMainHandle: THandle;
    FStopThread1: boolean;
    FThread1: THandle;
    FThread2: THandle;
    FThread1ID: DWORD;
    FThread2ID: DWORD;
    procedure Log(const msg: string);
    procedure ReportThreadTerminated(Sender: TObject);
    procedure WMThreadInfo(var msg: TMessage); message WM_THREAD_INFO;
    procedure WMThreadDestroyed(var msg: TMessage); message WM_THREAD_DESTROYED;
  end;

var
  frmTestWinAPI: TfrmTestWinAPI;

implementation

{$R *.dfm}

const
  MSG_THREAD_START = 1;
  MSG_THREAD_WORKING = 2;
  MSG_THREAD_STOP = 3;

function ThreadProc1(stopFlag: PBoolean): DWORD; stdcall; // Delphi declares this as :Integer ! and misses 'stdcall' ! why?
begin
  PostMessage(frmTestWinAPI.Handle, WM_THREAD_INFO, MSG_THREAD_START, GetCurrentThreadID);
  while not stopFlag^ do begin
    // some real work could be done here
    Sleep(1000);
    PostMessage(frmTestWinAPI.Handle, WM_THREAD_INFO, MSG_THREAD_WORKING, GetCurrentThreadID);
  end;
  PostMessage(frmTestWinAPI.Handle, WM_THREAD_INFO, MSG_THREAD_STOP, GetCurrentThreadID);
  Result := 0;
end;

function ThreadProc2(pHandle: PHandle): DWORD; stdcall;
begin
  PostMessage(pHandle^, WM_THREAD_INFO, MSG_THREAD_START, GetCurrentThreadID);
  PostMessage(pHandle^, WM_THREAD_INFO, MSG_THREAD_WORKING, GetCurrentThreadID);
  // some real work could be done here
  Sleep(5000);
  PostMessage(pHandle^, WM_THREAD_INFO, MSG_THREAD_STOP, GetCurrentThreadID);
  PostMessage(pHandle^, WM_THREAD_DESTROYED, 0, GetCurrentThreadID);
  Result := 0;

end;

{ TfrmTestTThread }

procedure TfrmTestWinAPI.btnStartThread1Click(Sender: TObject);
begin

  Log('Starting thread ...');
  FStopThread1 := false;
  FThread1 := CreateThread(nil, 0, @ThreadProc1, @FStopThread1, 0, FThread1ID);
  if FThread1 = 0 then
    RaiseLastOSError; // RaiseLastWin32Error in older Delphis
  Log(Format('Started thread with ID %d', [FThread1ID]));
  btnStartThread1.Enabled := false;
  btnStopThread1.Enabled := true;
end;

procedure TfrmTestWinAPI.btnStartThread2Click(Sender: TObject);
begin
  Log('Creating thread ...');
  FMainHandle := Handle;
  FThread2 := CreateThread(nil, 0, @ThreadProc2, @FMainHandle, CREATE_SUSPENDED, FThread2ID);
  if FThread2 = 0 then
    RaiseLastOSError; // RaiseLastWin32Error in older Delphis
  Log(Format('Starting thread with ID %d', [FThread2ID]));
  ResumeThread(FThread2);
  btnStartThread2.Enabled := false;
end;

procedure TfrmTestWinAPI.btnStopThread1Click(Sender: TObject);
begin
  Log(Format('Stopping thread %d ...', [FThread1ID]));
  FStopThread1 := true;
  WaitForSingleObject(FThread1, INFINITE);
  CloseHandle(FThread1);
  Log('Thread stopped');
  btnStartThread1.Enabled := true;
  btnStopThread1.Enabled := false;
end;

procedure TfrmTestWinAPI.Log(const msg: string);
begin
  lbLog.ItemIndex := lbLog.Items.Add(msg);
end;

procedure TfrmTestWinAPI.ReportThreadTerminated(Sender: TObject);
begin
  Log(Format('Thread %d terminated', [TThread(Sender).ThreadID]));
  btnStartThread2.Enabled := true;
end;

procedure TfrmTestWinAPI.WMThreadDestroyed(var msg: TMessage);
begin
  Log(Format('Thread %d terminated', [msg.LParam]));
  btnStartThread2.Enabled := true;
end;

procedure TfrmTestWinAPI.WMThreadInfo(var msg: TMessage);
begin
  case msg.WParam of
    MSG_THREAD_START:
      Log(Format('Thread %d started', [msg.LParam]));
    MSG_THREAD_WORKING:
      Log(Format('Thread %d working ...', [msg.LParam]));
    MSG_THREAD_STOP:
      Log(Format('Thread %d stopping ...', [msg.LParam]));
  end;
end;

end.
