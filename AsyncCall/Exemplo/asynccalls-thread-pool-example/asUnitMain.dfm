object AsyncCallsForm: TAsyncCallsForm
  Left = 0
  Top = 0
  Caption = 'AsyncCallsForm'
  ClientHeight = 216
  ClientWidth = 227
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  PixelsPerInch = 96
  TextHeight = 13
  object Memo1: TMemo
    Left = 11
    Top = 39
    Width = 161
    Height = 106
    Lines.Strings = (
      'Memo1')
    ScrollBars = ssBoth
    TabOrder = 0
  end
  object btnAddTasks: TButton
    Left = 8
    Top = 8
    Width = 165
    Height = 25
    Caption = 'Add tasks / AsyncCalls'
    TabOrder = 1
    OnClick = btnAddTasksClick
  end
  object btnCancelAll: TButton
    Left = 7
    Top = 151
    Width = 165
    Height = 25
    Caption = 'Cancel all'
    TabOrder = 2
    OnClick = btnCancelAllClick
  end
end
