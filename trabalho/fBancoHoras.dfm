object frmBancoHoras: TfrmBancoHoras
  Left = 0
  Top = 0
  Caption = 'Banco de Horas'
  ClientHeight = 510
  ClientWidth = 512
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  Visible = True
  OnCreate = FormCreate
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 512
    Height = 57
    Align = alTop
    TabOrder = 0
    object SpeedButton1: TSpeedButton
      Left = 312
      Top = 16
      Width = 129
      Height = 22
      Caption = '&Consulta'
      OnClick = SpeedButton1Click
    end
    object dtData1: TDateTimePicker
      Left = 16
      Top = 16
      Width = 97
      Height = 21
      Date = 42296.544208009260000000
      Time = 42296.544208009260000000
      TabOrder = 0
    end
    object dtData2: TDateTimePicker
      Left = 152
      Top = 16
      Width = 97
      Height = 21
      Date = 42296.544208009260000000
      Time = 42296.544208009260000000
      TabOrder = 1
    end
  end
  object TPanel
    Left = 0
    Top = 57
    Width = 512
    Height = 453
    Align = alClient
    TabOrder = 1
    object DBGrid1: TDBGrid
      Left = 1
      Top = 1
      Width = 510
      Height = 451
      Align = alClient
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
  end
  object DataSource1: TDataSource
    Left = 392
    Top = 32
  end
end
