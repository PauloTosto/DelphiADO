object FrmNMC: TFrmNMC
  Left = 0
  Top = 0
  Caption = 'FrmNMC'
  ClientHeight = 486
  ClientWidth = 769
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  Visible = True
  PixelsPerInch = 96
  TextHeight = 13
  object sbPdf: TSpeedButton
    Left = 8
    Top = 8
    Width = 97
    Height = 22
    Caption = 'PDF'
    OnClick = sbPdfClick
  end
  object Panel1: TPanel
    Left = 0
    Top = 40
    Width = 850
    Height = 449
    TabOrder = 0
    object DBGrid1: TDBGrid
      Left = 1
      Top = 1
      Width = 848
      Height = 447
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
    Left = 624
    Top = 16
  end
end
