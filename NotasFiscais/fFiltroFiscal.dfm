object frmFiltroFiscal: TfrmFiltroFiscal
  Left = 313
  Top = 123
  Caption = 'Consulta N.Fiscais Produ'#231#227'o'
  ClientHeight = 309
  ClientWidth = 459
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  OldCreateOrder = False
  Position = poScreenCenter
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = -1
    Width = 458
    Height = 130
    TabOrder = 0
    object Label1: TLabel
      Left = 86
      Top = 7
      Width = 54
      Height = 13
      Caption = 'P e r i o d o'
    end
    object sbMonta: TSpeedButton
      Left = 268
      Top = 21
      Width = 127
      Height = 21
      Caption = '&Filtro'
    end
    object sbLimpaFiltro: TSpeedButton
      Left = 268
      Top = 44
      Width = 127
      Height = 21
      Caption = '&Limpa Filtros'
    end
    object dtData1: TDateTimePicker
      Left = 26
      Top = 21
      Width = 83
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 0
    end
    object dtData2: TDateTimePicker
      Left = 116
      Top = 21
      Width = 81
      Height = 21
      Date = 36727.000000000000000000
      Time = 36727.000000000000000000
      TabOrder = 1
    end
    object cbPesquiseAvancado: TCheckBox
      Left = 33
      Top = 56
      Width = 161
      Height = 17
      Caption = 'Pesquise Avancado Contratos'
      TabOrder = 2
      Visible = False
    end
    object btnOk: TButton
      Left = 144
      Top = 91
      Width = 75
      Height = 25
      Caption = '&Ok'
      ModalResult = 1
      TabOrder = 3
    end
    object btnCancel: TButton
      Left = 268
      Top = 91
      Width = 75
      Height = 25
      Caption = '&Cancele'
      ModalResult = 2
      TabOrder = 4
    end
  end
  object ActionList1: TActionList
    Left = 56
    Top = 120
    object actionbotaook: TAction
      Caption = '&Pesquisa'
      OnUpdate = actionbotaookUpdate
    end
  end
end
