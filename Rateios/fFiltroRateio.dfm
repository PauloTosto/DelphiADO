object frmFiltroRateio: TfrmFiltroRateio
  Left = 295
  Top = 130
  Caption = 'Gera'#231#227'o de Rateio '
  ClientHeight = 382
  ClientWidth = 384
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  FormStyle = fsMDIChild
  OldCreateOrder = False
  Position = poScreenCenter
  Visible = True
  OnClose = FormClose
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 392
    Height = 104
    TabOrder = 0
    object Label1: TLabel
      Left = 86
      Top = 7
      Width = 54
      Height = 13
      Caption = 'P e r i o d o'
    end
    object sbSaida: TSpeedButton
      Left = 241
      Top = 5
      Width = 127
      Height = 21
      Caption = '&Saida'
      OnClick = sbSaidaClick
    end
    object sbConsulta: TSpeedButton
      Left = 242
      Top = 29
      Width = 127
      Height = 21
      Caption = '&Lan'#231'amentos Rateio'
      OnClick = sbConsultaClick
    end
    object SpeedButton2: TSpeedButton
      Left = 243
      Top = 78
      Width = 127
      Height = 21
      Caption = '&Mostrar Custos Parceiros'
      OnClick = SpeedButton2Click
    end
    object SpeedButton1: TSpeedButton
      Left = 242
      Top = 54
      Width = 127
      Height = 21
      Caption = '&Remunera'#231#227'o Inv.'
      OnClick = SpeedButton1Click
    end
    object dtData1: TDateTimePicker
      Left = 26
      Top = 21
      Width = 83
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 0
      OnChange = dtData1Change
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
    object CBObjetos: TComboBox
      Left = 24
      Top = 55
      Width = 210
      Height = 21
      TabOrder = 2
      Items.Strings = (
        '  Todos'
        '1-Servi'#231'os'
        '2-Insumos/Mat.'
        '3-Outros')
    end
  end
  object ActionList1: TActionList
    Left = 56
    Top = 120
    object actionbotaook: TAction
      Caption = '&Pesquisa'
    end
  end
  object QrObjetos: TADODataSet
    Parameters = <>
    Left = 56
    Top = 249
  end
  object QrInsumos: TADODataSet
    Parameters = <>
    Left = 56
    Top = 288
  end
end
