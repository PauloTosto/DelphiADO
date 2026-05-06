object frmSelOrdemParc: TfrmSelOrdemParc
  Left = 160
  Top = 100
  Caption = 'Sele'#231#227'o Ordem de Vendas Parceiros'
  ClientHeight = 313
  ClientWidth = 433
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
  OnActivate = FormActivate
  OnClose = FormClose
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 433
    Height = 313
    Align = alClient
    TabOrder = 0
    object Label1: TLabel
      Left = 16
      Top = 18
      Width = 40
      Height = 13
      Caption = 'Produto:'
    end
    object Label2: TLabel
      Left = 19
      Top = 62
      Width = 39
      Height = 13
      Caption = 'Periodo:'
    end
    object SpOk: TSpeedButton
      Left = 29
      Top = 94
      Width = 49
      Height = 22
      Caption = '&Ok'
      OnClick = SpOkClick
    end
    object sbNovo: TSpeedButton
      Left = 29
      Top = 268
      Width = 42
      Height = 21
      Caption = '&Novo'
      OnClick = sbNovoClick
    end
    object sbEdita: TSpeedButton
      Left = 80
      Top = 268
      Width = 41
      Height = 21
      Caption = '&Edita'
      OnClick = sbEditaClick
    end
    object Label3: TLabel
      Left = 157
      Top = 91
      Width = 28
      Height = 13
      Caption = 'Safra:'
    end
    object sbExclui: TSpeedButton
      Left = 127
      Top = 268
      Width = 43
      Height = 22
      Caption = 'E&xclue'
      Visible = False
    end
    object CbProduto: TComboBox
      Left = 69
      Top = 12
      Width = 190
      Height = 21
      TabOrder = 0
    end
    object dtData1: TDateTimePicker
      Left = 70
      Top = 59
      Width = 82
      Height = 21
      Date = 36721.267539814800000000
      Time = 36721.267539814800000000
      TabOrder = 1
      OnChange = dtData1Change
    end
    object dtData2: TDateTimePicker
      Left = 175
      Top = 58
      Width = 82
      Height = 21
      Date = 36721.267539814800000000
      Time = 36721.267539814800000000
      TabOrder = 2
      OnChange = dtData2Change
    end
    object DBGridPVenda: TDBGrid
      Left = 16
      Top = 135
      Width = 384
      Height = 120
      TabOrder = 3
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'MS Sans Serif'
      TitleFont.Style = []
    end
    object medSafra: TMaskEdit
      Left = 194
      Top = 88
      Width = 60
      Height = 21
      EditMask = '0000;1; '
      MaxLength = 4
      TabOrder = 4
      Text = '    '
    end
  end
  object dsPVendas: TDataSource
    Left = 281
    Top = 25
  end
  object adoPVendas: TADODataSet
    Parameters = <>
    Left = 232
    Top = 264
  end
  object adoPesqCont: TADODataSet
    Parameters = <>
    Left = 360
    Top = 264
  end
end
