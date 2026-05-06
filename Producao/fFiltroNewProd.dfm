object frmFiltroNewProd: TfrmFiltroNewProd
  Left = 162
  Top = 91
  BorderIcons = []
  Caption = 'Novo Lotes Produto'
  ClientHeight = 502
  ClientWidth = 512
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
    Top = 0
    Width = 511
    Height = 239
    TabOrder = 0
    object spMonta: TSpeedButton
      Left = 13
      Top = 145
      Width = 85
      Height = 21
      Caption = '&Filtro'
    end
    object sbLimpaFiltro: TSpeedButton
      Left = 13
      Top = 172
      Width = 85
      Height = 21
      Caption = '&Limpa Filtros'
    end
    object Label1: TLabel
      Left = 20
      Top = 6
      Width = 40
      Height = 13
      Caption = 'Produto:'
    end
    object Label3: TLabel
      Left = 21
      Top = 43
      Width = 25
      Height = 13
      Caption = 'Safra'
    end
    object Label2: TLabel
      Left = 21
      Top = 86
      Width = 99
      Height = 13
      Caption = 'Colheita Cacau Tipo:'
    end
    object lbContratos: TLabel
      Left = 235
      Top = 215
      Width = 110
      Height = 13
      Caption = 'Contrato(safra-numero):'
      Visible = False
    end
    object CbProdutos: TComboBox
      Left = 19
      Top = 22
      Width = 174
      Height = 21
      TabOrder = 0
    end
    object CbSafra: TComboBox
      Left = 20
      Top = 59
      Width = 66
      Height = 21
      TabOrder = 1
    end
    object cbTipoProd: TComboBox
      Left = 20
      Top = 102
      Width = 174
      Height = 21
      TabOrder = 2
    end
    object btnConsulta: TButton
      Left = 126
      Top = 145
      Width = 85
      Height = 21
      Caption = '&Ok'
      ModalResult = 1
      TabOrder = 3
      OnClick = btnConsultaClick
    end
    object Button1: TButton
      Left = 126
      Top = 172
      Width = 85
      Height = 21
      Caption = '&Cancele'
      ModalResult = 2
      TabOrder = 4
      OnClick = Button1Click
    end
    object rgEstagio: TRadioGroup
      Left = 235
      Top = 9
      Width = 126
      Height = 158
      Caption = 'Estagios'
      ItemIndex = 0
      Items.Strings = (
        'Sem Filtro'
        'Cocho Fermenta'#231#227'o'
        'Fazenda'
        'Deposito'
        'Aprove'
        'Catagem ')
      TabOrder = 5
    end
    object rgDestinos: TRadioGroup
      Left = 371
      Top = 15
      Width = 127
      Height = 114
      Caption = 'Armazenamento Bulk'
      ItemIndex = 0
      Items.Strings = (
        'Sem Filtro'
        'Fazenda'
        'Triagem'
        'Deposito Central')
      TabOrder = 6
    end
    object rgVendas: TRadioGroup
      Left = 235
      Top = 173
      Width = 263
      Height = 35
      Caption = 'Lotes Vendas'
      Columns = 3
      ItemIndex = 0
      Items.Strings = (
        'Sem Filtro'
        'Vendidos'
        'N'#227'o Vendidos')
      TabOrder = 7
      OnClick = rgVendasClick
    end
    object EdContratos: TEdit
      Left = 356
      Top = 212
      Width = 142
      Height = 21
      TabOrder = 8
      Visible = False
    end
    object seAnos: TSpinEdit
      Left = 116
      Top = 58
      Width = 34
      Height = 22
      MaxValue = 10
      MinValue = 1
      TabOrder = 9
      Value = 1
    end
  end
end
