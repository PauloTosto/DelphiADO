object frmRazaoGerencial: TfrmRazaoGerencial
  Left = 0
  Top = 0
  Caption = 'Razao Gerencial'
  ClientHeight = 605
  ClientWidth = 952
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  FormStyle = fsMDIForm
  OldCreateOrder = False
  Position = poMainFormCenter
  Visible = True
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 952
    Height = 107
    Align = alTop
    TabOrder = 0
    object sbExcel: TSpeedButton
      Left = 647
      Top = 76
      Width = 142
      Height = 22
      Action = Action1
      Caption = 'E&xcel'
      OnClick = sbExcelClick
    end
    object lb1: TLabel
      Left = 369
      Top = 7
      Width = 378
      Height = 13
      Caption = 
        'Informe Dados para a Pesquisa (para pesquisar um dado em branco ' +
        'digite -1) )'
    end
    object Label4: TLabel
      Left = 16
      Top = 43
      Width = 30
      Height = 13
      Caption = 'Setor:'
    end
    object Label5: TLabel
      Left = 233
      Top = 42
      Width = 37
      Height = 13
      Caption = 'Centro:'
    end
    object Label6: TLabel
      Left = 412
      Top = 42
      Width = 40
      Height = 13
      Caption = 'Quadra:'
    end
    object Label7: TLabel
      Left = 8
      Top = 77
      Width = 38
      Height = 13
      Caption = 'Modelo:'
    end
    object Label8: TLabel
      Left = 289
      Top = 77
      Width = 39
      Height = 13
      Caption = 'Servi'#231'o:'
    end
    object Label2: TLabel
      Left = 10
      Top = 10
      Width = 40
      Height = 13
      Caption = 'Periodo:'
    end
    object SpeedButton2: TSpeedButton
      Left = 647
      Top = 37
      Width = 142
      Height = 22
      Caption = ' &Pesquise Banco de Dados'
      OnClick = SpeedButton1Click
    end
    object CBSetores: TComboBox
      Left = 50
      Top = 38
      Width = 173
      Height = 21
      TabOrder = 0
      OnChange = CBSetoresChange
    end
    object CBCentros: TComboBox
      Left = 272
      Top = 38
      Width = 131
      Height = 21
      TabOrder = 1
      OnChange = CBCentrosChange
      OnEnter = CBCentrosEnter
    end
    object CBQuadras: TComboBox
      Left = 458
      Top = 36
      Width = 108
      Height = 21
      TabOrder = 2
      OnEnter = CBQuadrasEnter
    end
    object CBModelo: TComboBox
      Left = 50
      Top = 75
      Width = 226
      Height = 21
      TabOrder = 3
      OnChange = CBModeloChange
    end
    object CBServico: TComboBox
      Left = 331
      Top = 76
      Width = 253
      Height = 21
      TabOrder = 4
      OnEnter = CBServicoEnter
    end
    object dtData1: TDateTimePicker
      Left = 58
      Top = 5
      Width = 81
      Height = 21
      Date = 42069.519434282410000000
      Time = 42069.519434282410000000
      TabOrder = 5
      OnChange = dtData1Change
      OnDropDown = dtData2Change
    end
    object dtData2: TDateTimePicker
      Left = 162
      Top = 5
      Width = 81
      Height = 21
      Date = 42069.519434282410000000
      Time = 42069.519434282410000000
      TabOrder = 6
      OnChange = dtData2Change
    end
    object cbTotaliza: TCheckBox
      Left = 832
      Top = 41
      Width = 97
      Height = 16
      Caption = 'Totaliza'
      TabOrder = 7
    end
  end
  object Panel3: TPanel
    Left = 0
    Top = 212
    Width = 952
    Height = 393
    Align = alClient
    TabOrder = 1
    object DBGrid1: TDBGrid
      Left = 1
      Top = 1
      Width = 950
      Height = 359
      Align = alTop
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
    object sbTotais: TStatusBar
      Left = 12
      Top = 371
      Width = 93
      Height = 24
      Align = alNone
      Panels = <>
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 107
    Width = 952
    Height = 105
    Align = alTop
    Color = clYellow
    ParentBackground = False
    TabOrder = 2
    object Label3: TLabel
      Left = 8
      Top = 52
      Width = 38
      Height = 13
      Caption = 'Modelo:'
    end
    object Label9: TLabel
      Left = 16
      Top = 15
      Width = 30
      Height = 13
      Caption = 'Setor:'
    end
    object Label10: TLabel
      Left = 233
      Top = 15
      Width = 37
      Height = 13
      Caption = 'Centro:'
    end
    object Label11: TLabel
      Left = 289
      Top = 52
      Width = 39
      Height = 13
      Caption = 'Servi'#231'o:'
    end
    object Label12: TLabel
      Left = 412
      Top = 14
      Width = 40
      Height = 13
      Caption = 'Quadra:'
    end
    object spAltera: TSpeedButton
      Left = 834
      Top = 17
      Width = 110
      Height = 22
      Action = Action1
      Caption = '&Filtre Campos'
      OnClick = spAlteraClick
    end
    object Label1: TLabel
      Left = 612
      Top = -1
      Width = 41
      Height = 13
      Caption = 'Tabelas:'
    end
    object lbMateriais: TLabel
      Left = 618
      Top = 37
      Width = 47
      Height = 13
      Caption = 'Materiais:'
    end
    object Label13: TLabel
      Left = 7
      Top = 81
      Width = 67
      Height = 13
      Caption = 'Periodo Filtro:'
    end
    object CBSetores2: TComboBox
      Left = 50
      Top = 13
      Width = 173
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 0
      OnChange = CBSetores2Change
    end
    object CBQuadras2: TComboBox
      Left = 458
      Top = 13
      Width = 119
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 2
      OnEnter = CBQuadras2Enter
    end
    object CBCentros2: TComboBox
      Left = 272
      Top = 15
      Width = 131
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 1
      OnClick = CBCentros2Change
      OnEnter = CBCentros2Enter
    end
    object CBModelo2: TComboBox
      Left = 50
      Top = 47
      Width = 226
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 3
      OnChange = CBModelo2Change
    end
    object CBServico2: TComboBox
      Left = 331
      Top = 47
      Width = 253
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 4
      OnEnter = CBServico2Enter
    end
    object cbTabelas: TComboBox
      Left = 615
      Top = 14
      Width = 207
      Height = 22
      Style = csOwnerDrawFixed
      TabOrder = 5
      OnChange = cbTabelasChange
      Items.Strings = (
        'TODAS'
        'FOLHA TRABALHADORES'
        'INSUMOS (DIRETOS)'
        'ALMOXARIFADO'
        'ALMOXARIFADO E INSUMOS'
        'SERVI'#199'OS TERCEIROS (DIVERSOS)'
        'MAQ e EQUIPAMENTO'
        'RECEITAS (entradas de recursos)')
    end
    object cbMateriais: TComboBox
      Left = 615
      Top = 52
      Width = 207
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 6
    end
    object dtData1_2: TDateTimePicker
      Left = 79
      Top = 76
      Width = 81
      Height = 21
      Date = 42069.519434282410000000
      Time = 42069.519434282410000000
      TabOrder = 7
    end
    object dtData2_2: TDateTimePicker
      Left = 176
      Top = 76
      Width = 81
      Height = 21
      Date = 42069.519434282410000000
      Time = 42069.519434282410000000
      TabOrder = 8
    end
    object cbTotalizaFiltro: TCheckBox
      AlignWithMargins = True
      Left = 842
      Top = 62
      Width = 101
      Height = 17
      Caption = 'Totaliza Filtro'
      TabOrder = 9
      OnClick = cbTotalizaFiltroClick
    end
  end
  object dsTabela: TDataSource
    Left = 464
    Top = 88
  end
  object ActionList1: TActionList
    Left = 624
    Top = 184
    object Action1: TAction
      Caption = 'Action1'
      OnUpdate = Action1Update
    end
  end
  object SaveDialog1: TSaveDialog
    Left = 600
    Top = 32
  end
end
