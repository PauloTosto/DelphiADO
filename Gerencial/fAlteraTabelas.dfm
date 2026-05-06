object frmAlteraTabela: TfrmAlteraTabela
  Left = 0
  Top = 0
  Caption = 'Ajuste Gerencial Tabelas'
  ClientHeight = 576
  ClientWidth = 870
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  FormStyle = fsMDIForm
  OldCreateOrder = False
  Visible = True
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 31
    Width = 870
    Height = 102
    Align = alTop
    TabOrder = 1
    object SpeedButton1: TSpeedButton
      Left = 656
      Top = 27
      Width = 103
      Height = 22
      Caption = '&Pesquise'
      OnClick = SpeedButton1Click
    end
    object lb1: TLabel
      Left = 4
      Top = 7
      Width = 378
      Height = 13
      Caption = 
        'Informe Dados para a Pesquisa (para pesquisar um dado em branco ' +
        'digite -1) )'
    end
    object Label4: TLabel
      Left = 24
      Top = 36
      Width = 30
      Height = 13
      Caption = 'Setor:'
    end
    object Label5: TLabel
      Left = 246
      Top = 35
      Width = 37
      Height = 13
      Caption = 'Centro:'
    end
    object Label6: TLabel
      Left = 430
      Top = 35
      Width = 40
      Height = 13
      Caption = 'Quadra:'
    end
    object Label7: TLabel
      Left = 16
      Top = 73
      Width = 38
      Height = 13
      Caption = 'Modelo:'
    end
    object Label8: TLabel
      Left = 299
      Top = 73
      Width = 39
      Height = 13
      Caption = 'Servi'#231'o:'
    end
    object sbExcel: TSpeedButton
      Left = 656
      Top = 74
      Width = 103
      Height = 22
      Action = Action1
      OnClick = sbExcelClick
    end
    object CBSetores: TComboBox
      Left = 58
      Top = 31
      Width = 173
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 0
      OnChange = CBSetoresChange
    end
    object CBCentros: TComboBox
      Left = 285
      Top = 31
      Width = 131
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 1
      OnChange = CBCentrosChange
      OnEnter = CBCentrosEnter
    end
    object CBQuadras: TComboBox
      Left = 472
      Top = 32
      Width = 124
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 2
      OnChange = CBQuadrasChange
      OnEnter = CBQuadrasEnter
    end
    object CBModelo: TComboBox
      Left = 58
      Top = 71
      Width = 226
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 3
      OnChange = CBModeloChange
    end
    object CBServico: TComboBox
      Left = 342
      Top = 72
      Width = 256
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 4
      OnChange = CBServicoChange
      OnEnter = CBServicoEnter
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 133
    Width = 870
    Height = 97
    Align = alTop
    Color = clYellow
    ParentBackground = False
    TabOrder = 2
    object Label3: TLabel
      Left = 16
      Top = 63
      Width = 38
      Height = 13
      Caption = 'Modelo:'
    end
    object Label9: TLabel
      Left = 24
      Top = 26
      Width = 30
      Height = 13
      Caption = 'Setor:'
    end
    object Label10: TLabel
      Left = 246
      Top = 25
      Width = 37
      Height = 13
      Caption = 'Centro:'
    end
    object Label11: TLabel
      Left = 299
      Top = 63
      Width = 39
      Height = 13
      Caption = 'Servi'#231'o:'
    end
    object Label12: TLabel
      Left = 430
      Top = 25
      Width = 40
      Height = 13
      Caption = 'Quadra:'
    end
    object spAltera: TSpeedButton
      Left = 656
      Top = 26
      Width = 110
      Height = 22
      Action = Action1
      Caption = '&Altera'
      OnClick = spAlteraClick
    end
    object CBSetores2: TComboBox
      Left = 58
      Top = 24
      Width = 173
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 0
      OnChange = CBSetores2Change
    end
    object CBQuadras2: TComboBox
      Left = 472
      Top = 25
      Width = 126
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 2
      OnEnter = CBQuadras2Enter
    end
    object CBCentros2: TComboBox
      Left = 285
      Top = 24
      Width = 131
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 1
      OnChange = CBCentros2Change
      OnEnter = CBCentros2Enter
    end
    object CBModelo2: TComboBox
      Left = 58
      Top = 58
      Width = 226
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 3
      OnChange = CBModelo2Change
    end
    object CBServico2: TComboBox
      Left = 342
      Top = 58
      Width = 256
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 4
      OnEnter = CBServico2Enter
    end
  end
  object Panel3: TPanel
    Left = 0
    Top = 230
    Width = 870
    Height = 346
    Align = alClient
    TabOrder = 3
    object DBGrid1: TDBGrid
      Left = 1
      Top = 1
      Width = 868
      Height = 344
      Align = alClient
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
  end
  object Panel4: TPanel
    Left = 0
    Top = 0
    Width = 870
    Height = 31
    Align = alTop
    TabOrder = 0
    object Label1: TLabel
      Left = 18
      Top = 8
      Width = 41
      Height = 13
      Caption = 'Tabelas:'
    end
    object Label2: TLabel
      Left = 377
      Top = 8
      Width = 40
      Height = 13
      Caption = 'Periodo:'
    end
    object cbTabelas: TComboBox
      Left = 77
      Top = 4
      Width = 237
      Height = 22
      Style = csOwnerDrawFixed
      TabOrder = 0
      OnChange = cbTabelasChange
      Items.Strings = (
        'CLTPONTO - Lan'#231'amentos Pontos'
        'INSUMOS   - Lan'#231'ados pelo ALMOXARIFADO'
        'INSUMOS   - Lan'#231'ados Diretamente'
        'SERVI'#199'OS TERCEIROS (DIVERSOS)'
        'MAQ e EQUIPAMENTO'
        'RECEITAS (entradas de recursos)')
    end
    object dtData2: TDateTimePicker
      Left = 529
      Top = 3
      Width = 81
      Height = 21
      Date = 42069.519434282410000000
      Time = 42069.519434282410000000
      TabOrder = 2
      OnChange = dtData2Change
    end
    object dtData1: TDateTimePicker
      Left = 425
      Top = 3
      Width = 81
      Height = 21
      Date = 42069.519434282410000000
      Time = 42069.519434282410000000
      TabOrder = 1
      OnChange = dtData1Change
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
      Caption = 'E&xcel'
      OnUpdate = Action1Update
    end
  end
  object SaveDialog1: TSaveDialog
    Left = 600
    Top = 32
  end
end
