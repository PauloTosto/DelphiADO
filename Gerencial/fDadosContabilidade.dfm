object FrmDadosContabilidade: TFrmDadosContabilidade
  Left = 0
  Top = 0
  Caption = 'Transferencia de Dados Para a Contabilidade'
  ClientHeight = 453
  ClientWidth = 889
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
    Width = 889
    Height = 120
    Align = alTop
    TabOrder = 0
    object sbSaida: TSpeedButton
      Left = 772
      Top = 65
      Width = 99
      Height = 18
      Caption = '&Saida'
      OnClick = sbSaidaClick
    end
    object sbConsulta: TSpeedButton
      Left = 772
      Top = 41
      Width = 97
      Height = 18
      Caption = '&Consulta'
      OnClick = sbConsultaClick
    end
    object Transfere: TSpeedButton
      Left = 772
      Top = 18
      Width = 97
      Height = 17
      Action = actTransfere
    end
    object Label1: TLabel
      Left = 16
      Top = 12
      Width = 36
      Height = 13
      Caption = 'Periodo'
    end
    object Label2: TLabel
      Left = 490
      Top = 12
      Width = 117
      Height = 13
      Caption = 'Caminho para o MOVFIN'
    end
    object dtData1: TDateTimePicker
      Left = 66
      Top = 12
      Width = 83
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 0
      OnChange = dtData1Change
    end
    object rbRelatorio: TRadioGroup
      Left = 254
      Top = 9
      Width = 226
      Height = 95
      Caption = 'Transferencias no Perido MovFin'
      ItemIndex = 0
      Items.Strings = (
        'Inserir Registros no MOVIN'
        'Apagar Registros no  MOVIN ')
      TabOrder = 1
      OnClick = rbRelatorioClick
    end
    object DriveComboBox1: TDriveComboBox
      Left = 493
      Top = 32
      Width = 96
      Height = 19
      DirList = DirectoryListBox1
      TabOrder = 2
    end
    object DirectoryListBox1: TDirectoryListBox
      Left = 607
      Top = 33
      Width = 145
      Height = 79
      TabOrder = 3
    end
    object dtData2: TDateTimePicker
      Left = 165
      Top = 12
      Width = 83
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 4
      OnChange = dtData2Change
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 448
    Width = 889
    Height = 5
    Hint = 'Exibi'#231#227'o de dados para contabilidade'
    Align = alBottom
    TabOrder = 1
  end
  object DBGrid1: TDBGrid
    Left = 0
    Top = 120
    Width = 889
    Height = 328
    Hint = 'Grade de exibi'#231#227'o de dados'
    Align = alClient
    DataSource = dsDados
    Font.Charset = DEFAULT_CHARSET
    Font.Color = clRed
    Font.Height = -11
    Font.Name = 'Tahoma'
    Font.Style = []
    ParentFont = False
    TabOrder = 2
    TitleFont.Charset = DEFAULT_CHARSET
    TitleFont.Color = clWindowText
    TitleFont.Height = -11
    TitleFont.Name = 'Tahoma'
    TitleFont.Style = []
  end
  object ActionList1: TActionList
    Left = 381
    Top = 42
    object actTransfere: TDataSetEdit
      Category = 'Dataset'
      Caption = '&Insere'
      ImageIndex = 6
      OnExecute = actTransfereExecute
      OnUpdate = actTransfereUpdate
      DataSource = dsDados
    end
  end
  object dsDados: TDataSource
    Left = 64
    Top = 56
  end
end
