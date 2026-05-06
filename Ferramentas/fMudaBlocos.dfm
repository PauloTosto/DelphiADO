object FrmMudaBlocos: TFrmMudaBlocos
  Left = 0
  Top = 0
  Caption = 'Ferramenta da Altera'#231#227'o de Blocos e Outros... '
  ClientHeight = 505
  ClientWidth = 829
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  Visible = True
  OnClose = FormClose
  OnCreate = FormCreate
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 829
    Height = 116
    Align = alTop
    TabOrder = 0
    object spAlteraSetor: TSpeedButton
      Left = 12
      Top = 11
      Width = 142
      Height = 22
      Caption = 'Altera Setor 7 para 8'
      OnClick = spAlteraSetorClick
    end
    object SpeedButton1: TSpeedButton
      Left = 13
      Top = 38
      Width = 212
      Height = 22
      Caption = 'Altera Centro Administracao 7 para 8'
      OnClick = SpeedButton1Click
    end
    object sbRateie_Blocos: TSpeedButton
      Left = 494
      Top = 4
      Width = 247
      Height = 34
      Caption = 'Rateie BLOCOS ITALIA (Folha,Produto,etc'
      OnClick = sbRateie_BlocosClick
    end
    object SpeedButton2: TSpeedButton
      Left = 504
      Top = 84
      Width = 161
      Height = 22
      Caption = 'Altera QUADRAS.DBF Paineiras'
      OnClick = SpeedButton2Click
    end
    object Label1: TLabel
      Left = 376
      Top = 34
      Width = 31
      Height = 26
      AutoSize = False
      Caption = 'Label1'
    end
    object sbRAteieCLTPONTO: TSpeedButton
      Left = 494
      Top = 44
      Width = 197
      Height = 34
      Caption = 'Rateie BLOCOS CLTPONTO (ITALIA)'
      OnClick = sbRAteieCLTPONTOClick
    end
    object Label2: TLabel
      Left = 13
      Top = 84
      Width = 121
      Height = 13
      Caption = 'Altera Glebas a Partir de:'
      Visible = False
    end
    object Label3: TLabel
      Left = 253
      Top = 88
      Width = 81
      Height = 13
      Caption = 'Tabela a Alterar:'
    end
    object sbMySqltoDBF_PLantas: TSpeedButton
      Left = 368
      Top = 8
      Width = 111
      Height = 22
      Caption = 'MySql PLantas para DBF'
      OnClick = sbMySqltoDBF_PLantasClick
    end
    object Button1: TButton
      Left = 226
      Top = 5
      Width = 109
      Height = 25
      Caption = 'Crie QUA_MUDA'
      TabOrder = 0
      OnClick = Button1Click
    end
    object ProgressBar1: TProgressBar
      Left = 256
      Top = 48
      Width = 214
      Height = 17
      TabOrder = 1
    end
    object DateTimePicker1: TDateTimePicker
      Left = 139
      Top = 79
      Width = 77
      Height = 21
      Date = 41609.000000000000000000
      Time = 41609.000000000000000000
      TabOrder = 2
      Visible = False
    end
    object cbTabelas: TComboBox
      Left = 339
      Top = 82
      Width = 145
      Height = 21
      TabOrder = 3
      Items.Strings = (
        '<nenhuma>'
        'PLANTIO'
        'CLTFOLHA'
        'CTACENTR'
        'PRODUTO'
        'MOVEST')
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 120
    Width = 821
    Height = 385
    TabOrder = 1
  end
  object DBGrid1: TDBGrid
    Left = 48
    Top = 140
    Width = 601
    Height = 153
    DataSource = DataSource1
    TabOrder = 2
    TitleFont.Charset = DEFAULT_CHARSET
    TitleFont.Color = clWindowText
    TitleFont.Height = -11
    TitleFont.Name = 'Tahoma'
    TitleFont.Style = []
    Visible = False
  end
  object DBGrid2: TDBGrid
    Left = 104
    Top = 334
    Width = 425
    Height = 120
    DataSource = DataSource2
    TabOrder = 3
    TitleFont.Charset = DEFAULT_CHARSET
    TitleFont.Color = clWindowText
    TitleFont.Height = -11
    TitleFont.Name = 'Tahoma'
    TitleFont.Style = []
    Visible = False
  end
  object SaveDialog1: TSaveDialog
    Left = 256
    Top = 128
  end
  object DataSource1: TDataSource
    Left = 344
    Top = 256
  end
  object DataSource2: TDataSource
    Left = 416
    Top = 296
  end
end
