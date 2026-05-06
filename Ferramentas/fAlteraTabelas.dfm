object frmAlteraTabela: TfrmAlteraTabela
  Left = 0
  Top = 0
  Caption = 'frmAlteraTabela'
  ClientHeight = 518
  ClientWidth = 826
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
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 826
    Height = 113
    Align = alTop
    TabOrder = 0
    object SpeedButton1: TSpeedButton
      Left = 656
      Top = 48
      Width = 103
      Height = 22
      Caption = '&Pesquise'
      OnClick = SpeedButton1Click
    end
    object CBSetores: TComboBox
      Left = 241
      Top = 9
      Width = 160
      Height = 21
      TabOrder = 0
      OnChange = CBSetoresChange
    end
    object CBCentros: TComboBox
      Left = 434
      Top = 9
      Width = 149
      Height = 21
      TabOrder = 1
      OnChange = CBCentrosChange
      OnEnter = CBCentrosEnter
    end
    object CBQuadras: TComboBox
      Left = 635
      Top = 9
      Width = 124
      Height = 21
      TabOrder = 2
      OnEnter = CBQuadrasEnter
    end
    object CBModelo: TComboBox
      Left = 126
      Top = 51
      Width = 181
      Height = 21
      TabOrder = 3
      OnChange = CBModeloChange
    end
    object CBServico: TComboBox
      Left = 377
      Top = 50
      Width = 235
      Height = 21
      TabOrder = 4
      OnEnter = CBServicoEnter
    end
    object dtData1: TDateTimePicker
      Left = 21
      Top = 8
      Width = 81
      Height = 21
      Date = 42069.519434282410000000
      Time = 42069.519434282410000000
      TabOrder = 5
    end
    object dtData2: TDateTimePicker
      Left = 109
      Top = 8
      Width = 81
      Height = 21
      Date = 42069.519434282410000000
      Time = 42069.519434282410000000
      TabOrder = 6
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 113
    Width = 826
    Height = 108
    Align = alTop
    TabOrder = 1
    object CBSetores2: TComboBox
      Left = 95
      Top = 24
      Width = 146
      Height = 21
      TabOrder = 0
    end
    object CBQuadras2: TComboBox
      Left = 466
      Top = 24
      Width = 181
      Height = 21
      TabOrder = 1
    end
    object CBCentros2: TComboBox
      Left = 271
      Top = 24
      Width = 149
      Height = 21
      TabOrder = 2
    end
    object CBModelo2: TComboBox
      Left = 144
      Top = 72
      Width = 145
      Height = 21
      TabOrder = 3
    end
    object CBServico2: TComboBox
      Left = 441
      Top = 72
      Width = 236
      Height = 21
      TabOrder = 4
    end
  end
  object Panel3: TPanel
    Left = 0
    Top = 221
    Width = 826
    Height = 297
    Align = alClient
    TabOrder = 2
    ExplicitTop = 241
    ExplicitHeight = 260
    object DBGrid1: TDBGrid
      Left = 1
      Top = 1
      Width = 824
      Height = 295
      Align = alClient
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
  end
  object dsTabela: TDataSource
    Left = 464
    Top = 88
  end
end
