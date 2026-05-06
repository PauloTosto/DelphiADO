object frmFertilImportaExcel: TfrmFertilImportaExcel
  Left = 0
  Top = 0
  Caption = 'frmFertilImportaExcel'
  ClientHeight = 396
  ClientWidth = 833
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  Visible = True
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 37
    Width = 833
    Height = 359
    Align = alClient
    TabOrder = 0
    object DBGrid1: TDBGrid
      Left = 1
      Top = 1
      Width = 831
      Height = 357
      Align = alClient
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 0
    Width = 833
    Height = 37
    Align = alTop
    TabOrder = 1
    object SpeedButton2: TSpeedButton
      Left = 24
      Top = 3
      Width = 106
      Height = 22
      Caption = 'Importe o Excel'
      OnClick = SpeedButton2Click
    end
    object lbLab: TLabel
      Left = 256
      Top = 8
      Width = 55
      Height = 13
      Caption = 'Laboratorio'
      Visible = False
    end
    object lbSetor: TLabel
      Left = 451
      Top = 9
      Width = 30
      Height = 13
      Caption = 'Setor:'
      Visible = False
    end
    object spSalveDBF: TSpeedButton
      Left = 582
      Top = 5
      Width = 89
      Height = 22
      Action = acGraveAltera
    end
    object sbGraveBloco: TSpeedButton
      Left = 729
      Top = 5
      Width = 88
      Height = 22
      Caption = 'Grave em Bloco'
      OnClick = sbGraveBlocoClick
    end
    object DtData: TDateTimePicker
      Left = 159
      Top = 5
      Width = 76
      Height = 21
      Date = 42527.469413483800000000
      Time = 42527.469413483800000000
      TabOrder = 0
      Visible = False
    end
    object edSetor: TEdit
      Left = 488
      Top = 5
      Width = 68
      Height = 21
      TabOrder = 1
      Visible = False
    end
    object EdLab: TEdit
      Left = 315
      Top = 5
      Width = 121
      Height = 21
      TabOrder = 2
      Visible = False
    end
  end
  object DataSource1: TDataSource
    Left = 464
    Top = 24
  end
  object SaveDialog1: TSaveDialog
    Left = 616
    Top = 16
  end
  object ActionList1: TActionList
    Left = 40
    Top = 149
    object acGraveAltera: TDataSetInsert
      Category = 'Dataset'
      Caption = 'Grave &altera'#231'oes'
      Hint = 'Insert'
      ImageIndex = 4
      OnExecute = acGraveAlteraExecute
      OnUpdate = acGraveAlteraUpdate
      DataSource = DataSource1
    end
  end
end
