object FrmCortesCacau: TFrmCortesCacau
  Left = 0
  Top = 0
  Caption = 'Cortes Cacau'
  ClientHeight = 559
  ClientWidth = 835
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 835
    Height = 559
    Align = alClient
    TabOrder = 0
    ExplicitTop = 12
    ExplicitWidth = 833
    ExplicitHeight = 531
    object Panel2: TPanel
      Left = 1
      Top = 57
      Width = 833
      Height = 235
      Align = alTop
      TabOrder = 0
      ExplicitWidth = 831
      object SpeedButton1: TSpeedButton
        Left = 3
        Top = 6
        Width = 35
        Height = 22
        Caption = 'E&xcel'
        OnClick = SpeedButton1Click
      end
      object DBGMestre: TDBGrid
        Left = 38
        Top = 8
        Width = 420
        Height = 213
        ReadOnly = True
        TabOrder = 0
        TitleFont.Charset = DEFAULT_CHARSET
        TitleFont.Color = clWindowText
        TitleFont.Height = -11
        TitleFont.Name = 'Tahoma'
        TitleFont.Style = []
      end
    end
    object Panel3: TPanel
      Left = 1
      Top = 292
      Width = 833
      Height = 109
      Align = alTop
      TabOrder = 1
      ExplicitTop = 295
      ExplicitWidth = 831
      object DBGDetalhe: TDBGrid
        Left = 88
        Top = 7
        Width = 320
        Height = 99
        ReadOnly = True
        TabOrder = 0
        TitleFont.Charset = DEFAULT_CHARSET
        TitleFont.Color = clWindowText
        TitleFont.Height = -11
        TitleFont.Name = 'Tahoma'
        TitleFont.Style = []
      end
    end
    object Panel4: TPanel
      Left = 1
      Top = 401
      Width = 833
      Height = 153
      Align = alTop
      TabOrder = 2
      ExplicitWidth = 831
      object DBGDetalhe2: TDBGrid
        Left = 38
        Top = 4
        Width = 449
        Height = 134
        ReadOnly = True
        TabOrder = 0
        TitleFont.Charset = DEFAULT_CHARSET
        TitleFont.Color = clWindowText
        TitleFont.Height = -11
        TitleFont.Name = 'Tahoma'
        TitleFont.Style = []
      end
    end
    object pnCabecalho: TPanel
      Left = 1
      Top = 1
      Width = 833
      Height = 56
      Align = alTop
      TabOrder = 3
      ExplicitLeft = 33
      ExplicitTop = -15
      ExplicitWidth = 831
      object Label1: TLabel
        Left = 5
        Top = 8
        Width = 30
        Height = 13
        Caption = 'Setor:'
      end
      object Label2: TLabel
        Left = 168
        Top = 11
        Width = 40
        Height = 13
        Caption = 'Quadra:'
      end
      object spConsulta: TSpeedButton
        Left = 604
        Top = 8
        Width = 113
        Height = 22
        Caption = 'Consulta'
        OnClick = spConsultaClick
      end
      object EdSetor: TEdit
        Left = 41
        Top = 8
        Width = 121
        Height = 21
        TabOrder = 0
      end
      object EdQuadra: TEdit
        Left = 216
        Top = 8
        Width = 145
        Height = 21
        TabOrder = 1
      end
      object rgCaixas: TRadioGroup
        Left = 397
        Top = 2
        Width = 179
        Height = 33
        Caption = 'Caixas'
        Columns = 3
        ItemIndex = 0
        Items.Strings = (
          'Todos'
          'Com'
          'Sem')
        TabOrder = 2
        OnClick = rgCaixasClick
      end
    end
  end
  object dsMestre: TDataSource
    Left = 633
    Top = 113
  end
  object dsDetalhe: TDataSource
    Left = 625
    Top = 223
  end
  object SaveDialog1: TSaveDialog
    Left = 601
    Top = 49
  end
  object dsDetalhe2: TDataSource
    Left = 673
    Top = 287
  end
end
