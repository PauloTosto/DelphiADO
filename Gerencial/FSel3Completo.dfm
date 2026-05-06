object Frm3SelCompleto: TFrm3SelCompleto
  Left = 194
  Top = 108
  Caption = 'Relatorio Trabalhos nos Setores'
  ClientHeight = 526
  ClientWidth = 721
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
    Width = 721
    Height = 526
    Align = alClient
    TabOrder = 0
    object Label1: TLabel
      Left = 21
      Top = 23
      Width = 113
      Height = 13
      Caption = 'Per'#237'odo do  Relatorio...:'
    end
    object sbExcel2: TSpeedButton
      Left = 10
      Top = 301
      Width = 265
      Height = 25
      Caption = '&2- Excel (Peq.Empresa/Centro/Modelo/Evento)'
      Glyph.Data = {
        26040000424D2604000000000000360000002800000012000000120000000100
        180000000000F0030000C40E0000C40E00000000000000000000C0C0C0C0C0C0
        C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0
        C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C00000C0C0C0C0C0C0C0C0C0C0C0C0C0C0
        C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0
        C0C0C0C0C0C0C0C00000C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0
        C0C0C0C0C0C0C0C0C0C0C0C0C0C0000000000000000000000000000000C0C0C0
        0000C0C0C0000000000000000000000000000000000000000000000000000000
        0000000000007F78007F78007F78007F7800000000C0C0C00000C0C0C0000000
        7F787F7F787F7F787F7F787F7F787F7F787F7F787F7F787F0000007F7800FFF8
        00FFF800FFF8FF000000C0C0C0C0C0C00000C0C0C0C0C0C0000000FFF8007F78
        007F78007F78007F78007F78000000007F7800FFF800FFF800FFF8FF000000C0
        C0C0C0C0C0C0C0C00000C0C0C0C0C0C0C0C0C0000000FFF8007F78007F78007F
        78000000007F7800FFF800FFF800FFF8FF0000007F7800000000C0C0C0C0C0C0
        0000C0C0C0C0C0C0C0C0C0C0C0C0000000FFF8007F78000000007F7800FFF800
        FFF800FFF8FF000000000000000000000000C0C0C0C0C0C00000C0C0C0C0C0C0
        C0C0C0C0C0C0C0C0C00000000000007F7800FFF800FFF800FFF8FF000000C0C0
        C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C00000C0C0C0C0C0C0C0C0C0C0C0C0C0C0
        C00000007F7800FFF800FFF800FFF8FF000000000000C0C0C0C0C0C0C0C0C0C0
        C0C0C0C0C0C0C0C00000C0C0C0C0C0C0C0C0C0C0C0C00000007F7800FFF800FF
        F800FFF8FF0000007F78007F787F000000C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0
        0000C0C0C0C0C0C0C0C0C00000007F7800FFF800FFF800FFF8FF000000FFF800
        7F78007F78007F787F000000C0C0C0C0C0C0C0C0C0C0C0C00000C0C0C0C0C0C0
        0000007F7800FFF800FFF800FFF8FF000000C0C0C0000000FFF8007F78007F78
        007F787F000000C0C0C0C0C0C0C0C0C00000C0C0C0000000FFF8FFFFF8FFFFF8
        FFFFF8FF000000C0C0C0C0C0C0C0C0C0000000FFF800FFF800FFF800FFF80000
        0000C0C0C0C0C0C00000C0C0C0000000000000000000000000000000C0C0C0C0
        C0C0C0C0C0C0C0C0C0C0C0000000000000000000000000000000C0C0C0C0C0C0
        0000C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0
        C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C00000C0C0C0C0C0C0
        C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0
        C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C00000C0C0C0C0C0C0C0C0C0C0C0C0C0C0
        C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0C0
        C0C0C0C0C0C0C0C00000}
      OnClick = sbExcel2Click
    end
    object Label2: TLabel
      Left = 23
      Top = 72
      Width = 66
      Height = 13
      Caption = 'Peq.Empresa:'
    end
    object Label4: TLabel
      Left = 11
      Top = 239
      Width = 166
      Height = 13
      Caption = 'Servi'#231'os/Modelo/Modelo+Servi'#231'o:'
    end
    object medDataDe: TMaskEdit
      Left = 140
      Top = 15
      Width = 76
      Height = 21
      EditMask = '99/99/9999;1;_'
      MaxLength = 10
      TabOrder = 0
      Text = '  /  /    '
    end
    object medDataAte: TMaskEdit
      Left = 230
      Top = 15
      Width = 71
      Height = 21
      EditMask = '99/99/9999;1;_'
      MaxLength = 10
      TabOrder = 1
      Text = '  /  /    '
    end
    object cbSetores: TComboBox
      Left = 92
      Top = 67
      Width = 162
      Height = 21
      TabOrder = 2
      OnEnter = cbSetoresEnter
    end
    object rgRelatorio: TRadioGroup
      Left = 211
      Top = 148
      Width = 192
      Height = 76
      ItemIndex = 0
      Items.Strings = (
        'Cai&xa(Custeio e Investimento)'
        'S'#243' C&usteio'
        'S'#243' &Investimentos')
      TabOrder = 3
      Visible = False
    end
    object Panel2: TPanel
      Left = 365
      Top = 5
      Width = 217
      Height = 124
      BevelInner = bvRaised
      BevelOuter = bvLowered
      BevelWidth = 2
      TabOrder = 4
      object Label3: TLabel
        Left = 10
        Top = 97
        Width = 91
        Height = 13
        Caption = 'Pre'#231'o Me. Periodo:'
      end
      object lbQuant: TLabel
        Left = 9
        Top = 47
        Width = 84
        Height = 13
        Caption = 'Quantidade (@)  :'
        Visible = False
      end
      object LbValor: TLabel
        Left = 10
        Top = 69
        Width = 86
        Height = 13
        Caption = 'Valor Vendas(R$):'
        Visible = False
      end
      object LbQuant_: TLabel
        Left = 97
        Top = 48
        Width = 80
        Height = 13
        Alignment = taRightJustify
        AutoSize = False
        BiDiMode = bdRightToLeft
        ParentBiDiMode = False
        Visible = False
      end
      object lbVendas_: TLabel
        Left = 103
        Top = 69
        Width = 74
        Height = 13
        Alignment = taRightJustify
        AutoSize = False
        BiDiMode = bdRightToLeft
        ParentBiDiMode = False
        Visible = False
      end
      object Button1: TButton
        Left = 9
        Top = 16
        Width = 75
        Height = 25
        Caption = 'Calcule'
        TabOrder = 0
        OnClick = Button1Click
      end
    end
    object Edit1: TEdit
      Left = 10
      Top = 258
      Width = 473
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 5
    end
    object RadioGroup1: TRadioGroup
      Left = 9
      Top = 156
      Width = 187
      Height = 68
      Caption = 'Escolha:'
      ItemIndex = 0
      Items.Strings = (
        'Servi'#231'o'
        'Modelo'
        'Modelo e Servi'#231'o')
      TabOrder = 6
    end
    object rgAnalitico: TRadioGroup
      Left = 414
      Top = 173
      Width = 127
      Height = 51
      ItemIndex = 0
      Items.Strings = (
        'Anal'#237'tico'
        'Sint'#233'tico')
      TabOrder = 7
    end
    object rbPrecoTipoContrato: TRadioButton
      Left = 413
      Top = 132
      Width = 175
      Height = 17
      Caption = 'Aproprie pre'#231'o por tipo contrato'
      Checked = True
      TabOrder = 8
      TabStop = True
    end
    object pgPrecos: TPageControl
      Left = 1
      Top = 332
      Width = 719
      Height = 193
      ActivePage = TabSheet1
      Align = alBottom
      TabOrder = 9
      object TabSheet1: TTabSheet
        Caption = 'Cacau por Tipo'
        object DBGrid1: TDBGrid
          Left = 46
          Top = 0
          Width = 610
          Height = 163
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgCancelOnExit, dgTitleClick, dgTitleHotTrack]
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
        end
      end
    end
  end
  object DataSource1: TDataSource
    Left = 624
    Top = 240
  end
  object SaveDialog1: TSaveDialog
    DefaultExt = 'XLS'
    Left = 104
    Top = 112
  end
end
