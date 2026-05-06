object frmCadastro_Cliente: TfrmCadastro_Cliente
  Left = 0
  Top = 0
  Caption = 'Cadastro Fiscal'
  ClientHeight = 530
  ClientWidth = 939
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
  object PageControl1: TPageControl
    Left = 0
    Top = 40
    Width = 939
    Height = 449
    ActivePage = tsCliente
    Align = alClient
    TabOrder = 0
    object tsCliente: TTabSheet
      Caption = 'Cliente'
      object GroupBox5: TGroupBox
        Left = 4
        Top = 10
        Width = 914
        Height = 183
        Caption = 'Cliente'
        TabOrder = 0
        object Label12: TLabel
          Left = 8
          Top = 60
          Width = 91
          Height = 13
          Caption = 'Tipo de documento'
        end
        object Label13: TLabel
          Left = 8
          Top = 26
          Width = 99
          Height = 13
          Caption = '* Raz'#227'o social/Nome'
        end
        object lbInscEstadualDest: TLabel
          Left = 11
          Top = 103
          Width = 87
          Height = 13
          Caption = 'Inscri'#231#227'o Estadual'
        end
        object lbInscSUFRAMA: TLabel
          Left = 411
          Top = 101
          Width = 94
          Height = 13
          Caption = 'Inscri'#231#227'o SUFRAMA'
        end
        object lbDocumentoDest: TLabel
          Left = 237
          Top = 59
          Width = 25
          Height = 13
          Caption = 'CNPJ'
        end
        object lbEmailDest: TLabel
          Left = 12
          Top = 141
          Width = 24
          Height = 13
          Caption = 'Email'
        end
        object Edit2: TEdit
          Left = 115
          Top = 24
          Width = 768
          Height = 21
          TabOrder = 0
        end
        object edInscEstadualDest: TEdit
          Left = 114
          Top = 98
          Width = 175
          Height = 21
          NumbersOnly = True
          TabOrder = 1
        end
        object edInscSUFRAMA: TEdit
          Left = 517
          Top = 97
          Width = 175
          Height = 21
          NumbersOnly = True
          TabOrder = 2
        end
        object cbTipoDocumentoDest: TComboBox
          Left = 115
          Top = 57
          Width = 89
          Height = 21
          TabOrder = 3
          Items.Strings = (
            'CNPJ'
            'CPF')
        end
        object edDocumentoDest: TEdit
          Left = 287
          Top = 58
          Width = 175
          Height = 21
          Enabled = False
          ReadOnly = True
          TabOrder = 4
        end
        object edEmailDest: TEdit
          Left = 115
          Top = 139
          Width = 691
          Height = 21
          TabOrder = 5
        end
        object cbIsentoICMS: TCheckBox
          Left = 300
          Top = 101
          Width = 97
          Height = 17
          Caption = 'ISento ICMS'
          TabOrder = 6
        end
      end
      object GroupBox4: TGroupBox
        Left = 4
        Top = 212
        Width = 914
        Height = 158
        Caption = 'Endere'#231'o'
        TabOrder = 1
        object Label3: TLabel
          Left = 8
          Top = 24
          Width = 64
          Height = 13
          Caption = '* Logradouro'
        end
        object Label4: TLabel
          Left = 752
          Top = 26
          Width = 46
          Height = 13
          Caption = '* Numero'
        end
        object Label5: TLabel
          Left = 8
          Top = 59
          Width = 65
          Height = 13
          Caption = 'Complemento'
        end
        object Label6: TLabel
          Left = 758
          Top = 61
          Width = 19
          Height = 13
          Caption = 'CEP'
        end
        object Label7: TLabel
          Left = 495
          Top = 61
          Width = 37
          Height = 13
          Caption = '* Bairro'
        end
        object Label8: TLabel
          Left = 434
          Top = 95
          Width = 22
          Height = 13
          Caption = '* UF'
        end
        object Label9: TLabel
          Left = 558
          Top = 97
          Width = 52
          Height = 13
          Caption = '* Munic'#237'pio'
        end
        object Label10: TLabel
          Left = 9
          Top = 97
          Width = 19
          Height = 13
          Caption = 'Pa'#237's'
        end
        object Label11: TLabel
          Left = 10
          Top = 130
          Width = 24
          Height = 13
          Caption = 'Fone'
        end
        object EdLogradouroDest: TEdit
          Left = 85
          Top = 22
          Width = 653
          Height = 21
          TabOrder = 0
        end
        object edNumeroDest: TEdit
          Left = 810
          Top = 22
          Width = 68
          Height = 21
          NumbersOnly = True
          TabOrder = 1
        end
        object edComplementoDest: TEdit
          Left = 85
          Top = 57
          Width = 396
          Height = 21
          TabOrder = 2
        end
        object EdBairroDest: TEdit
          Left = 545
          Top = 57
          Width = 193
          Height = 21
          TabOrder = 3
        end
        object medCEPDest: TMaskEdit
          Left = 790
          Top = 57
          Width = 86
          Height = 21
          TabOrder = 4
          Text = ''
        end
        object cbUFDest: TComboBox
          Left = 470
          Top = 93
          Width = 62
          Height = 21
          TabOrder = 5
        end
        object cbMunicipioDest: TComboBox
          Left = 619
          Top = 92
          Width = 260
          Height = 21
          TabOrder = 6
        end
        object cbPaisDest: TComboBox
          Left = 85
          Top = 91
          Width = 317
          Height = 21
          TabOrder = 7
          Items.Strings = (
            '0 - N'#227'o se aplica'
            '1 - Opera'#231#227'o Presencial'
            '2 - Opera'#231#227'o N'#195'O Presencial,pela Internet'
            '3 - Opera'#231#227'o N'#195'O Presencial,pela TELEATENDIMENTO'
            '9 - Opera'#231#227'o N'#195'O Presencial,OUTROS'
            '')
        end
        object edTelefoneDest: TEdit
          Left = 85
          Top = 126
          Width = 157
          Height = 21
          TabOrder = 8
        end
      end
    end
    object tsProduto: TTabSheet
      Caption = 'Produto'
      ImageIndex = 1
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 420
      object GroupBox1: TGroupBox
        Left = 0
        Top = 0
        Width = 931
        Height = 196
        Align = alTop
        TabOrder = 0
        object lbCodigoProd: TLabel
          Left = 4
          Top = 38
          Width = 42
          Height = 13
          Caption = '* C'#243'digo'
        end
        object lbDescricaoProd: TLabel
          Left = 4
          Top = 8
          Width = 55
          Height = 13
          Caption = '* Descri'#231#227'o'
        end
        object lbNCM: TLabel
          Left = 580
          Top = 104
          Width = 22
          Height = 13
          Caption = 'NCM'
        end
        object lbExTipi: TLabel
          Left = 11
          Top = 104
          Width = 35
          Height = 13
          Caption = 'EX TIPI'
        end
        object lbUnComercial: TLabel
          Left = 8
          Top = 137
          Width = 53
          Height = 13
          Caption = 'Unid. Com.'
        end
        object lbValorUnitComercial: TLabel
          Left = 279
          Top = 136
          Width = 75
          Height = 13
          Caption = 'Valor Unit.Com.'
        end
        object lbUnitTrib: TLabel
          Left = 4
          Top = 168
          Width = 50
          Height = 13
          Caption = 'Unid. Trib.'
        end
        object lbQuantTrib: TLabel
          Left = 279
          Top = 168
          Width = 44
          Height = 13
          Caption = 'Qtd.Trib.'
        end
        object lbValorUNitTrib: TLabel
          Left = 580
          Top = 168
          Width = 72
          Height = 13
          Caption = 'Valor Unit.Trib.'
        end
        object Label2: TLabel
          Left = 9
          Top = 73
          Width = 23
          Height = 13
          Caption = 'EAN '
        end
        object Label15: TLabel
          Left = 279
          Top = 73
          Width = 96
          Height = 13
          Caption = 'EAN Unid.Tribut'#225'vel'
        end
        object Label1: TLabel
          Left = 279
          Top = 103
          Width = 35
          Height = 13
          Caption = 'G'#234'nero'
        end
        object edCodigoProd: TEdit
          Left = 85
          Top = 36
          Width = 729
          Height = 21
          TabOrder = 0
        end
        object edDescricaoProd: TEdit
          Left = 85
          Top = 6
          Width = 803
          Height = 21
          TabOrder = 1
        end
        object edNCM: TEdit
          Left = 661
          Top = 102
          Width = 155
          Height = 21
          TabOrder = 2
        end
        object edExTipi: TEdit
          Left = 85
          Top = 102
          Width = 156
          Height = 21
          TabOrder = 3
        end
        object edUnComercial: TEdit
          Left = 85
          Top = 132
          Width = 155
          Height = 21
          NumbersOnly = True
          TabOrder = 4
        end
        object edValorUnitComercial: TEdit
          Left = 385
          Top = 132
          Width = 160
          Height = 21
          NumbersOnly = True
          TabOrder = 5
        end
        object Edit1: TEdit
          Left = 85
          Top = 163
          Width = 155
          Height = 21
          NumbersOnly = True
          TabOrder = 6
        end
        object edQuantTrib: TEdit
          Left = 385
          Top = 163
          Width = 156
          Height = 21
          NumbersOnly = True
          TabOrder = 7
        end
        object edValorUnitTrib: TEdit
          Left = 666
          Top = 160
          Width = 160
          Height = 21
          NumbersOnly = True
          TabOrder = 8
        end
        object edEAN: TEdit
          Left = 85
          Top = 69
          Width = 155
          Height = 21
          NumbersOnly = True
          TabOrder = 9
        end
        object edEANTrib: TEdit
          Left = 385
          Top = 69
          Width = 156
          Height = 21
          NumbersOnly = True
          TabOrder = 10
        end
        object edtGenero: TEdit
          Left = 385
          Top = 102
          Width = 100
          Height = 21
          TabOrder = 11
        end
      end
      object GroupBox2: TGroupBox
        Left = 2
        Top = 203
        Width = 926
        Height = 209
        Caption = 'Impostos'
        TabOrder = 1
        object GroupBox3: TGroupBox
          Left = 8
          Top = 23
          Width = 915
          Height = 176
          Caption = 'ICMS'
          TabOrder = 0
          object sbIncluirICMS: TSpeedButton
            Left = 18
            Top = 147
            Width = 85
            Height = 22
            Caption = 'Incluir'
          end
          object sbDetalharICMS: TSpeedButton
            Left = 114
            Top = 147
            Width = 78
            Height = 22
            Caption = 'Detalhar'
            Enabled = False
          end
          object sbExcluirICMS: TSpeedButton
            Left = 201
            Top = 147
            Width = 85
            Height = 22
            Caption = 'Excluir'
            Enabled = False
          end
          object DBGrid1: TDBGrid
            Left = 10
            Top = 19
            Width = 894
            Height = 120
            TabOrder = 0
            TitleFont.Charset = DEFAULT_CHARSET
            TitleFont.Color = clWindowText
            TitleFont.Height = -11
            TitleFont.Name = 'Tahoma'
            TitleFont.Style = []
          end
        end
      end
    end
    object tsTRansportadora: TTabSheet
      Caption = 'Transportadora'
      ImageIndex = 2
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 420
      object GroupBox6: TGroupBox
        Left = 12
        Top = 6
        Width = 904
        Height = 129
        Caption = 'Transportadora'
        TabOrder = 0
        object Label14: TLabel
          Left = 8
          Top = 47
          Width = 91
          Height = 13
          Caption = 'Tipo de documento'
        end
        object Label16: TLabel
          Left = 8
          Top = 17
          Width = 99
          Height = 13
          Caption = '* Raz'#227'o social/Nome'
        end
        object Label17: TLabel
          Left = 12
          Top = 78
          Width = 87
          Height = 13
          Caption = 'Inscri'#231#227'o Estadual'
        end
        object lbTipoDocTRansp: TLabel
          Left = 237
          Top = 46
          Width = 25
          Height = 13
          Caption = 'CNPJ'
        end
        object edNomeTransp: TEdit
          Left = 115
          Top = 15
          Width = 768
          Height = 21
          TabOrder = 0
        end
        object edIETRansp: TEdit
          Left = 115
          Top = 73
          Width = 175
          Height = 21
          NumbersOnly = True
          TabOrder = 1
        end
        object cbTipoDocTransp: TComboBox
          Left = 115
          Top = 44
          Width = 89
          Height = 21
          TabOrder = 2
          Items.Strings = (
            'CNPJ'
            'CPF')
        end
        object edCNPJTRansp: TEdit
          Left = 287
          Top = 45
          Width = 175
          Height = 21
          Enabled = False
          ReadOnly = True
          TabOrder = 3
        end
        object cbIsentoTRansp: TCheckBox
          Left = 10
          Top = 104
          Width = 97
          Height = 17
          Caption = 'ISento ICMS'
          TabOrder = 4
        end
      end
      object GroupBox7: TGroupBox
        Left = 12
        Top = 155
        Width = 904
        Height = 114
        Caption = 'Endere'#231'o'
        TabOrder = 1
        object Label18: TLabel
          Left = 8
          Top = 24
          Width = 55
          Height = 13
          Caption = 'Logradouro'
        end
        object Label23: TLabel
          Left = 50
          Top = 69
          Width = 22
          Height = 13
          Caption = '* UF'
        end
        object Label24: TLabel
          Left = 174
          Top = 71
          Width = 43
          Height = 13
          Caption = 'Munic'#237'pio'
        end
        object edLogradouroTransp: TEdit
          Left = 85
          Top = 22
          Width = 803
          Height = 21
          TabOrder = 0
        end
        object ComboBox1: TComboBox
          Left = 86
          Top = 67
          Width = 62
          Height = 21
          TabOrder = 1
        end
        object ComboBox2: TComboBox
          Left = 235
          Top = 66
          Width = 260
          Height = 21
          TabOrder = 2
        end
      end
    end
  end
  object Panel1: TPanel
    Left = 0
    Top = 489
    Width = 939
    Height = 41
    Align = alBottom
    TabOrder = 1
    object sbfechar: TSpeedButton
      Left = 318
      Top = 9
      Width = 68
      Height = 22
      Caption = 'Fechar'
    end
    object sbExportar: TSpeedButton
      Left = 239
      Top = 9
      Width = 68
      Height = 22
      Caption = 'Exportar'
    end
    object sbExcluir: TSpeedButton
      Left = 162
      Top = 9
      Width = 68
      Height = 22
      Caption = 'Excluir'
    end
    object sbEditar: TSpeedButton
      Left = 87
      Top = 9
      Width = 68
      Height = 22
      Caption = 'Editar'
    end
    object sbIncluir: TSpeedButton
      Left = 10
      Top = 9
      Width = 68
      Height = 22
      Caption = 'Incluir'
      OnClick = sbIncluirClick
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 0
    Width = 939
    Height = 40
    Align = alTop
    TabOrder = 2
  end
  object ACBrNFe1: TACBrNFe
    Configuracoes.Geral.SSLLib = libCapicomDelphiSoap
    Configuracoes.Geral.FormatoAlerta = 'TAG:%TAGNIVEL% ID:%ID%/%TAG%(%DESCRICAO%) - %MSG%.'
    Configuracoes.Geral.IncluirQRCodeXMLNFCe = False
    Configuracoes.WebServices.UF = 'SP'
    Configuracoes.WebServices.AguardarConsultaRet = 0
    Configuracoes.WebServices.QuebradeLinha = '|'
    Left = 328
    Top = 16
  end
end
