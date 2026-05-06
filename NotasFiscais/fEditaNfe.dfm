object FrmEditaNotaFiscalE: TFrmEditaNotaFiscalE
  Left = 0
  Top = 0
  Caption = 'FrmEditaNotaFiscalE'
  ClientHeight = 592
  ClientWidth = 992
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  PixelsPerInch = 96
  TextHeight = 13
  object pnTop: TPanel
    Left = 0
    Top = 0
    Width = 992
    Height = 41
    Align = alTop
    TabOrder = 0
  end
  object Panel1: TPanel
    Left = 0
    Top = 551
    Width = 992
    Height = 41
    Align = alBottom
    TabOrder = 1
  end
  object PageControl1: TPageControl
    Left = 0
    Top = 41
    Width = 992
    Height = 510
    ActivePage = tsTotais
    Align = alClient
    TabOrder = 2
    object TabSheet1: TTabSheet
      Caption = 'Dados da NF-e'
      object PageControl2: TPageControl
        Left = 0
        Top = 0
        Width = 984
        Height = 482
        ActivePage = tsNFe
        Align = alClient
        TabOrder = 0
        object tsNFe: TTabSheet
          Caption = 'NF-e'
          object GroupBox1: TGroupBox
            Left = 0
            Top = 0
            Width = 976
            Height = 225
            Align = alTop
            TabOrder = 0
            object lbModelo: TLabel
              Left = 10
              Top = 4
              Width = 34
              Height = 13
              Caption = 'Modelo'
            end
            object lbSerie: TLabel
              Left = 83
              Top = 4
              Width = 33
              Height = 13
              Caption = '* S'#233'rie'
            end
            object lbNumero: TLabel
              Left = 140
              Top = 4
              Width = 46
              Height = 13
              Caption = '* N'#250'mero'
            end
            object Label1: TLabel
              Left = 265
              Top = 4
              Width = 126
              Height = 13
              Caption = '* Data e Hora  de emiss'#227'o'
            end
            object lbTipoDocumento: TLabel
              Left = 10
              Top = 55
              Width = 101
              Height = 13
              Caption = '* Tipo do Documento'
            end
            object lbDataHoraSaidaEntrada: TLabel
              Left = 155
              Top = 55
              Width = 155
              Height = 13
              Caption = '* Data e Hora  de sa'#237'da/entrada'
            end
            object lbFormaPagamento: TLabel
              Left = 326
              Top = 55
              Width = 111
              Height = 13
              Caption = '* Forma de pagamento'
            end
            object lbFormaEmissao: TLabel
              Left = 488
              Top = 55
              Width = 95
              Height = 13
              Caption = '* Forma de emiss'#227'o'
            end
            object lbFinalidadeEmissao: TLabel
              Left = 648
              Top = 55
              Width = 113
              Height = 13
              Caption = '* Finalidade de emiss'#227'o'
            end
            object lbTipoImpressaoDANFE: TLabel
              Left = 814
              Top = 55
              Width = 118
              Height = 13
              Caption = '* Tipo Impress'#227'o DANFE'
            end
            object lbConsumidorFinal: TLabel
              Left = 8
              Top = 113
              Width = 88
              Height = 13
              Caption = '* Consumidor final'
            end
            object lbDestinoOperacao: TLabel
              Left = 128
              Top = 113
              Width = 108
              Height = 13
              Caption = '* Destino da opera'#231#227'o'
            end
            object lbTipoAtendimento: TLabel
              Left = 284
              Top = 113
              Width = 93
              Height = 13
              Caption = '* Tipo Atendimento'
            end
            object lbNaturezaOperacao: TLabel
              Left = 512
              Top = 113
              Width = 116
              Height = 13
              Caption = '* Natureza da opera'#231#227'o'
            end
            object lbUF: TLabel
              Left = 657
              Top = 113
              Width = 22
              Height = 13
              Caption = '* UF'
            end
            object lbMunicipioOcorrencia: TLabel
              Left = 738
              Top = 113
              Width = 120
              Height = 13
              Caption = '* Munic'#237'pio de ocorr'#234'ncia'
            end
            object EdModelo: TEdit
              Left = 10
              Top = 20
              Width = 62
              Height = 21
              TabOrder = 0
            end
            object edSerie: TEdit
              Left = 83
              Top = 20
              Width = 46
              Height = 21
              NumbersOnly = True
              TabOrder = 1
            end
            object edNumero: TEdit
              Left = 140
              Top = 20
              Width = 108
              Height = 21
              NumbersOnly = True
              TabOrder = 2
            end
            object dtDataEmissao: TDateTimePicker
              Left = 265
              Top = 20
              Width = 81
              Height = 21
              Date = 42222.385510995370000000
              Time = 42222.385510995370000000
              TabOrder = 3
            end
            object dtHoraEmissao: TDateTimePicker
              Left = 352
              Top = 20
              Width = 73
              Height = 21
              Date = 42222.385510995370000000
              Time = 42222.385510995370000000
              Kind = dtkTime
              TabOrder = 4
            end
            object cbTipoDocumento: TComboBox
              Left = 10
              Top = 70
              Width = 130
              Height = 21
              TabOrder = 5
              Items.Strings = (
                '0 - Entrada'
                '1 - Sa'#237'da')
            end
            object dtDataSaidaEntrada: TDateTimePicker
              Left = 155
              Top = 68
              Width = 81
              Height = 21
              Date = 42222.385510995370000000
              Time = 42222.385510995370000000
              TabOrder = 6
            end
            object dtHoraSaidaEntrada: TDateTimePicker
              Left = 242
              Top = 68
              Width = 73
              Height = 21
              Date = 42222.385510995370000000
              Time = 42222.385510995370000000
              Kind = dtkTime
              TabOrder = 7
            end
            object cbFormaPagamento: TComboBox
              Left = 326
              Top = 67
              Width = 152
              Height = 21
              TabOrder = 8
              Items.Strings = (
                '0 - Pagamento '#224' vista'
                '1 - Pagamento a prazo'
                '2 - Outros')
            end
            object cbFormaEmissao: TComboBox
              Left = 488
              Top = 67
              Width = 152
              Height = 21
              TabOrder = 9
              Items.Strings = (
                'Normal '
                'Contig'#234'ncia FS-IA'
                'Contig'#234'ncia via EPEC'
                'Contig'#234'ncia via DPEC'
                'Contig'#234'ncia FS-DA'
                'Contig'#234'ncia SVC-AN '
                'Contig'#234'ncia SVC-RS')
            end
            object cbFinalidadeEmissao: TComboBox
              Left = 648
              Top = 68
              Width = 152
              Height = 21
              TabOrder = 10
              Items.Strings = (
                '1 - NF-e normal'
                '2 -  NF-e complementar'
                '3 -  NF-e de ajuste'
                '4 -  Devolu'#231#227'o de mercadoria')
            end
            object cbTipoImpressaoDANFE: TComboBox
              Left = 814
              Top = 68
              Width = 128
              Height = 21
              TabOrder = 11
              Items.Strings = (
                'Retrato'
                'Paisagem')
            end
            object cbConsumidorFinal: TComboBox
              Left = 10
              Top = 128
              Width = 104
              Height = 21
              TabOrder = 12
              Items.Strings = (
                '0 - N'#227'o'
                '1 - Sim')
            end
            object cbDestinoOperacao: TComboBox
              Left = 130
              Top = 128
              Width = 143
              Height = 21
              TabOrder = 13
              Items.Strings = (
                '1 - Opera'#231#227'o Interna'
                '2 - Opera'#231#227'o Interestadual'
                '3 - Opera'#231#227'o com o Exterior')
            end
            object cbTipoAtendimento: TComboBox
              Left = 286
              Top = 128
              Width = 211
              Height = 21
              TabOrder = 14
              Items.Strings = (
                '0 - N'#227'o se aplica'
                '1 - Opera'#231#227'o Presencial'
                '2 - Opera'#231#227'o N'#195'O Presencial,pela Internet'
                '3 - Opera'#231#227'o N'#195'O Presencial,pela TELEATENDIMENTO'
                '9 - Opera'#231#227'o N'#195'O Presencial,OUTROS'
                '')
            end
            object edNaturezaOperacao: TEdit
              Left = 512
              Top = 129
              Width = 136
              Height = 21
              TabOrder = 15
            end
            object cbUf: TComboBox
              Left = 659
              Top = 128
              Width = 62
              Height = 21
              TabOrder = 16
              Items.Strings = (
                '0 - N'#227'o se aplica'
                '1 - Opera'#231#227'o Presencial'
                '2 - Opera'#231#227'o N'#195'O Presencial,pela Internet'
                '3 - Opera'#231#227'o N'#195'O Presencial,pela TELEATENDIMENTO'
                '9 - Opera'#231#227'o N'#195'O Presencial,OUTROS'
                '')
            end
            object cbMunicipioOcorrencia: TComboBox
              Left = 740
              Top = 128
              Width = 210
              Height = 21
              TabOrder = 17
              Items.Strings = (
                '0 - N'#227'o se aplica'
                '1 - Opera'#231#227'o Presencial'
                '2 - Opera'#231#227'o N'#195'O Presencial,pela Internet'
                '3 - Opera'#231#227'o N'#195'O Presencial,pela TELEATENDIMENTO'
                '9 - Opera'#231#227'o N'#195'O Presencial,OUTROS'
                '')
            end
          end
        end
      end
    end
    object tsEmitente: TTabSheet
      Caption = 'Emitente'
      ImageIndex = 1
      object GroupBox3: TGroupBox
        Left = 6
        Top = 238
        Width = 955
        Height = 180
        Caption = 'Endere'#231'o'
        TabOrder = 0
        object lbLogradouro: TLabel
          Left = 8
          Top = 24
          Width = 64
          Height = 13
          Caption = '* Logradouro'
        end
        object lbnumerologradouro: TLabel
          Left = 792
          Top = 26
          Width = 46
          Height = 13
          Caption = '* Numero'
        end
        object lbComplemento: TLabel
          Left = 8
          Top = 68
          Width = 65
          Height = 13
          Caption = 'Complemento'
        end
        object lbCEP: TLabel
          Left = 792
          Top = 70
          Width = 28
          Height = 13
          Caption = '* CEP'
        end
        object lbBairro: TLabel
          Left = 558
          Top = 70
          Width = 37
          Height = 13
          Caption = '* Bairro'
        end
        object lbUFEmitente: TLabel
          Left = 428
          Top = 110
          Width = 22
          Height = 13
          Caption = '* UF'
        end
        object lbMunicipioEmitente: TLabel
          Left = 605
          Top = 113
          Width = 52
          Height = 13
          Caption = '* Munic'#237'pio'
        end
        object lbPaisEmitente: TLabel
          Left = 9
          Top = 113
          Width = 28
          Height = 13
          Caption = '* Pa'#237's'
        end
        object lbTelefoneEmitente: TLabel
          Left = 10
          Top = 149
          Width = 51
          Height = 13
          Caption = '* Telefone'
        end
        object edLogradouro: TEdit
          Left = 85
          Top = 22
          Width = 691
          Height = 21
          TabOrder = 0
        end
        object ednumerologradouro: TEdit
          Left = 853
          Top = 22
          Width = 86
          Height = 21
          NumbersOnly = True
          TabOrder = 1
        end
        object edComplemento: TEdit
          Left = 85
          Top = 66
          Width = 458
          Height = 21
          TabOrder = 2
        end
        object edBairro: TEdit
          Left = 619
          Top = 66
          Width = 157
          Height = 21
          TabOrder = 3
        end
        object meCEP: TMaskEdit
          Left = 853
          Top = 66
          Width = 86
          Height = 21
          TabOrder = 4
          Text = ''
        end
        object cbUFEmitente: TComboBox
          Left = 470
          Top = 109
          Width = 62
          Height = 21
          TabOrder = 5
          Items.Strings = (
            '0 - N'#227'o se aplica'
            '1 - Opera'#231#227'o Presencial'
            '2 - Opera'#231#227'o N'#195'O Presencial,pela Internet'
            '3 - Opera'#231#227'o N'#195'O Presencial,pela TELEATENDIMENTO'
            '9 - Opera'#231#227'o N'#195'O Presencial,OUTROS'
            '')
        end
        object cbMunicipioEmitente: TComboBox
          Left = 686
          Top = 108
          Width = 253
          Height = 21
          TabOrder = 6
          Items.Strings = (
            '0 - N'#227'o se aplica'
            '1 - Opera'#231#227'o Presencial'
            '2 - Opera'#231#227'o N'#195'O Presencial,pela Internet'
            '3 - Opera'#231#227'o N'#195'O Presencial,pela TELEATENDIMENTO'
            '9 - Opera'#231#227'o N'#195'O Presencial,OUTROS'
            '')
        end
        object cbPaisEmitente: TComboBox
          Left = 85
          Top = 107
          Width = 275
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
        object edtelefoneEmitente: TEdit
          Left = 85
          Top = 145
          Width = 157
          Height = 21
          TabOrder = 8
        end
      end
      object GroupBox2: TGroupBox
        Left = 6
        Top = 1
        Width = 955
        Height = 211
        Caption = 'Identifica'#231#227'o'
        TabOrder = 1
        object lbCNPJ: TLabel
          Left = 9
          Top = 21
          Width = 34
          Height = 13
          Caption = '* CNPJ'
        end
        object lbRazaoSocial: TLabel
          Left = 8
          Top = 47
          Width = 68
          Height = 13
          Caption = '* Raz'#227'o social'
        end
        object lbNomeFantasia: TLabel
          Left = 8
          Top = 78
          Width = 78
          Height = 13
          Caption = '* Nome fantasia'
        end
        object lbInscricaoEstadual: TLabel
          Left = 10
          Top = 112
          Width = 96
          Height = 13
          Caption = '* Inscri'#231#227'o Estadual'
        end
        object lbInscEstSubs: TLabel
          Left = 304
          Top = 111
          Width = 150
          Height = 13
          Caption = '* Insc. Est. do Subst.Tribut'#225'rio'
        end
        object lbInscMunicipal: TLabel
          Left = 7
          Top = 142
          Width = 76
          Height = 13
          Caption = '* Insc.Municipal'
        end
        object lbCNAE: TLabel
          Left = 301
          Top = 141
          Width = 36
          Height = 13
          Caption = '* CNAE'
        end
        object Label2: TLabel
          Left = 11
          Top = 171
          Width = 93
          Height = 13
          Caption = '* Regime Tribut'#225'rio'
        end
        object edCNPJ: TEdit
          Left = 113
          Top = 16
          Width = 175
          Height = 21
          TabOrder = 0
        end
        object edRazaoSocial: TEdit
          Left = 113
          Top = 45
          Width = 826
          Height = 21
          TabOrder = 1
        end
        object edNomeFantasia: TEdit
          Left = 113
          Top = 76
          Width = 826
          Height = 21
          TabOrder = 2
        end
        object edInscricaoEstadual: TEdit
          Left = 113
          Top = 107
          Width = 175
          Height = 21
          NumbersOnly = True
          TabOrder = 3
        end
        object edInscEstadualSubs: TEdit
          Left = 465
          Top = 107
          Width = 175
          Height = 21
          NumbersOnly = True
          TabOrder = 4
        end
        object edInscMunicipal: TEdit
          Left = 113
          Top = 137
          Width = 175
          Height = 21
          NumbersOnly = True
          TabOrder = 5
        end
        object edCNAE: TEdit
          Left = 465
          Top = 137
          Width = 175
          Height = 21
          NumbersOnly = True
          TabOrder = 6
        end
        object cbRegimeTributario: TComboBox
          Left = 115
          Top = 168
          Width = 525
          Height = 21
          TabOrder = 7
          Items.Strings = (
            'Simples Nacional'
            'Simples Nacional - excesso de sublimite de receita bruta'
            'Regime Normal')
        end
      end
    end
    object tsDestinatario: TTabSheet
      Caption = 'Destinatario/Remetente'
      ImageIndex = 2
      object GroupBox6: TGroupBox
        Left = 14
        Top = 382
        Width = 953
        Height = 79
        Caption = 'Local Retirada/Entrega'
        TabOrder = 0
        object cbLocalRetiradaDifEmitente: TCheckBox
          Left = 14
          Top = 18
          Width = 247
          Height = 17
          Caption = 'Local de retirada diferente do emitente'
          TabOrder = 0
        end
        object cbLocalEntregaDifDest: TCheckBox
          Left = 14
          Top = 41
          Width = 224
          Height = 17
          Caption = 'Local de entrega diferente do destinat'#225'rio'
          TabOrder = 1
        end
        object btnEnderecoRetiradaDifEmitente: TButton
          Left = 257
          Top = 15
          Width = 85
          Height = 25
          Caption = 'Endere'#231'o'
          Enabled = False
          TabOrder = 2
        end
        object btnEntregaDifDestinatario: TButton
          Left = 257
          Top = 42
          Width = 85
          Height = 25
          Caption = 'Endere'#231'o'
          Enabled = False
          TabOrder = 3
        end
      end
      object GroupBox4: TGroupBox
        Left = 14
        Top = 198
        Width = 953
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
          Left = 792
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
          Left = 792
          Top = 61
          Width = 19
          Height = 13
          Caption = 'CEP'
        end
        object Label7: TLabel
          Left = 558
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
          Width = 691
          Height = 21
          TabOrder = 0
        end
        object edNumeroDest: TEdit
          Left = 853
          Top = 22
          Width = 86
          Height = 21
          NumbersOnly = True
          TabOrder = 1
        end
        object edComplementoDest: TEdit
          Left = 85
          Top = 57
          Width = 458
          Height = 21
          TabOrder = 2
        end
        object EdBairroDest: TEdit
          Left = 619
          Top = 57
          Width = 157
          Height = 21
          TabOrder = 3
        end
        object medCEPDest: TMaskEdit
          Left = 853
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
          Items.Strings = (
            '0 - N'#227'o se aplica'
            '1 - Opera'#231#227'o Presencial'
            '2 - Opera'#231#227'o N'#195'O Presencial,pela Internet'
            '3 - Opera'#231#227'o N'#195'O Presencial,pela TELEATENDIMENTO'
            '9 - Opera'#231#227'o N'#195'O Presencial,OUTROS'
            '')
        end
        object cbMunicipioDest: TComboBox
          Left = 619
          Top = 92
          Width = 320
          Height = 21
          TabOrder = 6
          Items.Strings = (
            '0 - N'#227'o se aplica'
            '1 - Opera'#231#227'o Presencial'
            '2 - Opera'#231#227'o N'#195'O Presencial,pela Internet'
            '3 - Opera'#231#227'o N'#195'O Presencial,pela TELEATENDIMENTO'
            '9 - Opera'#231#227'o N'#195'O Presencial,OUTROS'
            '')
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
      object GroupBox5: TGroupBox
        Left = 14
        Top = 3
        Width = 955
        Height = 183
        Caption = 'Identifica'#231#227'o'
        TabOrder = 2
        object Label12: TLabel
          Left = 9
          Top = 21
          Width = 100
          Height = 13
          Caption = '* Tipo de documento'
        end
        object Label13: TLabel
          Left = 8
          Top = 47
          Width = 99
          Height = 13
          Caption = '* Raz'#227'o social/Nome'
        end
        object lbInscEstadualDest: TLabel
          Left = 319
          Top = 77
          Width = 87
          Height = 13
          Caption = 'Inscri'#231#227'o Estadual'
        end
        object lbInscSUFRAMA: TLabel
          Left = 9
          Top = 111
          Width = 94
          Height = 13
          Caption = 'Inscri'#231#227'o SUFRAMA'
        end
        object lbInscMunicipalDest: TLabel
          Left = 318
          Top = 109
          Width = 89
          Height = 13
          Caption = 'Inscri'#231#227'o Municipal'
        end
        object lbTipoContribuinteDest: TLabel
          Left = 11
          Top = 77
          Width = 82
          Height = 13
          Caption = 'Tipo Contribuinte'
        end
        object lbDocumentoDest: TLabel
          Left = 222
          Top = 21
          Width = 54
          Height = 13
          Caption = 'Documento'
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
          Top = 45
          Width = 826
          Height = 21
          TabOrder = 0
        end
        object edInscEstadualDest: TEdit
          Left = 422
          Top = 72
          Width = 175
          Height = 21
          NumbersOnly = True
          TabOrder = 1
        end
        object edInscSUFRAMA: TEdit
          Left = 115
          Top = 107
          Width = 175
          Height = 21
          NumbersOnly = True
          TabOrder = 2
        end
        object edInscMunicialDest: TEdit
          Left = 424
          Top = 104
          Width = 175
          Height = 21
          NumbersOnly = True
          TabOrder = 3
        end
        object cbTipoContribuinteDest: TComboBox
          Left = 115
          Top = 74
          Width = 174
          Height = 21
          TabOrder = 4
          Items.Strings = (
            '1 - Contribuinte ICMS'
            '2 - Contribuinte Isento'
            '9 - N'#227'o Contribuinte')
        end
        object cbTipoDocumentoDest: TComboBox
          Left = 116
          Top = 18
          Width = 89
          Height = 21
          TabOrder = 5
          Items.Strings = (
            'CNPJ'
            'CPF'
            'ESTRANGEIRO')
        end
        object edDocumentoDest: TEdit
          Left = 287
          Top = 18
          Width = 175
          Height = 21
          Enabled = False
          ReadOnly = True
          TabOrder = 6
        end
        object btnPesquisarDest: TButton
          Left = 478
          Top = 15
          Width = 85
          Height = 25
          Caption = 'Pesquisar'
          TabOrder = 7
        end
        object btnConsultarDest: TButton
          Left = 577
          Top = 15
          Width = 119
          Height = 25
          Caption = 'Consultar Cadastro'
          TabOrder = 8
        end
        object edEmailDest: TEdit
          Left = 115
          Top = 139
          Width = 691
          Height = 21
          TabOrder = 9
        end
      end
    end
    object tsProdutos: TTabSheet
      Caption = 'Produtos e Servi'#231'os'
      ImageIndex = 3
      object gbProdutos: TGroupBox
        Left = 0
        Top = 0
        Width = 984
        Height = 482
        Align = alClient
        TabOrder = 0
        object sbIncluirProdutos: TSpeedButton
          Left = 18
          Top = 449
          Width = 85
          Height = 22
          Caption = 'Incluir'
        end
        object sbDetalharProdutos: TSpeedButton
          Left = 114
          Top = 449
          Width = 78
          Height = 22
          Caption = 'Detalhar'
          Enabled = False
        end
        object sbExcluirProdutos: TSpeedButton
          Left = 201
          Top = 450
          Width = 85
          Height = 22
          Caption = 'Excluir'
          Enabled = False
        end
        object DBGProdutos: TDBGrid
          Left = 12
          Top = 15
          Width = 958
          Height = 414
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'Tahoma'
          TitleFont.Style = []
        end
      end
    end
    object tsTotais: TTabSheet
      Caption = 'Totais'
      ImageIndex = 4
      object lbTotalTributos: TLabel
        Left = 19
        Top = 15
        Width = 86
        Height = 13
        Caption = 'Total dos Tributos'
      end
      object EdTotalTributos: TEdit
        Left = 17
        Top = 35
        Width = 175
        Height = 21
        NumbersOnly = True
        TabOrder = 0
      end
      object PgControlTotal: TPageControl
        Left = 16
        Top = 83
        Width = 767
        Height = 288
        ActivePage = tsICMS
        TabOrder = 1
        object tsICMS: TTabSheet
          Caption = 'ICMS'
        end
        object tsISSQn: TTabSheet
          Caption = 'ISSQN'
          ImageIndex = 1
        end
        object tsRetencaoTributos: TTabSheet
          Caption = 'Reten'#231#227'o de Tributos'
          ImageIndex = 2
        end
      end
    end
  end
end
