object FrmDiretoPonto: TFrmDiretoPonto
  Left = 0
  Top = 0
  Caption = 'Relat'#243'rios Diretamente dos Pontos'
  ClientHeight = 577
  ClientWidth = 881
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
    Top = 88
    Width = 881
    Height = 491
    Align = alTop
    TabOrder = 0
    object DBGrid1: TDBGrid
      Left = 1
      Top = 1
      Width = 879
      Height = 446
      Align = alTop
      DataSource = dsDados
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
    object sbTotal: TStatusBar
      Left = 7
      Top = 453
      Width = 60
      Height = 26
      Align = alNone
      Panels = <>
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 0
    Width = 881
    Height = 88
    Align = alTop
    TabOrder = 1
    object sbAtividade: TSpeedButton
      Left = 178
      Top = 7
      Width = 137
      Height = 22
      Caption = 'Atividade Custo Trabalho'
      OnClick = sbAtividadeClick
    end
    object SpeedButton1: TSpeedButton
      Left = 321
      Top = 6
      Width = 141
      Height = 22
      Caption = '&Remunera'#231#227'o Trabalho'
      OnClick = SpeedButton1Click
    end
    object sbConsulte: TSpeedButton
      Left = 638
      Top = 8
      Width = 108
      Height = 22
      Caption = '&Agregado Atividade'
      Enabled = False
      Visible = False
      OnClick = sbConsulteClick
    end
    object sbExcel: TSpeedButton
      Left = 676
      Top = 8
      Width = 83
      Height = 22
      Caption = 'E&xcel'
      OnClick = sbExcelClick
    end
    object dtData1: TDateTimePicker
      Left = 7
      Top = 4
      Width = 75
      Height = 19
      Date = 42540.380058402780000000
      Time = 42540.380058402780000000
      TabOrder = 0
    end
    object dtData2: TDateTimePicker
      Left = 90
      Top = 2
      Width = 77
      Height = 24
      Date = 42540.380174953700000000
      Time = 42540.380174953700000000
      TabOrder = 1
    end
    object rgDemitidos: TRadioGroup
      Left = 474
      Top = 4
      Width = 131
      Height = 32
      Caption = 'Demitidos no Periodo'
      Columns = 2
      ItemIndex = 0
      Items.Strings = (
        'N'#227'o'
        'Sim')
      TabOrder = 2
    end
    object rgThread: TRadioGroup
      Left = 8
      Top = 25
      Width = 264
      Height = 30
      Columns = 3
      ItemIndex = 0
      Items.Strings = (
        'Thread'
        'Normal'
        'Servi'#231'o')
      TabOrder = 3
    end
    object MemoLog: TMemo
      Left = 477
      Top = 39
      Width = 280
      Height = 41
      TabOrder = 4
    end
    object btnAborte: TButton
      Left = 768
      Top = 43
      Width = 75
      Height = 25
      Caption = 'Aborte'
      TabOrder = 5
      OnClick = btnAborteClick
    end
  end
  object ADODataSet1: TADODataSet
    CursorType = ctStatic
    CommandText = 
      'SELECT     cltponto. noturno, trab, codser, '#13#10'dia1,dia2,dia3,dia' +
      '4,dia5,dia6,dia7,'#13#10'clt1.HORAS as Efetivas1,clt1.FATOR as fator1,' +
      'clt1.X_HORAS as x_horas1,clt1.H_NORMAL as h_normal1,            ' +
      '                           '#13#10'clt2.HORAS as Efetivas2,clt2.FATOR ' +
      'as fator2,clt2.X_HORAS as x_horas2,clt2.H_NORMAL as h_normal2,  ' +
      '                                     '#13#10'clt3.HORAS as Efetivas3,c' +
      'lt3.FATOR as fator3,clt3.X_HORAS as x_horas3,clt3.H_NORMAL as h_' +
      'normal3,                                       '#13#10'clt4.HORAS as E' +
      'fetivas4,clt4.FATOR as fator4,clt4.X_HORAS as x_horas4,clt4.H_NO' +
      'RMAL as h_normal4,                                       '#13#10'clt5.' +
      'HORAS as Efetivas5,clt5.FATOR as fator5,clt5.X_HORAS as x_horas5' +
      ',clt5.H_NORMAL as h_normal5,                                    ' +
      '   '#13#10'clt6.HORAS as Efetivas6,clt6.FATOR as fator6,clt6.X_HORAS a' +
      's x_horas6,clt6.H_NORMAL as h_normal6,                          ' +
      '             '#13#10'clt7.HORAS as Efetivas7,clt7.FATOR as fator7,clt7' +
      '.X_HORAS as x_horas7,clt7.H_NORMAL as h_normal7                 ' +
      '                      '#13#10'FROM     CLTPONTO '#13#10'LEFT JOIN CLTCODIG a' +
      's clt1  '#13#10' ON IIF(DATA = CTOD('#39'04/28/2016'#39'),'#39#39', DIA1) =  clt1.IN' +
      'DCOD '#13#10'LEFT JOIN CLTCODIG as clt2  '#13#10' ON IIF(DATA = CTOD('#39'04/28/' +
      '2016'#39'),'#39#39', DIA2) =  clt2.INDCOD '#13#10'LEFT JOIN CLTCODIG as clt3  '#13#10 +
      ' ON IIF(DATA = CTOD('#39'04/28/2016'#39'),'#39#39', DIA3) =  clt3.INDCOD '#13#10'LEF' +
      'T JOIN CLTCODIG as clt4  '#13#10' ON DIA4 =  clt4.INDCOD '#13#10'LEFT JOIN C' +
      'LTCODIG as clt5  '#13#10' ON DIA5 =  clt5.INDCOD '#13#10'LEFT JOIN CLTCODIG ' +
      'as clt6  '#13#10' ON DIA6 =  clt6.INDCOD '#13#10'LEFT JOIN CLTCODIG as clt7 ' +
      ' '#13#10' ON IIF(DATA = CTOD('#39'05/28/2016'#39'),'#39#39', DIA7) =  clt7.INDCOD '#13#10 +
      'WHERE      (data > ctod('#39'04/28/2016'#39')) and (data < ctod('#39'05/31/2' +
      '016'#39'))'#13#10
    Parameters = <>
    Left = 48
    Top = 56
  end
  object dsDados: TDataSource
    Left = 416
    Top = 48
  end
  object SaveDialog1: TSaveDialog
    Left = 632
    Top = 32
  end
end
