unit fqrGeral;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  QuickRpt, Qrctrls, ExtCtrls, vcl.printers, qrprntr;

type
  TfrmQrGeral = class(TForm)

    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    private
      { Private declarations }
    public
      QuickRep1: TQuickRep;
      QrBand2: TQRBand;
      QRLbEmpresa: TQRLabel;
      QRLabel2: TQRLabel;
      QRSysData1: TQRSysData;
      QRExpr1: TQRExpr;
      QrColuna: TQRChildBand;
      QRStrings: TQRStringsBand;
      QRLbRelatorio: TQRLabel;

      { Public declarations }
  end;

var
  frmQrGeral: TfrmQrGeral;

implementation

{$R *.DFM}

procedure TfrmQrGeral.FormCreate(Sender: TObject);
begin
  QuickRep1 := TQuickRep.CreateNew(self);
  //QuickRep1.QRPrinter := TQrPrinter.Create(QuickRep1);
  //QuickRep1.Parent := self;

  QrBand2 :=  TQRBand.Create(QuickRep1);    //PrinterSettings.

  QRLbEmpresa := TQRLabel.Create(QuickRep1);
  QRLbEmpresa.Parent := QrBand2;
  QRLabel2 := TQRLabel.Create(QuickRep1);
  QrLabel2.Parent := QrBand2;
  QRSysData1 := TQRSysData.Create(QuickRep1);
  QRSysData1.Parent := QrBand2;
  QRExpr1 := TQRExpr.Create(QuickRep1);
  QRExpr1.Parent := QrBand2;

  QrColuna := TQRChildBand.Create(QuickRep1);
  QrColuna.Parent := QuickRep1;

  QRStrings := TQRStringsBand.Create(QuickRep1);
  QRLbRelatorio := TQRLabel.Create(QuickRep1);

  with QuickRep1 do
    begin
      Left := 0;
      Top := 0;
      Width := 794;
      Height := 1123;
      Frame.Color := clBlack;
      Frame.DrawTop := False;
      Frame.DrawBottom := False;
      Frame.DrawLeft := False;
      Frame.DrawRight := False;
      Font.Charset := DEFAULT_CHARSET;
      Font.Color := clWindowText;
      Font.Height := -13;
      Font.Name := 'Arial';
      Font.Style := [];
      Functions.AddFunction('PAGENUMBER', '0');
      Functions.AddFunction('COLUMNNUMBER', '0');
      Functions.AddFunction('REPORTTITLE', 'Novo Relatorio');
      Functions.AddFunction('QRSTRINGS', #39#39);

      // Functions.Add('PAGENUMBER');
      // Functions.Add( 'COLUMNNUMBER');
      // Functions.Add( 'REPORTTITLE');
      // Functions.Add( 'QRSTRINGS');
      // Functions.Datasets.Add(0);
      // Functions.Datasets.Add(0);
      // Functions.Datasets.Add(99);
      // Functions.Datasets.Add(99);

      { Functions.Strings := (
        'PAGENUMBER'
        'COLUMNNUMBER'
        'REPORTTITLE'
        'QRSTRINGS');
        Functions.DATA := (
        '0'
        '0'
        #39#39
        #39#39) }
      Options := [FirstPageHeader, LastPageFooter];
      Page.Columns := 1;
      Page.Orientation := poPortrait; // vcl.printers
      Page.PaperSize := A4; // qrprinter   qrprntr
      Page.BottomMargin := 100;
      Page.Length := 2970;
      Page.Width := 2100;
      Page.LeftMargin := 100;
      Page.RightMargin := 100;
      Page.ColumnSpace := 0;

      { Page.Values := (
        100
        2970
        100
        2100
        100
        100
        0) }
      PrinterSettings.Copies := 1;
      PrinterSettings.Duplex := False;
      PrinterSettings.FirstPage := 0;
      PrinterSettings.LastPage := 0;
      PrinterSettings.OutputBin := Auto;
      PrinterSettings.UseStandardprinter := true;
      // se estiver true dá um erro de excessao (porque?)
      PrintIfEmpty := True;

      SnapToGrid := True;
      Units := MM;
      Zoom := 100;

    end;
  QrBand2.ParentReport := QuickRep1;
  with QrBand2 do
    begin
      Left := 38;
      Top := 38;
      Width := 718;
      Height := 75;

      Frame.Color := clBlack;
      Frame.DrawTop := False;
      Frame.DrawBottom := False;
      Frame.DrawLeft := False;
      Frame.DrawRight := False;
      AlignToBottom := False;
      Color := clWhite;
      ForceNewColumn := False;
      ForceNewPage := False;
      Size.Height := 198.4375;
      Size.Width := 1899.70833333333;
      { Size.Values := (
        198.4375
        1899.70833333333) }
      BandType := rbPageHeader;
    end;

  QRLbEmpresa.ParentReport := QuickRep1;//QrBand2;

 // QRLbEmpresa.
  with QRLbEmpresa do
    begin
      Left := 5;
      Top := 8;
      Width := 138;
      Height := 17;
      Frame.Color := clBlack;
      Frame.DrawTop := False;
      Frame.DrawBottom := False;
      Frame.DrawLeft := False;
      Frame.DrawRight := False;
      Size.Height := 44.9791666666667;
      Size.Left := 13.2291666666667;
      Size.Top := 21.1666666666667;
      Size.Width := 365.125;
      { Size.Values := (
        44.9791666666667
        13.2291666666667
        21.1666666666667
        365.125) }
      Alignment := taLeftJustify;
      AlignToBand := False;
      AutoSize := True;
      AutoStretch := False;
      Caption := 'M.Libanio Agrícola S.A.';
      Color := clWhite;
      Transparent := False;
      WordWrap := True;
      Font.Size := 10;

    end;

  QRLabel2.ParentReport := QuickRep1;//QrBand2;
  with QRLabel2 do
    begin
      Left := 5;
      Top := 26;
      Width := 71;
      Height := 17;
      Frame.Color := clBlack;
      Frame.DrawTop := False;
      Frame.DrawBottom := False;
      Frame.DrawLeft := False;
      Frame.DrawRight := False;
      Size.Height := 44.9791666666667;
      Size.Left := 13.2291666666667;
      Size.Top := 68.7916666666667;
      Size.Width := 187.854166666667;

      { Size.Values := (
        44.9791666666667
        13.2291666666667
        68.7916666666667
        187.854166666667) }
      Alignment := taLeftJustify;
      AlignToBand := False;
      AutoSize := True;
      AutoStretch := False;
      Caption := 'Emitido em:';
      Color := clWhite;
      Transparent := False;
      WordWrap := True;
      Font.Size := 10;
    end;
  QRSysData1.ParentReport := QuickRep1;//QrBand2;
  with QRSysData1 do
    begin
      Left := 81;
      Top := 25;
      Width := 68;
      Height := 17;
      Frame.Color := clBlack;
      Frame.DrawTop := False;
      Frame.DrawBottom := False;
      Frame.DrawLeft := False;
      Frame.DrawRight := False;
      Size.Height := 44.9791666666667;
      Size.Left := 214.3125;
      Size.Top := 66.1458333333333;
      Size.Width := 179.916666666667;

      { Size.Values := (
        44.9791666666667
        214.3125
        66.1458333333333
        179.916666666667) }
      Alignment := taLeftJustify;
      AlignToBand := False;
      AutoSize := True;
      Color := clWhite;
      Data := qrsDateTime;
      Transparent := False;
      Font.Size := 10;
    end;
  QRExpr1.ParentReport := QuickRep1;//QrBand2;
  with QRExpr1 do
    begin
      Left := 537;
      Top := 24;
      Width := 94;
      Height := 17;
      Frame.Color := clBlack;
      Frame.DrawTop := False;
      Frame.DrawBottom := False;
      Frame.DrawLeft := False;
      Frame.DrawRight := False;
      Size.Height := 44.9791666666667;
      Size.Left := 1420.8125;
      Size.Top := 63.5;
      Size.Width := 248.708333333333;

      { Size.Values := (
        44.9791666666667
        1420.8125
        63.5
        248.708333333333) }
      Alignment := taLeftJustify;
      AlignToBand := False;
      AutoSize := True;
      AutoStretch := False;
      Color := clWhite;
      ResetAfterPrint := False;
      Transparent := False;
      WordWrap := True;
      Expression := 'PAGENUMBER';
      Font.Size := 10;
    end;
  QRLbRelatorio.ParentReport :=QuickRep1;// QrBand2;
  with QRLbRelatorio do
    begin
      Left := 256;
      Top := 8;
      Width := 85;
      Height := 17;
      Frame.Color := clBlack;
      Frame.DrawTop := False;
      Frame.DrawBottom := False;
      Frame.DrawLeft := False;
      Frame.DrawRight := False;
      Size.Height := 44.9791666666667;
      Size.Left := 677.333333333333;
      Size.Top := 21.1666666666667;
      Size.Width := 224.895833333333;

      { Size.Values := (
        44.9791666666667
        677.333333333333
        21.1666666666667
        224.895833333333) }
      Alignment := taLeftJustify;
      AlignToBand := False;
      AutoSize := True;
      AutoStretch := False;
      Caption := 'QRLbRelatorio';
      Color := clWhite;
      Transparent := False;
      WordWrap := True;
      Font.Size := 10;
    end;

  QrColuna.ParentReport := QuickRep1;
  with QrColuna do
    begin
      Left := 38;
      Top := 113;
      Width := 718;
      Height := 38;
      Frame.Color := clBlack;
      Frame.DrawTop := False;
      Frame.DrawBottom := False;
      Frame.DrawLeft := False;
      Frame.DrawRight := False;
      AlignToBottom := False;
      Color := clWhite;
      ForceNewColumn := False;
      ForceNewPage := False;
      Size.Height := 100.541666666667;
      Size.Width := 1899.70833333333;
      { Size.Values := (
        100.541666666667
        1899.70833333333) }
      ParentBand := QrBand2;
    end;
  QRStrings.ParentReport := QuickRep1;
  with QRStrings do
    begin
      Left := 38;
      Top := 151;
      Width := 718;
      Height := 22;
      Frame.Color := clBlack;
      Frame.DrawTop := False;
      Frame.DrawBottom := False;
      Frame.DrawLeft := False;
      Frame.DrawRight := False;
      AlignToBottom := False;
      Color := clWhite;
      ForceNewColumn := False;
      ForceNewPage := False;
      Size.Height :=58.2083333333333;
      Size.Width := 1899.70833333333;
      { Size.Values :=
        (58.2083333333333 1899.70833333333) }
      Master := QuickRep1;
      PrintBefore := False;
    end;

  {
    object QuickRep1: TQuickRep
    Left = 0
    Top = 0
    Width = 794
    Height = 1123
    Frame.Color = clBlack
    Frame.DrawTop = False
    Frame.DrawBottom = False
    Frame.DrawLeft = False
    Frame.DrawRight = False
    Font.Charset = DEFAULT_CHARSET
    Font.Color = clWindowText
    Font.Height = -13
    Font.Name = 'Arial'
    Font.Style = []
    Functions.Strings = (
    'PAGENUMBER'
    'COLUMNNUMBER'
    'REPORTTITLE'
    'QRSTRINGS')
    Functions.DATA = (
    '0'
    '0'
    #39#39
    #39#39)
    Options = [FirstPageHeader, LastPageFooter]
    Page.Columns = 1
    Page.Orientation = poPortrait
    Page.PaperSize = A4
    Page.Values = (
    100
    2970
    100
    2100
    100
    100
    0)
    PrinterSettings.Copies = 1
    PrinterSettings.Duplex = False
    PrinterSettings.FirstPage = 0
    PrinterSettings.LastPage = 0
    PrinterSettings.OutputBin = Auto
    PrintIfEmpty = True
    SnapToGrid = True
    Units = MM
    Zoom = 100
    object QrBand2: TQRBand
    Left = 38
    Top = 38
    Width = 718
    Height = 75
    Frame.Color = clBlack
    Frame.DrawTop = False
    Frame.DrawBottom = False
    Frame.DrawLeft = False
    Frame.DrawRight = False
    AlignToBottom = False
    Color = clWhite
    ForceNewColumn = False
    ForceNewPage = False
    Size.Values = (
    198.4375
    1899.70833333333)
    BandType = rbPageHeader
    object QRLbEmpresa: TQRLabel
    Left = 5
    Top = 8
    Width = 138
    Height = 17
    Frame.Color = clBlack
    Frame.DrawTop = False
    Frame.DrawBottom = False
    Frame.DrawLeft = False
    Frame.DrawRight = False
    Size.Values = (
    44.9791666666667
    13.2291666666667
    21.1666666666667
    365.125)
    Alignment = taLeftJustify
    AlignToBand = False
    AutoSize = True
    AutoStretch = False
    Caption = 'M.Libanio Agr�cola S.A.'
    Color = clWhite
    Transparent = False
    WordWrap = True
    FontSize = 10
    end
    object QRLabel2: TQRLabel
    Left = 5
    Top = 26
    Width = 71
    Height = 17
    Frame.Color = clBlack
    Frame.DrawTop = False
    Frame.DrawBottom = False
    Frame.DrawLeft = False
    Frame.DrawRight = False
    Size.Values = (
    44.9791666666667
    13.2291666666667
    68.7916666666667
    187.854166666667)
    Alignment = taLeftJustify
    AlignToBand = False
    AutoSize = True
    AutoStretch = False
    Caption = 'Emitido em:'
    Color = clWhite
    Transparent = False
    WordWrap = True
    FontSize = 10
    end
    object QRSysData1: TQRSysData
    Left = 81
    Top = 25
    Width = 68
    Height = 17
    Frame.Color = clBlack
    Frame.DrawTop = False
    Frame.DrawBottom = False
    Frame.DrawLeft = False
    Frame.DrawRight = False
    Size.Values = (
    44.9791666666667
    214.3125
    66.1458333333333
    179.916666666667)
    Alignment = taLeftJustify
    AlignToBand = False
    AutoSize = True
    Color = clWhite
    Data = qrsDateTime
    Transparent = False
    FontSize = 10
    end
    object QRExpr1: TQRExpr
    Left = 537
    Top = 24
    Width = 94
    Height = 17
    Frame.Color = clBlack
    Frame.DrawTop = False
    Frame.DrawBottom = False
    Frame.DrawLeft = False
    Frame.DrawRight = False
    Size.Values = (
    44.9791666666667
    1420.8125
    63.5
    248.708333333333)
    Alignment = taLeftJustify
    AlignToBand = False
    AutoSize = True
    AutoStretch = False
    Color = clWhite
    ResetAfterPrint = False
    Transparent = False
    WordWrap = True
    Expression = 'PAGENUMBER'
    FontSize = 10
    end
    object QRLbRelatorio: TQRLabel
    Left = 256
    Top = 8
    Width = 85
    Height = 17
    Frame.Color = clBlack
    Frame.DrawTop = False
    Frame.DrawBottom = False
    Frame.DrawLeft = False
    Frame.DrawRight = False
    Size.Values = (
    44.9791666666667
    677.333333333333
    21.1666666666667
    224.895833333333)
    Alignment = taLeftJustify
    AlignToBand = False
    AutoSize = True
    AutoStretch = False
    Caption = 'QRLbRelatorio'
    Color = clWhite
    Transparent = False
    WordWrap = True
    FontSize = 10
    end
    end
    object QrColuna: TQRChildBand
    Left = 38
    Top = 113
    Width = 718
    Height = 38
    Frame.Color = clBlack
    Frame.DrawTop = False
    Frame.DrawBottom = False
    Frame.DrawLeft = False
    Frame.DrawRight = False
    AlignToBottom = False
    Color = clWhite
    ForceNewColumn = False
    ForceNewPage = False
    Size.Values = (
    100.541666666667
    1899.70833333333)
    ParentBand = QrBand2
    end
    object QRStrings: TQRStringsBand
    Left = 38
    Top = 151
    Width = 718
    Height = 22
    Frame.Color = clBlack
    Frame.DrawTop = False
    Frame.DrawBottom = False
    Frame.DrawLeft = False
    Frame.DrawRight = False
    AlignToBottom = False
    Color = clWhite
    ForceNewColumn = False
    ForceNewPage = False
    Size.Values = (
    58.2083333333333
    1899.70833333333)
    Master = QuickRep1
    PrintBefore = False
    end
    end


  }

end;

procedure TfrmQrGeral.FormDestroy(Sender: TObject);
begin
  {QrBand2.Destroy;
  QRLbEmpresa.Destroy;
  QRLabel2.Destroy;
  QRSysData1.Destroy;
  QRExpr1.Destroy;
  QrColuna.Destroy;
  QRStrings.Destroy;
  QRLbRelatorio.Destroy;}
 try
  QuickRep1.Destroy;
 except

 end;

end;

end.
