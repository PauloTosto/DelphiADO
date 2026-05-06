unit fEscolhaBco;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, Mask, grids,
  QRPrntr, QuickRpt, funcoes_conversao,
   printers, NumEdit,  tbPrn, nTableAdo, Vcl.Buttons;
   //funcoes,
   // , funcoesFiltro,  funcoesPesq;
                         //QRPrntr, QuickRpt,
type

  TPassThroughData = record
    nLen: Integer;
    Data: array [0 .. 255] of Byte;

  end;

  TFrmEscolhaBco = class(TForm)
    cbBancos: TComboBox;
    Label1: TLabel;
    Label2: TLabel;
    Button1: TButton;
    Button2: TButton;
    MeDeNumero: TEditNum;
    MeAteNumero: TEditNum;
    PrintDialog1: TPrintDialog;
    sbGraveNumeroCheques: TSpeedButton;
    procedure MeAteNumeroExit(Sender: TObject);
    procedure Button1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure Button3Click(Sender: TObject);
    procedure sbGraveNumeroChequesClick(Sender: TObject);
    private
      { Private declarations }
    public
      sgCheque: TStringGrid;
      par: Boolean;
      { Public declarations }
  end;

  TControleImp = class(TObject)
    imprimiu: char;
    ncontrole: Integer;
  end;

function MMtoPixelX(MM: Real): Longint;
function MMtoPixelY(MM: Real): Longint;
function DataExtendida(tdata: TDate): string;

var
  FrmEscolhaBco: TFrmEscolhaBco;

implementation

uses fqrImpCheq, fimpcheque, UFrmInicio, u_dmadofinan;
{$R *.DFM}

procedure TFrmEscolhaBco.MeAteNumeroExit(Sender: TObject);
begin
  if (MeDeNumero.Text <> '') and (TmaskEdit(Sender).Text <> '') then
    begin
      if (strtoint(trim(MeDeNumero.Text)) >
        strtoint(trim(TmaskEdit(Sender).Text))) then
        begin
          ShowMessage('Numero Origem > Número Destino');
          MeAteNumero.SetFocus;
        end;
    end;
end;

procedure TFrmEscolhaBco.sbGraveNumeroChequesClick(Sender: TObject);
var
  i, j: Integer;
  mselecao: TGridRect;
  bMark: TBytes;
  tipofiltro: Boolean;
  objReg: TRegistroFin;
  inicheque, fimcheque: Longint;
begin

  if trim(FrmEscolhaBco.MeDeNumero.Text) <> '' then
    inicheque := strtoint64(trim(FrmEscolhaBco.MeDeNumero.Text))
  else
    inicheque := 0;

  if trim(FrmEscolhaBco.MeAteNumero.Text) <> '' then
    fimcheque := strtoint64(trim(FrmEscolhaBco.MeAteNumero.Text))
  else
    fimcheque := 0;

  for i := 1 to sgCheque.RowCount - 1 do
    begin
      if par then
        if frac(i / 2) <> 0 then
          continue;

      // if sgCheque[i].Select
      if sgCheque.Objects[1, i] = nil then
        break;
      objReg := TRegistroFin(sgCheque.Objects[1, i]);
      if objReg.Valor = 0 then
        continue;

      if inicheque <> 0 then
        begin
          TRegistroFin(sgCheque.Objects[1, i]).doc :=
            'CH' + inttostr(inicheque);
          if (fimcheque <> 0) and ((inicheque + 1) > fimcheque) then
            begin
              if (mselecao.Top < i) then
                begin
                  if MessageDlg('Limite da Série < Numero de Cheques.Continua?',
                    mtConfirmation, [mbYes, mbNo, mbCancel], 0) <> mrYes then
                    break;
                end;
              fimcheque := 0;
            end;
          Inc(inicheque, 1);

        end;
        objReg.impCheque := '1';

    end;

  dmadoFinan.DesligueConfirma := true;
  mselecao := FrmImpCheque.sgCheque.Selection; // linhas selecionadas
  // with oFiltro.oTable do
  // begin
  bMark := dmadoFinan.oPagar.oTable.GetBookmark;
  for i := 1 to sgCheque.RowCount - 1 do
    begin
      if (mselecao.Top > i) then
        continue;
      if (mselecao.Bottom < i) then
        break;
      if TRegistroFin(sgCheque.Objects[1, i]).impCheque = '1' then
        begin // grave
          for j := 0 to TRegistroFin(sgCheque.Objects[1, i])
            .ListBMark.Count - 1 do
            begin
              if TRegistroFin(sgCheque.Objects[1, i]).ListBMark[j] <> nil then
                begin
                  dmadoFinan.oPagar.oTable.GotoBookmark
                    (TobjetoVariant(TRegistroFin(sgCheque.Objects[1, i])
                    .ListBMark[j]).bookmark);
                  dmadoFinan.oPagar.oTable.Edit;
                  dmadoFinan.oPagar.oTable.FieldByName('DOC').asString :=
                    TRegistroFin(sgCheque.Objects[1, i]).doc;
                  // GraveRegistro(dmadoFinan.oPagar.oTable,dmadofinan.PATH_ESCRITOR,'MOV_FIN');
                  dmadoFinan.oPagar.oTable.Post;

                end;
              TRegistroFin(sgCheque.Objects[1, i]).impCheque := '0';
            end;
        end;
    end;
  if bMark <> nil then
    begin
      dmadoFinan.oPagar.oTable.GotoBookmark(bMark);
    end;
  sgCheque.Refresh;
  dmadoFinan.DesligueConfirma := false;

end;

procedure TFrmEscolhaBco.Button1Click(Sender: TObject);

var
  i, j: Integer;
  tcampo, tlinha: string;
  mselecao: TGridRect;
  inicheque, fimcheque: Longint;
  resp: word;
  objimp: TControleImp;
  left_pixels, top_pixels: double;
  nvezes: Integer;
  // ap : TQRPrinter;
  objReg: TRegistroFin;

begin
{$ifndef QR}
  try
    Application.CreateForm(TfrmQRImpCheq, frmQRImpCheq);
  except
    ShowMessage('Não foi possivel abrir relatorio.Verifique Impressora');
    exit;
  end;
  {
    if Assigned(frmQRImpCheq.QuickRep1.QRPrinter) then
    frmQRImpCheq.QuickRep1.QRPrinter.Preview
    else
    begin
    frmQRImpCheq.QuickRep1.QRPrinter := TQrPrinter.Create(frmQRImpCheq.QuickRep1);
    frmQRImpCheq.QuickRep1.QRPrinter.Preview;
    end;
  }

  resp := mrOk;
  frmQRImpCheq.QRStringsCheque.Items.Clear;

  // mSelecao := sgCheque.Selection;  // linhas selecionadas
  if trim(FrmEscolhaBco.MeDeNumero.Text) <> '' then
    inicheque := strtoint64(trim(FrmEscolhaBco.MeDeNumero.Text))
  else
    inicheque := 0;

  if trim(FrmEscolhaBco.MeAteNumero.Text) <> '' then
    fimcheque := strtoint64(trim(FrmEscolhaBco.MeAteNumero.Text))
  else
    fimcheque := 0;

  for i := 1 to sgCheque.RowCount - 1 do
    begin
      if par then
        if frac(i / 2) <> 0 then
          continue;

      // if sgCheque[i].Select
      if sgCheque.Objects[1, i] = nil then
        break;
      tlinha := '';
      tcampo := '';
      objReg := TRegistroFin(sgCheque.Objects[1, i]);
      if objReg.Valor = 0 then
        continue;

      tcampo := CompleteString(Canvas, floattostrf(objReg.Valor, ffnumber, 12,
        2), 12, false); // SgCheque.Cells[2,i];
      tcampo := trim(tcampo);
      tcampo := '(' + tcampo + ')';
      while (length(tcampo) < 12) do
        tcampo := tcampo + ' ';
      tlinha := tlinha + tcampo;
      tcampo := '';
      tcampo := objReg.forn;
      tcampo := trim(tcampo);
      while (length(tcampo) < 40) do
        tcampo := tcampo + ' ';
      tlinha := tlinha + tcampo;
      tcampo := ValorLiteral(floattostrf(objReg.Valor, ffnumber, 12, 2));
      with posicione(tcampo, 80, 50) as TStringList do
        begin
          for j := 0 to Count - 1 do
            tlinha := tlinha + uppercase(Strings[j]);
        end;
      tcampo := DataExtendida(strtoDate(objReg.Data));
      tlinha := tlinha + tcampo;
      tcampo := '  0 ';
      if inicheque <> 0 then
        begin
          TRegistroFin(sgCheque.Objects[1, i]).doc :=
            'CH' + inttostr(inicheque);
          if (fimcheque <> 0) and ((inicheque + 1) > fimcheque) then
            begin
              if (mselecao.Top < i) then
                begin
                  resp := MessageDlg
                    ('Limite da Série < Numero de Cheques.Continua?',
                    mtConfirmation, [mbYes, mbNo, mbCancel], 0);
                  if resp <> mrYes then
                    break;
                end;
              fimcheque := 0;
            end;
          Inc(inicheque, 1);
          tcampo := inttostr(i);
          while (length(tcampo) < 4) do
            tcampo := tcampo + ' ';
        end;
      tlinha := tlinha + tcampo;
      if trim(tlinha) <> '' then
        begin
          objimp := TControleImp.Create;
          objimp.imprimiu := '0';
          objimp.ncontrole := i;
          frmQRImpCheq.QRStringsCheque.Items.AddObject(tlinha, objimp);
        end;
    end;

  if resp = mrCancel then
    exit;

  frmQRImpCheq.QRExprValor.Expression := 'Copy(QrStringsCheque,1,12)';
  frmQRImpCheq.QRExprtTit.Expression := 'Copy(QrStringsCheque,13,40)';
  frmQRImpCheq.QRExprExt1.Expression := 'Copy(QrStringsCheque,53,80)';
  frmQRImpCheq.QRExprExt2.Expression := 'Copy(QrStringsCheque,133,50)';
  frmQRImpCheq.QRExprLocalDia.Expression := 'Copy(QrStringsCheque,183,2)';
  frmQRImpCheq.QRExprLocalMes.Expression := 'Copy(QrStringsCheque,185,10)';
  frmQRImpCheq.QRExprLocalAno.Expression := 'Copy(QrStringsCheque,195,4)';

  // pixels por MM
  top_pixels := (frmQRImpCheq.QRStringsCheque.Height / 76.25);
  left_pixels := (frmQRImpCheq.QuickRep1.width /
    (frmQRImpCheq.QuickRep1.Page.width -
    frmQRImpCheq.QuickRep1.Page.LeftMargin));

  if cbBancos.ItemIndex = 0 then
    begin // banco do brasil
      with frmQRImpCheq.QRExprValor do
        begin
          left := trunc(133 * left_pixels);
          Top := trunc(7 * top_pixels);
        end;
      with frmQRImpCheq.QRExprExt1 do
        begin
          left := trunc(25 * left_pixels);
          Top := trunc(15 * top_pixels);
        end;
      with frmQRImpCheq.QRExprExt2 do
        begin
          left := trunc(5 * left_pixels);
          Top := trunc((15 + 6) * top_pixels);
        end;
      with frmQRImpCheq.QRExprtTit do
        begin
          left := trunc(5 * left_pixels);
          Top := trunc(29 * top_pixels);
        end;
      with frmQRImpCheq.QRLbLocal do
        begin
          left := trunc(90 * left_pixels);
          Top := trunc(35 * top_pixels);
        end;
      with frmQRImpCheq.QRExprLocalDia do
        begin
          left := trunc(113 * left_pixels);
          Top := trunc(35 * top_pixels);
        end;
      with frmQRImpCheq.QRExprLocalMes do
        begin
          left := trunc(125 * left_pixels);
          Top := trunc(35 * top_pixels);
        end;
      with frmQRImpCheq.QRExprLocalAno do
        begin
          left := trunc(162 * left_pixels);
          Top := trunc(35 * top_pixels);
        end;

    end
  else
    begin
      with frmQRImpCheq.QRExprValor do
        begin
          left := trunc((130) * left_pixels);
          Top := trunc((9 - 9) * top_pixels);
        end;
      with frmQRImpCheq.QRExprExt1 do
        begin
          left := trunc((20) * left_pixels);
          Top := trunc((20 - 9) * top_pixels);
        end;
      with frmQRImpCheq.QRExprExt2 do
        begin
          left := trunc((3) * left_pixels);
          Top := trunc((26 - 9) * top_pixels);
        end;
      with frmQRImpCheq.QRExprtTit do
        begin
          left := trunc((3) * left_pixels);
          Top := trunc((32 - 9) * top_pixels);
        end;
      with frmQRImpCheq.QRLbLocal do
        begin
          left := trunc((75 - 3) * left_pixels);
          Top := trunc((39 - 9) * top_pixels);
        end;
      with frmQRImpCheq.QRExprLocalDia do
        begin
          left := trunc((107 - 3) * left_pixels);
          Top := trunc((39 - 9) * top_pixels);
        end;
      with frmQRImpCheq.QRExprLocalMes do
        begin
          left := trunc((125 - 3) * left_pixels);
          Top := trunc((39 - 9) * top_pixels);
        end;
      with frmQRImpCheq.QRExprLocalAno do
        begin
          left := trunc((162 - 3) * left_pixels);
          Top := trunc((39 - 9) * top_pixels);
        end;

    end;

{$IFDEF MLSA}
  frmQRImpCheq.QRLbLocal.Caption := 'Gandu(Ba),';
{$ENDIF}
  frmQRImpCheq.QuickRep1.Page.Orientation := poPortrait;
  frmQRImpCheq.QuickRep1.Page.Units := MM;
  frmQRImpCheq.QuickRep1.Page.PaperSize := Custom;
  frmQRImpCheq.QuickRep1.Page.BottomMargin := 0;
  frmQRImpCheq.QuickRep1.Page.LeftMargin := 0;
  frmQRImpCheq.QuickRep1.Page.RightMargin := 0;
  frmQRImpCheq.QuickRep1.Page.TopMargin := 0;
  frmQRImpCheq.QuickRep1.Page.length := 76.25;
  frmQRImpCheq.QuickRep1.Page.width := 179;

  frmQRImpCheq.QuickRep1.PrinterSettings.PaperSize := Custom;
  frmQRImpCheq.QuickRep1.PrinterSettings.PrinterIndex := -1;

  frmQRImpCheq.QuickRep1.Preview;

  for i := 0 to (frmQRImpCheq.QRStringsCheque.Items.Count - 1) do
    if TControleImp(frmQRImpCheq.QRStringsCheque.Items.Objects[i]).imprimiu = '1'
    then
      begin
        j := TControleImp(frmQRImpCheq.QRStringsCheque.Items.Objects[i])
          .ncontrole; // nnumero da impressa
        TRegistroFin(sgCheque.Objects[1, j]).impCheque := '1';
      end;

  frmQRImpCheq.Destroy;
  {$endif}
end;

procedure TFrmEscolhaBco.Button3Click(Sender: TObject);
var
  linha, coluna, tamanho: Integer;
  oprint: TPrinter;
  i, j: Integer;
  tcampo, tlinha: string;
  mselecao: TGridRect;
  inicheque, fimcheque: Longint;
  resp: word;
  objimp: TControleImp;
  left_pixels, top_pixels: double;
  nvezes: Integer;
  // ap : TQRPrinter;
  objReg: TRegistroFin;
  contcheques: Integer;
  espaco: Integer;
  local: string;
  // opreview : TPrintPreview;
  alturaform, larguraform: Integer;

  buffer1: array [0 .. 250] of char;
  buffer2: array [0 .. 250] of char;
  buffer3: array [0 .. 250] of char;
  ADevice, ADriver, APort: pchar;
  hDm: THandle;
  dm: DEVMODE; // For help, click on DEVMODE and press F1
  Pdm: ^DEVMODE;
  s: string;
  numero: dword;

  passadireto: TPassThroughData;
  PTBlock: TPassThroughData;
  papel: TtbprnPaper;
  PageSize, OffSetUL: TPoint;
  incremente: integer;
begin

  {}
    if (PrintDialog1.Execute()) then
    begin

      local := 'Gandu - Ba,';

      papel.Size := 256;
      papel.width :=  1800;
      papel.Height :=  1530;
      papel := tbPrnSetPaperSize(papel);

       Escape(Printer.Handle, GETPRINTINGOFFSET, 0, nil, @OffSetUL);
     //  ShowMessage('offest: y ' + inttostr(offSetUL.y) );

    // ShowMessage('width:' + inttostr(papel.Width) + ' Height:'+ inttostr(papel.Height) );
      Printer.BeginDoc;
      Printer.Canvas.Pen.width := 5;
      Printer.Canvas.Font.Name := 'Arial';
      Printer.Canvas.Font.Size := 10;
      // Tamanho := Printer.Canvas.TextWidth('a');


    { ShowMessage('PageWidth:' + inttostr(Printer.PageWidth) );
     ShowMessage('HORZSIZE:' + inttostr(GetDeviceCaps(Printer.Handle, HORZSIZE)) );

     ShowMessage('PageHeight:' + inttostr(Printer.PageHeight) );
     ShowMessage('VERTSIZE:' + inttostr(GetDeviceCaps(Printer.Handle, VERTSIZE)) );


     Escape(Printer.Handle, GETPRINTINGOFFSET, 0, nil, @OffSetUL);
     Escape(Printer.Handle, GETPHYSPAGESIZE, 0, nil, @PageSize);

      x := offSetUL.X;
     ShowMessage('offest: x ' + inttostr(x) );
       x := offSetUL.y;
     ShowMessage('offest: y ' + inttostr(x) );

      ShowMessage('PageSize x' + inttostr(PageSize.X) );
      ShowMessage('PageSize y' + inttostr(PageSize.y) );
     }
      if trim(FrmEscolhaBco.MeDeNumero.Text) <> '' then
        inicheque := strtoint64(trim(FrmEscolhaBco.MeDeNumero.Text))
      else
        inicheque := 0;

      if trim(FrmEscolhaBco.MeAteNumero.Text) <> '' then
        fimcheque := strtoint64(trim(FrmEscolhaBco.MeAteNumero.Text))
      else
        fimcheque := 0;

      contcheques := 0;
     // ShowMessage('MMtoPixelY(76.5):' + inttostr(MMtoPixelY(76.5)) );
       // 2.53594 ponto por milimetro
       // ou 64,41 pontos por polegada
       // se 120X72dpi  na vertical -> 72 pontos por polegada ou para 2.8346 para cada milimetro
      incremente := RouND(OffSetUL.Y/2);
      espaco :=   MMtoPixelY(76.5) + incremente; // trunc(papel.Height div 2)+1;
          //  MMtoPixelY(76.5) +  MMtoPixelY(13.5); ;// + MMtoPixelY(5); //+12+  20;
        //  (2.8346 * 76.5 ) + (2.8346 * 0.5 );
      // espaco := espaco +  MMtoPixelY(5);

      mselecao := sgCheque.Selection; // linhas selecionadas

      for i := 1 to sgCheque.RowCount - 1 do
        begin

          if (mselecao.Top > i) then
            continue;
          if (mselecao.Bottom < i) then
            break;

          if par then
            if frac(i / 2) <> 0 then
              continue;

          if sgCheque.Objects[1, i] = nil then
            break;
          tlinha := '';
          tcampo := '';
          objReg := TRegistroFin(sgCheque.Objects[1, i]);
          if objReg.Valor = 0 then
            continue;

          tcampo := CompleteString(Canvas, floattostrf(objReg.Valor, ffnumber,
            12, 2), 12, false); // SgCheque.Cells[2,i];
          tcampo := trim(tcampo);
          tcampo := 'R$ ' + tcampo; // '('+tcampo+')';
          if (contcheques = 0)  then
          begin
            incremente := 0;
            linha := MMtoPixelY(7) + (espaco * contcheques); // 10 - 4
          end
          else
          begin
              incremente := RouND(OffSetUL.Y/2);
              linha := MMtoPixelY(6) + (espaco * contcheques) + incremente;
          end;

          coluna := MMtoPixelX(130 + 2);

          Printer.Canvas.TextOut(coluna, linha, tcampo);

          tcampo := ValorLiteral(floattostrf(objReg.Valor, ffnumber, 12, 2));
          tcampo := uppercase(tcampo);
          //
          with posicione(tcampo, 70, 40) as TStringList do
            begin
              for j := 0 to Count - 1 do
                begin
                  if (j = 0) then
                    begin // primeira linha valorliteral..
                      linha := MMtoPixelY(13) + (espaco * contcheques) + incremente ;   // 16
                      coluna := MMtoPixelX(25 - 5);

                    end
                  else
                    begin // segunda linha valorliteral..
                      linha := MMtoPixelY(19) + (espaco * contcheques)  + incremente; //22
                      coluna := MMtoPixelX(5 - 5);
                    end;
                  tcampo := Strings[j];
                  Printer.Canvas.TextOut(coluna, linha, tcampo);
                end;
            end;
          tcampo := objReg.forn;
          tcampo := trim(tcampo);
          linha := MMtoPixelY(25) + (espaco * contcheques)  + incremente; // 28
          coluna := MMtoPixelX(7 - 4);
          Printer.Canvas.TextOut(coluna, linha, tcampo);

          tcampo := DataExtendida(strtoDate(objReg.Data));

          linha := MMtoPixelY(32) + (espaco * contcheques)  + incremente; // 35
          coluna := MMtoPixelX(75 - 5);
          Printer.Canvas.TextOut(coluna, linha, local);

          tcampo := DataExtendida(strtoDate(objReg.Data));

          linha := MMtoPixelY(32) + (espaco * contcheques)  + incremente; // 35
          coluna := MMtoPixelX(107 - 5);
          Printer.Canvas.TextOut(coluna, linha, Copy(tcampo, 1, 2));

          linha := MMtoPixelY(32) + (espaco * contcheques)  + incremente; // 35
          coluna := MMtoPixelX(125 - 5);
          Printer.Canvas.TextOut(coluna, linha, Copy(tcampo, 3, 10));

          linha := MMtoPixelY(32) + (espaco * contcheques)  + incremente; // 35
          coluna := MMtoPixelX(162 - 8);
          Printer.Canvas.TextOut(coluna, linha, Copy(tcampo, 13, 4));

          tcampo := '  0 ';
          if inicheque <> 0 then
            begin
              TRegistroFin(sgCheque.Objects[1, i]).doc :=
                'CH' + inttostr(inicheque);
              if (fimcheque <> 0) and ((inicheque + 1) > fimcheque) then
                begin
                  if (mselecao.Top < i) then
                    begin
                      resp := MessageDlg
                        ('Limite da Série < Numero de Cheques.Continua?',
                        mtConfirmation, [mbYes, mbNo, mbCancel], 0);
                      if resp <> mrYes then
                        break;
                    end;
                  fimcheque := 0;
                end;
              Inc(inicheque, 1);
              tcampo := inttostr(i);
              while (length(tcampo) < 4) do
                tcampo := tcampo + ' ';
            end;
          // tlinha := tlinha + tcampo;
          { if trim(tlinha) <> '' then
            begin
            objimp := TControleImp.Create;
            objimp.imprimiu := '0';
            objimp.ncontrole := i;
            //  frmQRImpCheq.QRStringsCheque.Items.AddObject(tlinha,objImp);
            end; }
          objReg.impCheque := '1';
          contcheques := contcheques + 1;
          if (contcheques > 1) then
            begin
              Printer.NewPage;
              contcheques := 0;
            end;

        end;
      Printer.EndDoc;
    end;
end;

function MMtoPixelX(MM: Real): Longint;
var
  mmPointX: Real;
  PageSize, OffSetUL: TPoint;
begin

  mmPointX := Printer.PageWidth / GetDeviceCaps(Printer.Handle, HORZSIZE);
  Escape(Printer.Handle, GETPRINTINGOFFSET, 0, nil, @OffSetUL);
  Escape(Printer.Handle, GETPHYSPAGESIZE, 0, nil, @PageSize);

 // result :=   round(4.7244 * MM);
   if MM > 0 then
      result := round((MM * mmPointX) - OffSetUL.X)
    else
      result := round(MM * mmPointX);
end;

function MMtoPixelY(MM: Real): Longint;
var
  mmPointY: Real;
  PageSize, OffSetUL: TPoint;
begin

  mmPointY := Printer.PageHeight / GetDeviceCaps(Printer.Handle, VERTSIZE);
  Escape(Printer.Handle, GETPRINTINGOFFSET, 0, nil, @OffSetUL);
  Escape(Printer.Handle, GETPHYSPAGESIZE, 0, nil, @PageSize);

 // result :=   round(2.8346 * MM);
  if MM > 0 then
    result := round((MM * mmPointY) - OffSetUL.Y)
   else
    result := round(MM * mmPointY);
end;



{procedure TFrmEscolhaBco.Button3Click(Sender: TObject);
var
  linha, coluna, tamanho: Integer;
  oprint: TPrinter;
  i, j: Integer;
  tcampo, tlinha: string;
  mselecao: TGridRect;
  inicheque, fimcheque: Longint;
  resp: word;
  objimp: TControleImp;
  left_pixels, top_pixels: double;
  nvezes: Integer;
  // ap : TQRPrinter;
  objReg: TRegistroFin;
  contcheques: Integer;
  espaco: Integer;
  local: string;
  // opreview : TPrintPreview;
  alturaform, larguraform: Integer;

  buffer1: array [0 .. 250] of char;
  buffer2: array [0 .. 250] of char;
  buffer3: array [0 .. 250] of char;
  ADevice, ADriver, APort: pchar;
  hDm: THandle;
  dm: DEVMODE; // For help, click on DEVMODE and press F1
  Pdm: ^DEVMODE;
  s: string;
  numero: dword;

  passadireto: TPassThroughData;
  PTBlock: TPassThroughData;
  papel: TtbprnPaper;
begin

  if (PrintDialog1.Execute()) then
    begin

      local := 'Gandu - Ba,';

      papel.Size := 256;
      papel.width := 1800;
      papel.Height := 1530;
      papel := tbPrnSetPaperSize(papel);

      Printer.BeginDoc;
      Printer.Canvas.Pen.width := 5;
      Printer.Canvas.Font.Name := 'Arial';
      Printer.Canvas.Font.Size := 10;
      // Tamanho := Printer.Canvas.TextWidth('a');
      if trim(FrmEscolhaBco.MeDeNumero.Text) <> '' then
        inicheque := strtoint64(trim(FrmEscolhaBco.MeDeNumero.Text))
      else
        inicheque := 0;

      if trim(FrmEscolhaBco.MeAteNumero.Text) <> '' then
        fimcheque := strtoint64(trim(FrmEscolhaBco.MeAteNumero.Text))
      else
        fimcheque := 0;

      contcheques := 0;

      espaco := MMtoPixelY(76.5) + 12 + 20;

      mselecao := sgCheque.Selection; // linhas selecionadas

      for i := 1 to sgCheque.RowCount - 1 do
        begin

          if (mselecao.Top > i) then
            continue;
          if (mselecao.Bottom < i) then
            break;

          if par then
            if frac(i / 2) <> 0 then
              continue;

          if sgCheque.Objects[1, i] = nil then
            break;
          tlinha := '';
          tcampo := '';
          objReg := TRegistroFin(sgCheque.Objects[1, i]);
          if objReg.Valor = 0 then
            continue;

          tcampo := CompleteString(Canvas, floattostrf(objReg.Valor, ffnumber,
            12, 2), 12, false); // SgCheque.Cells[2,i];
          tcampo := trim(tcampo);
          tcampo := 'R$ ' + tcampo; // '('+tcampo+')';
          if (contcheques = 0)  then
          begin
            linha := MMtoPixelY(8) + (espaco * contcheques); // 10 - 4
          end
          else
          begin
              linha := MMtoPixelY(6) + (espaco * contcheques);
          end;

          coluna := MMtoPixelX(130 + 2);

          Printer.Canvas.TextOut(coluna, linha, tcampo);

          tcampo := ValorLiteral(floattostrf(objReg.Valor, ffnumber, 12, 2));
          tcampo := uppercase(tcampo);
          //
          with posicione(tcampo, 70, 40) as TStringList do
            begin
              for j := 0 to Count - 1 do
                begin
                  if (j = 0) then
                    begin // primeira linha valorliteral..
                      linha := MMtoPixelY(14) + (espaco * contcheques);;   // 16
                      coluna := MMtoPixelX(25 - 5);

                    end
                  else
                    begin // segunda linha valorliteral..
                      linha := MMtoPixelY(20) + (espaco * contcheques); //22
                      coluna := MMtoPixelX(5 - 5);
                    end;
                  tcampo := Strings[j];
                  Printer.Canvas.TextOut(coluna, linha, tcampo);
                end;
            end;
          tcampo := objReg.forn;
          tcampo := trim(tcampo);
          linha := MMtoPixelY(26) + (espaco * contcheques); // 28
          coluna := MMtoPixelX(7 - 4);
          Printer.Canvas.TextOut(coluna, linha, tcampo);

          tcampo := DataExtendida(strtoDate(objReg.Data));

          linha := MMtoPixelY(33) + (espaco * contcheques); // 35
          coluna := MMtoPixelX(75 - 5);
          Printer.Canvas.TextOut(coluna, linha, local);

          tcampo := DataExtendida(strtoDate(objReg.Data));

          linha := MMtoPixelY(33) + (espaco * contcheques); // 35
          coluna := MMtoPixelX(107 - 5);
          Printer.Canvas.TextOut(coluna, linha, Copy(tcampo, 1, 2));

          linha := MMtoPixelY(33) + (espaco * contcheques); // 35
          coluna := MMtoPixelX(125 - 5);
          Printer.Canvas.TextOut(coluna, linha, Copy(tcampo, 3, 10));

          linha := MMtoPixelY(33) + (espaco * contcheques); // 35
          coluna := MMtoPixelX(162 - 8);
          Printer.Canvas.TextOut(coluna, linha, Copy(tcampo, 13, 4));

          tcampo := '  0 ';
          if inicheque <> 0 then
            begin
              TRegistroFin(sgCheque.Objects[1, i]).doc :=
                'CH' + inttostr(inicheque);
              if (fimcheque <> 0) and ((inicheque + 1) > fimcheque) then
                begin
                  if (mselecao.Top < i) then
                    begin
                      resp := MessageDlg
                        ('Limite da Série < Numero de Cheques.Continua?',
                        mtConfirmation, [mbYes, mbNo, mbCancel], 0);
                      if resp <> mrYes then
                        break;
                    end;
                  fimcheque := 0;
                end;
              Inc(inicheque, 1);
              tcampo := inttostr(i);
              while (length(tcampo) < 4) do
                tcampo := tcampo + ' ';
            end;
          // tlinha := tlinha + tcampo;
          objReg.impCheque := '1';
          contcheques := contcheques + 1;
          if (contcheques > 1) then
            begin
              Printer.NewPage;
              contcheques := 0;
            end;

        end;
      Printer.EndDoc;
    end;
end;
 }


procedure TFrmEscolhaBco.FormCreate(Sender: TObject);
begin

  cbBancos.ItemIndex := 0;
  par := false;

end;

function DataExtendida(tdata: TDate): string;
const
  meses: array [1 .. 12] of pchar = ('Janeiro   ', 'Fevereiro ', 'Março     ',
    'Abril     ', 'Maio      ', 'Junho     ', 'Julho     ', 'Agosto    ',
    'Setembro  ', 'Outubro   ', 'Novembro  ', 'Dezembro  ');
var
  tdia: string;
  Ano, Mes, Dia: word;

begin
  DecodeDate(tdata, Ano, Mes, Dia);
  // meses :=
  tdia := inttostr(Integer(Dia));
  if length(tdia) = 1 then
    tdia := ' ' + inttostr(Integer(Dia));
  result := tdia + meses[Integer(Mes)] + inttostr(Integer(Ano));
end;

procedure TFrmEscolhaBco.FormDestroy(Sender: TObject);
begin
  // frmQRImpCheq.Destroy;
end;


function tbPrnSetPaperSize(const Paper: TtbprnPaper): TtbprnPaper;
var
  s: string;
  HDevMode: THandle;
  DEVMODE: PDeviceMode;
  Device, Driver, Port: pchar;
begin
  { Bug VCL - A Impressora selecionada às vezes falha. Com
    esta instrução funciona adequadamente. }
  s := Printer.printers[Printer.PrinterIndex];

  { Aloca memória para as variáveis PChar }
  GetMem(Device, 255);
  GetMem(Driver, 255);
  GetMem(Port, 255);
  try
    { Obtém dados da impressora atual }
    Printer.GetPrinter(Device, Driver, Port, HDevMode);

    { Aloca ponteiro }
    DEVMODE := GlobalLock(HDevMode);
    try
      if DEVMODE <> nil then
        begin
          with DEVMODE^ do
            begin

              { Salva tamanho atual }
              result.Size := dmPaperSize;
              result.width := dmPaperWidth;
              result.Height := dmPaperLength;

              { Define o novo tamanho }
              dmPaperSize := Paper.Size;
              dmFields := dmFields or DM_PAPERSIZE;

              { Se for tamanho personalizado... }
              if Paper.Size = DMPAPER_USER then
                begin

                  { Define altura }
                  dmPaperLength := Paper.Height;
                  dmFields := dmFields or DM_PAPERLENGTH;

                  { Define largura }
                  dmPaperWidth := Paper.width;
                  dmFields := dmFields or DM_PAPERWIDTH;
                end;
            end;

          { Aplica as modificações }
          Printer.SetPrinter(Device, Driver, Port, HDevMode);
        end
      else
        raise Exception.Create('Erro ao definir tamanho de papel.');
    finally
      { Desaloca ponteiro }
      GlobalUnlock(HDevMode)
    end;
  finally
    { Desaloca a memória das variáveis PChar }
    FreeMem(Device, 255);
    FreeMem(Driver, 255);
    FreeMem(Port, 255);
  end;
end;

end.


