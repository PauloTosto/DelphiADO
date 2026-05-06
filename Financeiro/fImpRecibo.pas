unit fImpRecibo;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, Grids,  DB, ADODB, ntableado,funcoes_server,funcoes_conversao; //funcoes,

type
  TfrmImpRecibo = class(TForm)
    Button1: TButton;
    Button2: TButton;
    CbTipo: TComboBox;
    ADOPesqMovFin: TADODataSet;
    procedure Button1Click(Sender: TObject);
    procedure Button2Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
  private
    { Private declarations }

    function PosicioneLinhas(tvalor,tcampo:string;tam1,tam2:integer;tempresa,tcheque,tbco:string):TStrings;
{$ifndef QR}
    procedure QRSubDetalheNeedData(Sender: TObject;
      var MoreData: Boolean);
    procedure OutroDetalheNeedData(Sender: TObject;
    var MoreData: Boolean);
{$endif}
  public
    Tiporecibo : cardinal;
    SgRecibo : TStringGrid;
    { Public declarations }
  end;
  TObjProvisoes = class(TObject)
    Conta   : string;
    Hist    : string;
    valor   : double;
  end;

function AlinheDireita(tcampo:string; tam :integer):string;
function AlinheEsquerda(tcampo:string; tam :integer):string;

const

DATA_st = 1;
VALOR_st = 2;
TITULAR_st = 3; // FORN
DOC_st = 4;
HIST_st = 5;

const
  TP_RECTERC = 3;


var
  frmImpRecibo: TfrmImpRecibo;


implementation
{$ifndef QR}
uses fqr2 ,fqr4,  fImpCheque, U_dmadoFinan;//, DmTrabalho;
{$else}
uses U_dmadoFinan;
{$endif}

{$R *.DFM}

procedure TfrmImpRecibo.Button1Click(Sender: TObject);

function DataExtendida(tdata:TDate):string;
const meses : array[1..12] of PChar = ('Janeiro   ','Fevereiro ',
             'Março     ','Abril     ',
             'Maio      ','Junho     ','Julho     ','Agosto    ',
             'Setembro  ','Outubro   ','Novembro  ','Dezembro  ');
var
tdia : string;
Ano,Mes,Dia: word;

begin
 DecodeDate(tdata,Ano,Mes,Dia);

 tdia := inttostr(integer(dia));
 if length(tdia) = 1 then
     tdia := ' '+inttostr(integer(dia));
 result := tdia + ' de '+ meses[integer(mes)]+ ' de '+
             inttostr(integer(Ano));
end;
function MesAno(tdata:TDate):string;
const meses : array[1..12] of PChar = ('Janeiro   ','Fevereiro ',
             'Março     ','Abril     ',
             'Maio      ','Junho     ','Julho     ','Agosto    ',
             'Setembro  ','Outubro   ','Novembro  ','Dezembro  ');
var
tdia : string;
Ano,Mes,Dia: word;

begin
 DecodeDate(tdata,Ano,Mes,Dia);

 tdia := inttostr(integer(dia));
 result :=trim(meses[integer(mes)])+ ' de '+
             inttostr(integer(Ano));
end;


var
i,j : integer;
tcampo, tlinha, tempresa, tbco : string;
mselecao : TGridRect;
inicheque, fimcheque : longint;
resp : word;
objReg : TRegistroFin;
objRel : TRegRelatorio;
//aReport : TQuickRep;
begin

tempresa := NomedaEMpresa('');
if tempresa = '' then
   tempresa := 'Djalma Lisboa da Silva'
else
  tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';

{$ifndef MLSA}
  tempresa := 'Fazendas Reunidas Vale do Juliana';
{$endif}


tbco :='';

resp := mrOk;

{$ifndef QR}
if tipoRecibo = 1 then
   FrmQr2.QRStringsRec.Items.Clear
else
   FrmQr4.QRStringsRec.Items.Clear;

mSelecao := sgRecibo.Selection;  // linhas selecionadas

for i := 1 to sgRecibo.RowCount - 1 do
begin
    if (mSelecao.Top > i) then  continue;
    if (mSelecao.Bottom < i) then break;
    if (TRegistroFin(SgRecibo.Objects[1,i]).data = '') then  break;

    tlinha := '';
    tcampo := '';
    objReg := TRegistroFin(sgRecibo.Objects[1,i]);
    if tipoRecibo = 1 then
    begin

      with objReg do
      begin
        tcampo := floattostrf(objReg.Valor,ffnumber,12,2); //SgCheque.Cells[2,i];
        tbco := NomedoBanco(ctafinan);
        with posicioneLinhas('('+trim(tcampo)+')',ValorLiteral(tcampo),50,110,tempresa,doc,tbco) as TStringList do
        for j := 0 to count - 1  do
             tlinha := tlinha + Strings[j];// uppercase();
        tlinha := tlinha + AlinheDireita(DataExtendida(strtodate(data)),50);
        tlinha := tlinha + AlinheDireita(FORN,50);
      end;
      tlinha := tlinha + tcampo;
      if trim(tlinha) <> '' then
      begin
         FrmQr2.QRStringsRec.Items.AddObject(tlinha,objReg);
      end;
    end
    else
    begin   // impress~ao do recibo de trabalhador rural
      // construcao do string principal
      if objReg.ListBMark.Count < 1 then continue;

      objRel := TRegRelatorio(objReg.ListBMark[0]);
      with objRel do
      begin
        // endereco
        tlinha := '';
        tlinha := AlinheDireita('Rodovia Juliana - Final s/n',50) ; // 1,50
        // cpf
        tlinha := tlinha + AlinheDireita('96.788.856/0001-42',20); //51,20
        // codigo
        tlinha  := tlinha + AlinheDireita(Cod,6)+ AlinheDireita(Nome,45) +  //71,83
                   AlinheDireita(CBO,12) + alinheEsquerda(MesAno(Data),20);
            // categoria
        tlinha := tlinha + AlinheDireita(Categoria,20);  // 164,20

        // valores finais

        // total vencimento e desconto
        tcampo := floattostrf((salario+VLR_HXA+VLR_HXN+SALFAM),ffnumber,12,2); // 174,12
        tlinha := tlinha + AlinheEsquerda(tcampo,12) ;

        tcampo := floattostrf((INSS+ADIANT),ffnumber,12,2); // 186,12
        tlinha := tlinha + AlinheEsquerda(tcampo,12);

        // diferenca  col : 56
        tcampo := floattostrf((salario+VLR_HXA+VLR_HXN+SALFAM)-(INSS+ADIANT),ffnumber,12,2);
        tlinha := tlinha + AlinheEsquerda(tcampo,12);   // 298,12
        //

        // total salariobase , tsalcont ncimento e desconto
        tcampo := floattostrf((salbase),ffnumber,10,2);
        tlinha := tlinha + AlinheEsquerda(tcampo,10) ;
        tcampo := floattostrf((salario+VLR_HXA+VLR_HXN),ffnumber,10,2);
        tlinha := tlinha + AlinheEsquerda(tcampo,10) + '  ';
        tcampo := floattostrf((salario+VLR_HXA+VLR_HXN),ffnumber,10,2);
         tlinha := tlinha + AlinheEsquerda(tcampo,10) + '  ';
        tcampo := floattostrf((FGTS),ffnumber,10,2);
        tlinha := tlinha + AlinheEsquerda(tcampo,10);     //210,44

        if trim(tlinha) <> '' then
           FrmQr4.QRStringsRec.Items.AddObject(tlinha,objRel);
      end;
    end;
end;
if tipoRecibo = 1 then
begin
   frmQR2.QRExprLin1.Expression := 'cOPY(QRStringsRec,1,110)';
   frmQR2.QRExprLin2.Expression := 'COPY(QRStringsRec,111,110)';
   frmQR2.QrSubDetalhe.OnNeedData := QRSubDetalheNeedData;

   frmQr2.QRLbEmpresa.Caption := tempresa;

   frmQR2.QRExpr1.Left := frmQR2.QRExprLin1.Left;
   frmQR2.QRExpr2.Left := frmQR2.QRExpr1.Left + (45 * 7) + 6;
   frmQR2.QRExpr3.Left := frmQR2.QRExpr2.Left + (25 * 7) + 6;
   frmQR2.QRExpr4.Left := frmQR2.QRExpr3.Left + (12 * 7) + 18;

   FrmQr2.QuickRep1.Preview;
end
else
begin
   frmQR4.QRExprLin1.Expression := 'Copy(QRStringsRec,1,50)';
   frmQR4.QRExprLin2.Expression := 'COPY(QRStringsRec,51,20)';
   frmQR4.QRExprLin3.Expression := 'COPY(QRStringsRec,71,83)';
   frmQR4.QRExprLin4.Expression := 'COPY(QRStringsRec,1564,20)';

   frmQR4.QRExprLin5.Expression := 'COPY(QRStringsRec,174,12)';
   frmQR4.QRExprLin6.Expression := 'COPY(QRStringsRec,186,12)';
   frmQR4.QRExprLin7.Expression := 'COPY(QRStringsRec,198,12)';
   frmQR4.QRExprLin8.Expression := 'COPY(QRStringsRec,210,44)';



   frmQR4.QrSubDetalhe.OnNeedData := OutroDetalheNeedData;

   frmQr4.QRLbEmpresa.Caption := tempresa;

   frmQR4.QRExpr1.Left := frmQR4.QRExprLin1.Left + 30;
   frmQR4.QRExpr2.Left := frmQR4.QRExpr1.Left + (33 * 7) + 6;
   frmQR4.QRExpr3.Left := frmQR4.QRExpr2.Left + (7 * 7) + 6;
   frmQR4.QRExpr4.Left := frmQR4.QRExpr3.Left + (14 * 7) + 6;

   frmQR4.QRExpr1.Expression := 'Copy(QRStringsBand1,1,33)';
   frmQR4.QRExpr2.Expression := 'COPY(QRStringsBand1,34,7)';
   frmQR4.QRExpr3.Expression := 'COPY(QRStringsBand1,41,14)';
   frmQR4.QRExpr4.Expression := 'COPY(QRStringsBand1,55,14)';

   frmQR4.QRExprLin5.Left       :=  frmQR4.QRExpr3.Left + 6; // alinhm
   frmQR4.QRExprLin6.left       := frmQR4.QRExpr4.Left + 6;
   frmQR4.QRExprLin7.left       := frmQR4.QRExpr4.Left + (13 * 6) ;
   frmQR4.QRExprLin8.left       := frmQR4.QRExpr1.Left - 30;




 //  frmQR4.QRExpr4.Visible := false;




   FrmQr4.QuickRep1.Preview;



end;
{$endif}

end;

{$ifndef QR}
procedure TfrmImpRecibo.QRSubDetalheNeedData(Sender: TObject;
  var MoreData: Boolean);

var
bMark : TBookMark;
tipofiltro , tretProv: boolean;
j : integer;
 ListProv : TList;
 List : TList;
 tlinha : string;
objReg : TRegistroFin;
begin
ListProv := nil;
if MoreData = false then exit;
  frmQr2.QRStringsBand1.Items.Clear;
  with frmQr2 do
  begin
    if QRStringsRec.Index = -1 then exit;
    QRLbLocalData.Caption := 'Igrapiúna(Ba),';
   {$IFDEF MLSA}
      QRLbLocalData.Caption := 'Gandu(Ba),';
   {$ENDIF}

    objreg := TRegistroFin(QRStringsRec.Items.Objects[QRStringsRec.Index]);
    QRLBLocalData.Caption := QRLBLocalData.Caption  +  objreg.Data;
    QRLBnOME.Caption := objReg.Forn;
  end;

  tretProv := false;
  with frmimpCheque.ofiltro.oTable do
  begin
    bMark := GetBookMark;
    List := TRegistroFin(frmQr2.QRStringsRec.Items.Objects[frmQr2.QRStringsRec.Index]).ListBMark;
    if List.Count <> -1 then
    begin
      tlinha :=AlinheDireita('Histórico',45);
      tlinha := tlinha + AlinheDireita('Lanc.Contábil',25);;
      tlinha := tlinha + AlinheEsquerda('Vlr.Lanc.',12);
      tlinha := tlinha + AlinheDireita('Doc.Fiscal',12);
      frmQr2.QRStringsBand1.Items.Add(tlinha);
    end;
    for j := 0 to List.Count - 1 do
      if List[j] <> nil then
       begin

         GotoBookMark(TobjetoVariant(List[j]).bookmark);

       { tretProv := TemProvisao(frmimpCheque.oFiltro.oTable);
         if tretProv then
        begin
            ListProv := PegListaProv(frmimpCheque.oFiltro.oTable);
         end;
       }
        frmQr2.QRStringsBand1.Items.Add(AlinheDireita(FieldbyName('HIST').asString,45) +
          AlinheDireita(FieldbyName('DEBITO').asString,25) +
          AlinheEsquerda(floattostrf(FieldbyName('VALOR').asFloat,ffnumber,12,2),12)
        + AlinheDireita(FieldbyName('DOC_FISC').asString,12));
       end;
    if (tRetProv = true) and (ListProv <> nil) and (ListProv.Count> 0) then
    begin
      tlinha :=AlinheDireita('',45);
      tlinha := tlinha + AlinheDireita('',25);;
      tlinha := tlinha + AlinheEsquerda('',12);
      tlinha := tlinha + AlinheDireita('',12);
      frmQr2.QRStringsBand1.Items.Add(tlinha);

      tlinha :=AlinheDireita('',45);
      tlinha := tlinha + AlinheDireita('PROVISOES',25);;
      tlinha := tlinha + AlinheEsquerda('',12);
      tlinha := tlinha + AlinheDireita('',12);
      frmQr2.QRStringsBand1.Items.Add(tlinha);
      for j := 0 to ListProv.Count - 1 do
      begin
          tlinha :=AlinheDireita('',45);
          tlinha := tlinha + AlinheDireita(TObjProvisoes(ListProv[j]).Conta,25);
          tlinha := tlinha + AlinheEsquerda(floattostrf(TObjProvisoes(ListProv[j]).Valor,ffnumber,12,2),12);
          tlinha := tlinha + AlinheDireita('',12);
          frmQr2.QRStringsBand1.Items.Add(tlinha);
      end;

    end;
    while  frmQr2.QRStringsBand1.Items.Count < 8 do
        frmQr2.QRStringsBand1.Items.Add('');
  end;

end;




procedure TfrmImpRecibo.OutroDetalheNeedData(Sender: TObject;
  var MoreData: Boolean);
var


j : integer;


objRel : TRegRelatorio;

tcampo , tlinha : string;
begin


if MoreData = false then exit;
  frmQr4.QRStringsBand1.Items.Clear;



  objRel := TRegRelatorio(frmQr4.QRStringsRec.Items.Objects[frmQr4.QRStringsRec.Index]);


  with frmQr4 do
  begin
    if QRStringsRec.Index = -1 then exit;
    QRLbLocalData.Caption := 'Igrapiúna(Ba),';
   {$IFDEF MLSA}
      QRLbLocalData.Caption := 'Gandu(Ba),';
   {$ENDIF}

  //  QRLBLocalData.Caption := QRLBLocalData.Caption  + trim(Copy(QRStringsRec.Items[QRStringsRec.Index],221,50));
   // QRLBnOME.Caption := Copy(QRStringsRec.Items[QRStringsRec.Index],271,50);
  end;

  tlinha := '';
  with objRel do
  begin

     if (HX <> 0) or (SALARIO <> 0) then
     begin
        tlinha := '';
        tlinha := tlinha + AlinheDireita('Salario Mensal',33);
        tcampo := floattostrf((HX/8),ffnumber,7,2);
        tlinha := tlinha + AlinheEsquerda(tcampo,7);
         tcampo := floattostrf(SALARIO,ffnumber,12,2);
        tlinha := tlinha + AlinheEsquerda(tcampo,14);
        tlinha := tlinha + AlinheEsquerda('',14);
         frmQr4.QRStringsBand1.Items.Add(tlinha);
     end;
     if (HXA <> 0) or (VLR_HXA <> 0) then
     begin
        tlinha := '';
        tlinha := tlinha + AlinheDireita('Horas Extras a 50%',33);
        tcampo := floattostrf((HXA),ffnumber,7,2);
        tlinha := tlinha + AlinheEsquerda(tcampo,7);
         tcampo := floattostrf(VLR_HXA,ffnumber,12,2);
        tlinha := tlinha + AlinheEsquerda(tcampo,14);
        tlinha := tlinha + AlinheEsquerda('',14);
         frmQr4.QRStringsBand1.Items.Add(tlinha);
     end;
     if (HXN <> 0) or (VLR_HXN <> 0) then
     begin
        tlinha := '';
        tlinha := tlinha + AlinheDireita('Horas Extras a 100%',33);
        tcampo := floattostrf((HXN),ffnumber,7,2);
        tlinha := tlinha + AlinheEsquerda(tcampo,7);
         tcampo := floattostrf(VLR_HXN,ffnumber,12,2);
         tlinha := tlinha + AlinheEsquerda(tcampo,14);
         tlinha := tlinha + AlinheEsquerda('',14);
         frmQr4.QRStringsBand1.Items.Add(tlinha);

     end;
     if (SALFAM <> 0)  then
     begin
                tlinha := '';
        tlinha := tlinha + AlinheDireita('Salario Familia',33);
     //   tcampo := floattostrf((),ffnumber,7,2);
        tlinha := tlinha + AlinheEsquerda('',7);
         tcampo := floattostrf(SALFAM,ffnumber,12,2);
        tlinha := tlinha + AlinheEsquerda(tcampo,14);
        tlinha := tlinha + AlinheEsquerda('',14);
           frmQr4.QRStringsBand1.Items.Add(tlinha);
     end;
     if (ADIANT <> 0)  then
     begin
                     tlinha := '';
        tlinha := tlinha + AlinheDireita('Adiantamento Salarial',33);
     //   tcampo := floattostrf((),ffnumber,7,2);
        tlinha := tlinha + AlinheEsquerda('',7);
        tcampo := floattostrf(ADIANT,ffnumber,12,2);
        tlinha := tlinha + AlinheEsquerda('',14);
        tlinha := tlinha + AlinheEsquerda(tcampo,14);
           frmQr4.QRStringsBand1.Items.Add(tlinha);
     end;
     if (INSS <> 0)  then
     begin
        tlinha := '';
        tlinha := tlinha + AlinheDireita('I.N.S.S.',33);
     //   tcampo := floattostrf((),ffnumber,7,2);
        tlinha := tlinha + AlinheEsquerda('',7);
        tcampo := floattostrf(INSS,ffnumber,12,2);
        tlinha := tlinha + AlinheEsquerda('',14);
        tlinha := tlinha + AlinheEsquerda(tcampo,14);
         frmQr4.QRStringsBand1.Items.Add(tlinha);
     end;
  end;

  while  frmQr4.QRStringsBand1.Items.Count < 6 do
        frmQr4.QRStringsBand1.Items.Add('');



end;



{$endif}



function AlinheDireita(tcampo:string; tam :integer):string;
begin

 if length(tcampo) > tam then
    result := copy(tcampo,1,tam)
 else
    result := tcampo;
 while length(result) < tam do
    result := result + ' ';
end;

function AlinheEsquerda(tcampo:string; tam :integer):string;
begin
 if length(tcampo) > tam then
    result := copy(tcampo,1,tam)
 else
    result := tcampo;
 while length(result) < tam do
    result := ' '+ result;
end;


function TfrmImpRecibo.PosicioneLinhas(tvalor,tcampo:string;tam1,tam2:integer;tempresa,tcheque,tbco:string):TStrings;
var
i,j, z,padrao : integer;
tdisplay,tresp : string;
begin
result := TstringList.Create;
if tam1 = 0 then  tam1 := 80;

padrao := tam2;
tdisplay := '';
tresp := '';

tresp := tresp + 'Recebi(emos) de '+ tempresa + ' a im-por-tan-cia de R$'+ tvalor + ' ' + tcampo ;

if (CBTipo.Text = 'Vauches') and (length(tcheque) > 0) then
begin
   tresp := tresp + ' con-for-me co-pia de che-que n.: ';
   if copy(tcheque,1,2) = 'CH' then
      tresp := tresp +  copy(tcheque,3,length(tcheque)-2)
   else
      tresp := tresp +  tcheque;
   tresp := tresp + ' do '+trim(tbco)+' (a-ne-xa)'+ ', re-fe-ren-te ao qua-dro de-mons-tra-ti-vo a se-guir:';
end
else
   tresp := tresp +  ', re-fe-ren-te ao qua-dro de-mons-tra-ti-vo a se-guir:';

TCAMPO := TRESP;
i := 1;
while (i  <= length(tcampo)) do
begin
   if copy(tcampo,i,1) <> '-' then
   begin
      tdisplay  := tdisplay +  copy(tcampo,i,1);
      DEC(padrao,1);
      if (padrao < 1) or ( (i = Length(tcampo)) and (tdisplay<>'') ) then
      begin
         if (i = length(tcampo)) or (copy(tcampo,i + 1,1) = ' ') then
         begin
            while length(tdisplay) < tam2 do tdisplay := tdisplay + ' ';
            result.Add(tdisplay)
         end
         else
         begin
           j := i;
           while j <> 1 do
           begin
             if copy(tcampo,j,1) = '-'  then
             begin
                tdisplay := copy(tdisplay,1, length(tdisplay) - (i-j)  ) +'-';
                while length(tdisplay) < tam2 do tdisplay := tdisplay + ' ';
                result.Add(tdisplay);
                break;
             end
             else
             begin
                if copy(tdisplay,j,1) = ' ' then
                begin
                   result.Add(tdisplay);
                   break;
                end;
             end;
             Dec(j,1);
           end;
           i := j;
         end;
         tdisplay := '';
         padrao := tam2;
      end;
   END;
   INC(i,1);
end;
if tdisplay <> '' then
begin
   while length(tdisplay) < tam2 do tdisplay := tdisplay + ' ';
   result.Add(tdisplay);
end;

end;


procedure TfrmImpRecibo.Button2Click(Sender: TObject);
begin
CLOSE;
end;

procedure TfrmImpRecibo.FormCreate(Sender: TObject);
begin
TipoRecibo := 0;
{$ifndef QR}
Application.CreateForm(TfrmQr4,frmQr4);
Application.CreateForm(TfrmQr2,frmQr2);
{$endif}
end;

procedure TfrmImpRecibo.FormDestroy(Sender: TObject);
begin
{$ifndef QR}
FrmQr4.Destroy;
FrmQr2.Destroy;
{$endif}
end;

end.

