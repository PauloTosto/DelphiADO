unit fMediaPreco;

interface
uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  DBCtrls, NumEdit, StdCtrls, Mask, Buttons, ExtCtrls, Db, ADODB  , DBGrids, NtableAdo, funcoes_obj,
    funcoes_check,  ufuncoes, funcoes_hist,   fPadraoOk,

  Grids, ComCtrls , funcoes_server,funcoes_conversao;
                   //dbfuncoes,

type
  TFrmMediaVendas = class(TForm)
    Panel1: TPanel;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    CbProdutos: TComboBox;
    Label1: TLabel;
    Label3: TLabel;
    CbSafra: TComboBox;
    PageControl1: TPageControl;
    TabSheet1: TTabSheet;
    sbTotais: TStatusBar;
    SBCabecalho: TStatusBar;
    sgCompara: TStringGrid;
    TabSaida: TTabSheet;
    sbItensSai: TStatusBar;
    SGItensSai: TStringGrid;
    sbTotItensSai: TStatusBar;
    sbItensEnt: TStatusBar;
    sgItensEnt: TStringGrid;
    sbTotItensEnt: TStatusBar;
    QrContratos: TADODataSet;
    QrEntFiscal: TADODataSet;
    QrSaiFiscal: TADODataSet;
    qrSaldo: TADODataSet;
    qrSaidaFiscal: TADODataSet;
    tabEntrada: TTabSheet;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    Label2: TLabel;
    cbtipoproduto: TComboBox;
    Label4: TLabel;
    cbEmpresa: TComboBox;
    cbcertif: TComboBox;
    Label5: TLabel;
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure sbConsultaClick(Sender: TObject);
 //   procedure sbLimpaFiltroClick(Sender: TObject);
  //  procedure spMontaClick(Sender: TObject);
    procedure sbSaidaClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);


    { Private declarations }

    procedure ApronteSaida(linhaGeral:integer);
    procedure ApronteEntrada(linhaGeral:integer);
    procedure PageControl1Change(Sender: TObject);


  public
    { Public declarations }



    inicio : TDateTime;


  end;


TobjProd = Class(TObject)
  cod : string;
  Natura : string;
  Unid_bene : string;
  Conversao : double;
  Parceria : double;
  Reinvest : double;
end;

{TRegProd = Class(TObject)
  transp : TDateTime; // maior data campo do lote
  apronte : TDateTime; // data da chegada do lote cacau seco
  Natura : double;
  Benef : double;
  mudou : boolean;
end;}


TObjDoc = class(TObject)
 tDoc : string;
 tunid : string;
 ttp   : string;
 ttipo   : string;
 tprod   : string;
end;

TObjTipoProd = class(TObject)
 tDoc : integer;
 tDesc : string;
 tprod   : string;
end;


//function SituacaoProdOrdem(tprod,tsafra,tcont,tcliente:string;tdata:TDateTime;tsdoquant,tsdovalor:double):Boolean;

const
  DATA_Ven = 1;
  CONT_Ven = 2;
  UNID_Ven = 3;
  CLIENTE_Ven = 4;
  QUANT_Ven = 5;
  VALOR_Ven = 6;
  PRECO_Ven = 7;
  SDOQUANT_ven = 8;
  SDOVALOR_ven = 9;
  DOC_ven = 10;

  DATA_EMI_Ent = 1;
  TP_EMISSOR_Ent = 2;
  E_ORIG_Ent = 3;
  FORN_CLI_Ent = 4;
  QUANT_Ent = 5;
  VALOR_Ent = 6;
  VUNIT_Ent = 7;
  DOC_Ent = 8;


  DATA_EMI_Sai = 1;
  TP_EMISSOR_Sai = 2;
  E_ORIG_Sai = 3;
  DOC_Sai = 4;
  QUANT_Sai = 5;
  VALOR_Sai = 6;
  VUNIT_Sai = 7;
  CODIGOF_Sai = 8;





var
  frmMediaVendas: TFrmMediaVendas;

implementation
uses u_dmadofinan,ffiltroVendas;

{$R *.DFM}

procedure TFrmMediaVendas.FormCreate(Sender: TObject);
var

oProd : TObjProd;
tipoprod : TObjTipoProd;
i : integer;
//ano : integer;
Ano,Mes,Dia : word;
begin

  DecodeDate(Date,Ano,Mes,Dia);

  Dia := 1;
  dtData1.Date := EncodeDate(Ano,Mes,Dia);
  dtData2.Date := ultimoDiaMes(Date);

  CbProdutos.Clear;
    dmadofinan.AtualQuery('CATPROD');
  with dmadofinan.QrCatprod do
    begin
      first;
      while not eof do
        begin
          if trim(FieldByName('COD').asString) = '' then
            begin
              next;
              continue;
            end;
     oProd := TObjProd.Create;
     oProd.cod     := FieldByName('COD').asString;
     oProd.Natura  := FieldByName('NATURA').asString;
     oProd.Unid_BENE  := FieldByName('Unid_Bene').asString;
     oProd.Conversao  := FieldByName('Conversao').asFloat;
     oProd.Parceria  := FieldByName('Parceria').asFloat;
     oProd.Reinvest  := FieldByName('Reinvest').asFloat;
     CbProdutos.Items.AddObject(FieldByName('DESCRI').asString,oProd);
     next;
    end;
  end;
  if cbProdutos.Items.Count > 0 then  cbProdutos.ItemIndex := 0;

  cbtipoProduto.Clear;
  cbtipoProduto.Items.Add('TODOS ');
  cbtipoProduto.Items.Add('COMUM ');
  cbtipoProduto.Items.Add('FINO  ');
 // cbtipoProduto.Items.Add('RESIDUO   ');

  cbcertif.Clear;
  cbcertif.Items.Add('TODOS          ');
  cbcertif.Items.Add('CERTIFICADO    ');
  cbcertif.Items.Add('SEM CERTIFICADO');




  CbSafra.Clear;
  ano := strtoint(FormatDateTime('yyyy',Date));

  Ano := Ano - 12;
  for i := 0 to 20 do
     CBSafra.Items.Add(inttostr(ano+i));
  CBSafra.ItemIndex := CBSafra.Items.IndexOf(inttostr(ano+12));


{  with QrEntFiscal do
  begin
    active := false;
    DataBAseName := 'DBESCRITOR';
    Params.Clear;
    Params.CreateParam(ftString,'PPROD',ptunKnown);
    //Params.CreateParam(ftString,'PFORN_CLI',ptunKnown);
    Params.CreateParam(ftString,'PCONT',ptunKnown);
    with Sql do
    begin
       Clear;
       Add('SELECT * from ITENSFIS ');
       Add(' where (PROD = :PPROD) and  ');
       Add('(CONT = :PCONT ) ');
       Add('and (CODIGOF = ''122'' ) ');
       Add('order by Data ');
    end;
    Prepare;
  end;

  with QrSaiFiscal do
  begin
    active := false;
    DataBAseName := 'DBESCRITOR';
    Params.Clear;
    Params.CreateParam(ftString,'PPROD',ptunKnown);
    Params.CreateParam(ftString,'PFORN_CLI',ptunKnown);
    Params.CreateParam(ftString,'PCONT',ptunKnown);
    with Sql do
    begin
       Clear;
       Add('SELECT * from ITENSFIS ');
       Add(' where (PROD = :PPROD) and  ');
       Add('(FORN_CLI = :PFORN_CLI) and  ');
       Add('(CONT = :PCONT ) and ');
       Add('(CODIGOF LIKE ''5%'' )  ');
       Add('order by Data_EMI ');
    end;
    Prepare;
  end;
 }

end;

procedure TFrmMediaVendas.FormDestroy(Sender: TObject);
var
i : integer;
begin
end;

procedure TFrmMediaVendas.sbSaidaClick(Sender: TObject);
begin
Close;
end;

procedure TFrmMediaVendas.FormClose(Sender: TObject;
  var Action: TCloseAction);

begin
    action := caFree;

end;



procedure TFrmMediaVendas.sbConsultaClick(Sender: TObject);
var
tdir,tprod, tsafra, tprod_tp,tcertif,tempresa,tunid_bene,str  : string;
i,ind1,colunas,linhas,j : integer;
velhoCursor : TCursor;
ponto : Tpoint;
data1,data2, inicio, fim : TDateTime;
Ano,Mes,Dia : word;

totquant, totvalor : double;
totsdoquant, totsdovalor : double;
tsdoquant, tsdovalor, preco : double;
QrPreContrato:TadoDataSet;
begin
 if cbProdutos.ItemIndex = -1 then
 begin
    ShowMessage('Defina Produto');
    exit;
 end;
{ if cbSafra.ItemIndex = -1 then
 begin
    ShowMessage('Defina Safra');
    exit;
 end;
 }

velhoCursor := Screen.Cursor;
Screen.Cursor := crHourGlass;
//try
tprod := '';
if (cbProdutos.ItemIndex > - 1)  then
  tprod := TobjProd(cbProdutos.Items.Objects[cbProdutos.ItemIndex]).cod
else
begin
  ShowMessage('Produto Não Selecionao');
  Screen.Cursor := velhoCursor;
  exit;
end;

tsafra := '';
//if (cbSafra.ItemIndex > - 1)  then
//  tsafra := cbSafra.Items[cbSafra.ItemIndex];

tprod_tp := '';
tcertif  := '';
if (cbtipoproduto.ItemIndex > - 1)  then
  tprod_tp := cbTipoProduto.Items[cbtipoProduto.ItemIndex];

if (cbcertif.ItemIndex > - 1)  then
  tcertif := cbcertif.Items[cbcertif.ItemIndex];

if (trim(tcertif) = 'TODOS') then
    tcertif := '';

if (trim(tprod_tp) = 'TODOS') then
    tprod_tp := '';



tempresa := '';


{
with QrContratos do
begin
   ParambyName('PPROD').AsString := TPROD;
   if tsafra <> '' then
      ParambyName('PSAFRA').AsString := tsafra;
   ParambyName('PData1').AsDateTime := dtData1.DateTime;
   ParambyName('PData2').AsDateTime := dtData2.DateTime;
   active := true;
   First;
end;

}

   str := 'Select vendas.DATA,vendas.SAFRA,vendas.PROD,vendas.QUANT,vendas.CONT,'
     +'(valor + ISNULL(compl.VALOR_COMPLEM,0)) valor  ,'
     +' vendas.DOC,vendas.FIRMA, '
     +'  CAST(ROUND((valor + ISNULL(compl.VALOR_COMPLEM,0))/ quant,2) as float) preco '
    +' FROM Vendas '
     +  ' LEFT JOIN  VENDAS_COMPLEM compl ON compl.SAFRA = vendas.safra and compl.PROD = vendas.PROD and compl.CONT = vendas.CONT '
     +' WHERE '+
     '  vendas.DATA BETWEEN CTOD('''+FormatDateTime('mm/dd/yyyy',dtData1.DateTime)+''') and '+
        ' CTOD('''+FormatDateTime('mm/dd/yyyy',dtData2.DateTime)+''') and '+
          ' (VALOR <> 0) AND '+
        ' (vendas.PROD = ''' + tprod + ''') ';
  if tsafra <> '' then
    str := str + ' AND (vendas.SAFRA = ''' + tsafra + ''') ';
  if tempresa <> '' then
     str := str +  ' AND  ( vendas.FIRMA = '''+tempresa+''') ';
   if tprod_tp <> '' then
   begin
      if (trim(tprod_tp) = 'FINO') then
         str := str +  ' AND  ( vendas.PROD_TP = 1) '
      else
         str := str +  ' AND  ( vendas.PROD_TP <> 1)  ';
   end;
   if tcertif <> '' then
   begin
      if (trim(tcertif) = 'CERTIFICADO') then
         str := str +  ' AND  ( vendas.CERTIF = 1)  '
      else
         str := str +  ' AND  ( vendas.CERTIF <> 1) ';
   end;

  str := str + 'ORDER BY vendas.DATA ';

  QrPreContrato := TADODataSet.Create(self);
  QrPreContrato := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
    QrPreContrato);

  QrContratos.Recordset := nil;
  QrContratos.FieldDefs.Clear;
  QrContratos.Fields.Clear;
  for i := 0 to QrPreContrato.FieldDefs.Count - 1 do
    begin
      QrContratos.FieldDefs.Add(
          QrPreContrato.FieldDefs[i].Name,
          QrPreContrato.FieldDefs[i].DataType,
          QrPreContrato.FieldDefs[i].Size);
    end;
  // acrescentei ID para permitir a exclusao...
  with QrContratos.FieldDefs.AddFieldDef do
    begin
      Name := 'UNIDADE';//'UNID_BENE';
      DataType := ftString;
      Size := 10;
    end;
  QrContratos.CreateDataSet;

  dmadoFinan.AtualQuery('CATPROD');
  dmadoFinan.QrCatProd.Filter := 'COD = '''+tprod+'''';
  dmadoFinan.QrCatProd.Filtered := true;
  tunid_bene := '';
  if dmadoFinan.QrCatProd.RecordCount > 0 then
     tunid_bene := dmadoFinan.QrCatProd.FieldByName('UNID_BENE').AsString;
  dmadoFinan.QrCatProd.Filtered := false;

  while not QrPreContrato.eof do
    begin
      QrContratos.Insert;
      for i := 0 to QrPreContrato.FieldCount - 1 do
        begin
          if (QrContratos.FieldDefs.IndexOf(QrPreContrato.Fields[i]
            .DisplayName) < 0) then
            continue;
          if (QrPreContrato.Fields[i].FieldKind = fkdata) then
            QrContratos.FieldByName(QrPreContrato.Fields[i].DisplayName).Value
              := QrPreContrato.Fields[i].Value;
        end;
      QrContratos.FieldByName('UNIDADE').AsString := tunid_bene;
      QrContratos.Post;
      QrPreContrato.next;
    end;
  QrPreContrato.Destroy;







QrContratos.First;






with SgCompara do
begin
   totquant := 0;
   totvalor := 0;
   enabled := false;
   visible := false;
   sbTotais.visible := false;
   ponto := GetAveCharSize(Canvas);
   for ind1 := 0 to RowCount - 1 do
       Rows[ind1].Clear;
   for ind1 := 0 to ColCount - 1 do
       Cols[ind1].Clear;



   ColCount := DOC_Ven + 1;  // data ,produto, entrega, fecha, saldo
   FixedRows := 1;
   FixedCols := 1;
  // ponto.x := 6;
   RowCount := 2;
      // tam da coluna fixa
   ColWidths[0] := ponto.x;
      // Montagem do cabecário de 2 linhas
      // ind2
   Colunas := 1;
   linhas  := 0;

   Cells[colunas,linhas] :=  '  Data  ';
   ColWidths[colunas] := 10 * ponto.x;
   INC(Colunas,1);


   Cells[colunas,linhas] :=  'N.Ordem';
   ColWidths[colunas] := 6 * ponto.x;
   INC(Colunas,1);

   Cells[colunas,linhas] :=  'Unidade';
   ColWidths[colunas] := 10 * ponto.x;
   INC(Colunas,1);

   Cells[colunas,linhas] :=  'Cliente';
   ColWidths[colunas] := 9 * ponto.x;
   INC(Colunas,1);

   Cells[colunas,linhas] :=  '  Quantidade';
   ColWidths[colunas] := 12 * ponto.x;
   INC(Colunas,1);

   Cells[colunas,linhas] :=  '  Valor (R$)';
   ColWidths[colunas] := 12 * ponto.x;
   INC(Colunas,1);

   Cells[colunas,linhas] :=  '  Preco (R$)';
   ColWidths[colunas] := 12 * ponto.x;
   INC(Colunas,1);


   Cells[colunas,linhas] :=  ' Sdo(Quant.)';
   ColWidths[colunas] := 12 * ponto.x;
   INC(Colunas,1);

   Cells[colunas,linhas] :=  'Sdo(Valor R$)';
   ColWidths[colunas] := 12 * ponto.x;
   INC(Colunas,1);

   Cells[colunas,linhas] :=  'Documento';
   ColWidths[colunas] := 10 * ponto.x;
   INC(Colunas,1);

//    Cells[colunas,linhas] :=  'Empresa';
//   ColWidths[colunas] := 10 * ponto.x;
//   INC(Colunas,1);



   colunas := FixedCols;



   linhas  := FixedRows;

   //
   {

   }
   totsdoquant := 0;
   totsdovalor := 0;
   totquant := 0;
   totVALOR := 0;

   while not(QrContratos.Eof)  do
   begin
     if (RowCount-1) < linhas then
          RowCount := Linhas + 1;


     preco := 0;
     if (QrContratos.fieldbyName('QUANT').asFloat <> 0) then
           preco := QrContratos.fieldbyName('VALOR').asFLoat/ QrContratos.fieldbyName('QUANT').asFLoat;

        qrSaldo := DevolveQuery
            ('SELECT SUM(QUANT) as totQuant, SUM(VALOR) as TotValor from ITENSFIS '
            + ' where (PROD = ''' + QrContratos.FieldByName('PROD').asString +
            ''') and  ' + '(FORN_CLI = ''' + QrContratos.FieldByName('FIRMA')
            .asString + ''') and ' + '(CONT = '''+ QrContratos.FieldbyName('SAFRA').asString+ QrContratos.FieldByName
            ('CONT').asString + ''' ) ', dmadofinan.PATH_ESCRITOR, '', qrSaldo);


     tsdoquant := QrContratos.fieldbyName('QUANT').asFloat;
     tsdovalor := QrContratos.fieldbyName('VALOR').asFloat;
     if QrSaldo.RecordCount > 0 then
     begin
        tsdoquant := tsdoquant - QrSaldo.FieldbyName('TotQuant').asFloat;
        tsdoValor := tsdoValor - QrSaldo.FieldbyName('TotValor').asFloat;
     end;
     //  Se os saldos forem diferentes de zero teste
     //  // o cacau à ordem
     if (tsdoquant <> 0) then
        if FFiltroVendas.SituacaoProdOrdem(QrContratos.fieldbyName('PROD').asString,tsafra,
               QrContratos.fieldbyName('CONT').asString,QrContratos.FieldbyName('FIRMA').asString,
               QrContratos.FieldbyName('DATA').asDateTime,
               tsdoquant,tsdoValor) then
        begin
                   qrSaldo :=
                  DevolveQuery
                  ('SELECT SUM(QUANT) as totQuant, SUM(VALOR) as TotValor from ITENSFIS '
                  + ' where (PROD = ''' + QrContratos.FieldByName('PROD')
                  .asString + ''') and  ' + '(FORN_CLI = ''' +
                  QrContratos.FieldByName('FIRMA').asString + ''') and ' +
                  '(CONT = ''' + QrContratos.FieldbyName('SAFRA').asString+QrContratos.FieldByName('CONT').asString +
                  ''' ) ', dmadofinan.PATH_ESCRITOR, '', qrSaldo);

          tsdoquant := QrContratos.fieldbyName('QUANT').asFloat;
          tsdovalor := QrContratos.fieldbyName('VALOR').asFloat;
          if QrSaldo.RecordCount > 0 then
          begin
            tsdoquant := tsdoquant - QrSaldo.FieldbyName('TotQuant').asFloat;
            tsdoValor := tsdoValor - QrSaldo.FieldbyName('TotValor').asFloat;
          end;
     //  Se os saldos forem diferentes de zero teste
     //  // o cacau à ordem



        end;


     with QrContratos do
     begin
       Cells[DATA_Ven,linhas] :=  FormatDateTime('dd/mm/yyyy',FieldbyName('DATA').asDateTime);
       Cells[CONT_VEN,linhas] :=  FieldbyName('CONT').asString;
       Cells[UNID_ven,linhas] :=  FieldbyName('Unidade').asString;
       Cells[CLIENTE_ven,linhas] :=  FieldbyName('FIRMA').asString;
       Cells[QUANT_ven,linhas]   :=  CompleteString(Canvas,floattostrf(FieldByName('Quant').asFloat,ffnumber,12,2),ColWidths[QUANT_Ven],false);
       Cells[VALOR_ven,linhas]   :=  CompleteString(Canvas,floattostrf(FieldByName('VALOR').asFloat,ffnumber,12,2),ColWidths[VALOR_Ven],false);
       Cells[PRECO_ven,linhas]   :=  CompleteString(Canvas,floattostrf(preco,ffnumber,12,2),ColWidths[PRECO_Ven],false);
       Cells[SDOQUANT_ven,linhas]   :=  CompleteString(Canvas,floattostrf(tsdoquant,ffnumber,12,2),ColWidths[SDOQUANT_Ven],false);
       Cells[SDOVALOR_ven,linhas]   :=  CompleteString(Canvas,floattostrf(tsdoValor,ffnumber,12,2),ColWidths[SDOVALOR_Ven],false);
       Cells[DOC_ven,linhas]        :=  FieldbyName('DOC').asString;
       //Cells[FIRMA_ven,linhas]        :=  FieldbyName('FIRMA').asString;
       totsdoquant := totsdoquant + tsdoquant;
       totsdovalor := totsdovalor + tsdovalor;
       totquant := totquant + FieldByName('Quant').asFloat;
       totVALOR := totVALOR + FieldByName('VALOR').asFloat;

       INC(linhas,1);
       Next;
     end;
   end;

   Width  := 20;
   //Height := (DefaultRowHeight * RowCount) + DefaultRowHeight;

   sbTotais.Panels.clear;
   for i := 0 to 4 do
      sbTotais.Panels.Add;

   sbTotais.Left := Left;
   for i := 0 to (ColCount - 1) do
   begin
      Width := Width + ColWidths[i]+1;
      if i <  CLIENTE_ven + 1 then
      begin
         sbTotais.Left := sbTotais.Left + ColWidths[i]+1;
      end;
   end;
   sbTotais.Top := Top + Height + 5;
   sbTotais.Width := 0;
   for i := 0 to (sbTotais.Panels.Count - 1) do
   begin
       sbTotais.Panels.Items[i].Width := ColWidths[CLIENTE_ven+i+1]+1;
       sbTotais.Width := sbTotais.Width + ColWidths[CLIENTE_ven+i+1]+1
   end;
   sbTotais.Panels.Items[0].text  := CompleteString(Canvas,floattostrf(totquant,ffnumber,12,2),ColWidths[QUANT_Ven],false);
   sbTotais.Panels.Items[1].text  := CompleteString(Canvas,floattostrf(totValor,ffnumber,12,2),ColWidths[VALOR_VEN],false);
   if totquant <> 0 then
     sbTotais.Panels.Items[2].text  := CompleteString(Canvas,floattostrf(ptRound(totvalor/totquant,2),ffnumber,12,2),ColWidths[SDOQUANT_Ven],false);
   sbTotais.Panels.Items[3].text  := CompleteString(Canvas,floattostrf(totsdoquant,ffnumber,12,2),ColWidths[SDOQUANT_Ven],false);
   sbTotais.Panels.Items[4].text  := CompleteString(Canvas,floattostrf(totsdoValor,ffnumber,12,2),ColWidths[SDOVALOR_VEN],false);


   enabled := true;
   visible := true;
   sbTotais.Visible := true;


end;


//Guia.Free;
Screen.Cursor := velhoCursor;

QrContratos.First;


end;


procedure TFrmMediaVendas.PageControl1Change(Sender: TObject);
begin
with Sender as TPageCOntrol do
begin
  if UPPERCASE(ActivePage.Name) = 'TABSAIDA' then
  begin
     if  sgCompara.RowCount > 0 then   ApronteSaida(SgCompara.Row);
  end
  else
  begin
  if (uppercase(ActivePage.Name) = 'TABENTRADA') and
     (sgCompara.RowCount > 0) then  ApronteEntrada(SgCompara.Row);

  end;
end;

end;




procedure TFrmMediaVendas.ApronteSaida(linhaGeral:integer);
var
ponto : Tpoint;
tprod, tfirma , tsafra_cont: string;
j,i,ind1,colunas,linhas, nmeses : integer;

tdata ,inicio, fim: TDateTime;
Ano,MEs,Dia : Word;
totquant, totvalor : double;


begin


if linhaGeral = -1 then
   LinhaGeral := sgCompara.Row;

if LinhaGeral = -1  then exit;

tprod := '';
if (cbProdutos.ItemIndex > - 1)  then
  tprod := TObjDoc(cbProdutos.Items.Objects[cbProdutos.ItemIndex]).tdoc
else
  begin
  ShowMessage('Produto Não Selecionao');
  exit;
end;

tfirma   := sgCompara.Cells[CLIENTE_ven,LinhaGeral];

tsafra_cont := '';
if (cbSafra.ItemIndex > - 1)  then
  tsafra_cont := cbSafra.Items[cbSafra.ItemIndex];



tsafra_cont   := tsafra_cont+    sgCompara.Cells[CONT_Ven,LinhaGeral];

  QrSaiFiscal := DevolveQuery('SELECT * from ITENSFIS ' + ' where (PROD = ''' +
    tprod + ''') and  ' + '(FORN_CLI = ''' + tfirma + ''') and  ' + '(CONT = '''
    + tsafra_cont + ''' ) and ' + '(CODIGOF LIKE ''5%'' )  ' +
    'order by Data_EMI ', dmadofinan.PATH_ESCRITOR, '', QrSaiFiscal);

if QrSaiFiscal.RecordCount < 1 then exit;


with SgItensSai do
begin
   totquant := 0;
   totvalor := 0;
   enabled := false;
   visible := false;
   sbTotItensSai.visible := false;
   sbTotItensSai.Top := SgItensSai.Parent.Height - (sbTotItensSai.Height * 2);
   ponto := GetAveCharSize(Canvas);
   for ind1 := 0 to RowCount - 1 do
       Rows[ind1].Clear;
   for ind1 := 0 to ColCount - 1 do
       Cols[ind1].Clear;



   ColCount := DOC_Ent + 1;  // data ,produto, entrega, fecha, saldo
   FixedRows := 1;
   FixedCols := 1;
  // ponto.x := 6;
   RowCount := 2;
      // tam da coluna fixa
   ColWidths[0] := ponto.x;
      // Montagem do cabecário de 2 linhas
      // ind2
   Colunas := 1;
   linhas  := 0;

   Cells[colunas,linhas] :=  ' Emissão';
   ColWidths[colunas] := 10 * ponto.x;
   INC(Colunas,1);


   Cells[colunas,linhas] :=  'O/D    ';
   ColWidths[colunas] := 6 * ponto.x;
   INC(Colunas,1);

   Cells[colunas,linhas] :=  ' Origem';
   ColWidths[colunas] := 10 * ponto.x;
   INC(Colunas,1);

   Cells[colunas,linhas] :=  'Documento';
   ColWidths[colunas] := 10 * ponto.x;
   INC(Colunas,1);


   Cells[colunas,linhas] :=  '  Quantidade';
   ColWidths[colunas] := 12 * ponto.x;
   INC(Colunas,1);

   Cells[colunas,linhas] :=  '  Valor (R$)';
   ColWidths[colunas] := 12 * ponto.x;
   INC(Colunas,1);

   Cells[colunas,linhas] :=  '  V.Unit.(R$)';
   ColWidths[colunas] := 12 * ponto.x;
   INC(Colunas,1);

   Cells[colunas,linhas] :=  'Cod. Fiscal';
   ColWidths[colunas] := 10 * ponto.x;
   INC(Colunas,1);




   colunas := FixedCols;



   linhas  := FixedRows;

   //
   {

   }
   totquant := 0;
   totVALOR := 0;

   with  QrSaiFiscal do
   while not(Eof)  do
   begin
     if (RowCount-1) < linhas then
          RowCount := Linhas + 1;
     Cells[DATA_EMI_Sai,linhas] :=  FormatDateTime('dd/mm/yyyy',FieldbyName('DATA_EMI').asDateTime);
     Cells[TP_EMISSOR_Sai,linhas] :=  FieldbyName('TP_EMISSOR').asString;
     Cells[E_ORIG_Sai,linhas]  :=  FieldbyName('E_ORIG').asString;
     Cells[DOC_Sai,linhas]     :=  FieldbyName('DOC').asString;
     Cells[QUANT_Sai,linhas]   :=  CompleteString(Canvas,floattostrf(FieldByName('Quant').asFloat,ffnumber,12,2),ColWidths[QUANT_Sai],false);
     Cells[VALOR_Sai,linhas]   :=  CompleteString(Canvas,floattostrf(FieldByName('VALOR').asFloat,ffnumber,12,2),ColWidths[VALOR_Sai],false);
     Cells[VUNIT_Sai,linhas]   :=  CompleteString(Canvas,floattostrf(FieldByName('VUNIT').asFloat,ffnumber,12,2),ColWidths[VALOR_Sai],false);
     Cells[CODIGOF_Sai,linhas] :=  FieldbyName('CODIGOF').asString;
     totquant := totquant + FieldByName('Quant').asFloat;
     totVALOR := totVALOR + FieldByName('VALOR').asFloat;
     INC(linhas,1);
     Next;
   end;

   Width  := 20;
   Height := (DefaultRowHeight * RowCount) + DefaultRowHeight;
   if ((Height + (2 * sbTotItensSai.Height)) > sbTotItensSai.Top) then
       Height := Height - (3 * sbTotItensSai.Height);
   sbTotItensSai.Panels.clear;
   for i := 0 to 1 do
      sbTotItensSai.Panels.Add;

   sbTotItensSai.Left := Left;
   for i := 0 to (ColCount - 1) do
   begin
      Width := Width + ColWidths[i]+1;
      if i <  DOC_Sai + 1 then
      begin
         sbTotItensSai.Left := sbTotItensSai.Left + ColWidths[i]+1;
      end;
   end;
   sbTotItensSai.Top := Top + Height + 5;
   sbTotItensSai.Width := 0;
   for i := 0 to (sbTotItensSai.Panels.Count - 1) do
   begin
       sbTotItensSai.Panels.Items[i].Width := ColWidths[DOC_Sai+i+1]+1;
       sbTotItensSai.Width := sbTotItensSai.Width + ColWidths[DOC_Sai+i+1]+1
   end;
   sbTotItensSai.Panels.Items[0].text  := CompleteString(Canvas,floattostrf(totquant,ffnumber,12,2),ColWidths[QUANT_Sai],false);
   sbTotItensSai.Panels.Items[1].text  := CompleteString(Canvas,floattostrf(totValor,ffnumber,12,2),ColWidths[VALOR_Sai],false);
//   sbTotItensSai.Panels.Items[1].text  := CompleteString(Canvas,floattostrf(totValor,ffnumber,12,2),ColWidths[VALOR_Ent],false);


   enabled := true;
   visible := true;
   sbTotItenssai.Visible := true;


end;



end;

procedure TFrmMediaVendas.ApronteEntrada(linhaGeral:integer);
var
ponto : Tpoint;
tprod, tfirma, tsafra_cont : string;
j,i,ind1,colunas,linhas, nmeses : integer;
totquant, totvalor : double;

tdata ,inicio, fim: TDateTime;
Ano,MEs,Dia : Word;


begin


if linhaGeral = -1 then LinhaGeral := sgCompara.Row;

if LinhaGeral = -1  then exit;

tprod := '';
if (cbProdutos.ItemIndex > - 1)  then
  tprod := TObjDoc(cbProdutos.Items.Objects[cbProdutos.ItemIndex]).tdoc
else
  begin
  ShowMessage('Produto Não Selecionao');
  exit;
end;

tsafra_cont := '';
if (cbSafra.ItemIndex > - 1)  then
  tsafra_cont := cbSafra.Items[cbSafra.ItemIndex];



tsafra_cont   := tsafra_cont+    sgCompara.Cells[CONT_Ven,LinhaGeral];


  QrEntFiscal := DevolveQuery('SELECT * from ITENSFIS ' + ' where (PROD = ''' +
    tprod + ''') and  ' + '(CONT = ''' + tsafra_cont + ''' ) ' +
    'and (CODIGOF = ''122'' ) ' + 'order by Data ', dmadofinan.PATH_ESCRITOR,
    '', QrEntFiscal);

if QrEntFiscal.RecordCount < 1 then exit;
with SgItensEnt do
begin
   totquant := 0;
   totvalor := 0;
   enabled := false;
   visible := false;
   sbTotItensEnt.Top := SgItensEnt.Parent.Height - (sbTotItensEnt.Height * 2);
   sbTotItensEnt.visible := false;
   ponto := GetAveCharSize(Canvas);
   for ind1 := 0 to RowCount - 1 do
       Rows[ind1].Clear;
   for ind1 := 0 to ColCount - 1 do
       Cols[ind1].Clear;



   ColCount := DOC_Ent + 1;  // data ,produto, entrega, fecha, saldo
   FixedRows := 1;
   FixedCols := 1;
  // ponto.x := 6;
   RowCount := 2;
      // tam da coluna fixa
   ColWidths[0] := ponto.x;
      // Montagem do cabecário de 2 linhas
      // ind2
   Colunas := 1;
   linhas  := 0;

   Cells[colunas,linhas] :=  ' Emissão';
   ColWidths[colunas] := 10 * ponto.x;
   INC(Colunas,1);


   Cells[colunas,linhas] :=  'O/D    ';
   ColWidths[colunas] := 6 * ponto.x;
   INC(Colunas,1);

   Cells[colunas,linhas] :=  ' Origem';
   ColWidths[colunas] := 10 * ponto.x;
   INC(Colunas,1);

   Cells[colunas,linhas] :=  'Destino';
   ColWidths[colunas] := 9 * ponto.x;
   INC(Colunas,1);

   Cells[colunas,linhas] :=  '  Quantidade';
   ColWidths[colunas] := 12 * ponto.x;
   INC(Colunas,1);

   Cells[colunas,linhas] :=  '  Valor (R$)';
   ColWidths[colunas] := 12 * ponto.x;
   INC(Colunas,1);

   Cells[colunas,linhas] :=  '  V.Unit.(R$)';
   ColWidths[colunas] := 12 * ponto.x;
   INC(Colunas,1);


   Cells[colunas,linhas] :=  'Documento';
   ColWidths[colunas] := 10 * ponto.x;
   INC(Colunas,1);



   colunas := FixedCols;



   linhas  := FixedRows;

   //
   {

   }
   totquant := 0;
   totVALOR := 0;

   with  QrEntFiscal do
   while not(Eof)  do
   begin
     if (RowCount-1) < linhas then
          RowCount := Linhas + 1;

     Cells[DATA_EMI_Ent,linhas] :=  FormatDateTime('dd/mm/yyyy',FieldbyName('DATA_EMI').asDateTime);
     Cells[TP_EMISSOR_Ent,linhas] :=  FieldbyName('TP_EMISSOR').asString;
     Cells[E_ORIG_Ent,linhas] :=  FieldbyName('E_ORIG').asString;
     Cells[FORN_CLI_Ent,linhas] :=  FieldbyName('FORN_CLI').asString;
     Cells[QUANT_Ent,linhas]   :=  CompleteString(Canvas,floattostrf(FieldByName('Quant').asFloat,ffnumber,12,2),ColWidths[QUANT_Ent],false);
     Cells[VALOR_Ent,linhas]   :=  CompleteString(Canvas,floattostrf(FieldByName('VALOR').asFloat,ffnumber,12,2),ColWidths[VALOR_Ent],false);
     Cells[VUNIT_Ent,linhas]   :=  CompleteString(Canvas,floattostrf(FieldByName('VUNIT').asFloat,ffnumber,12,2),ColWidths[VALOR_Ent],false);
     Cells[DOC_Ent,linhas]        :=  FieldbyName('DOC').asString;
     totquant := totquant + FieldByName('Quant').asFloat;
     totVALOR := totVALOR + FieldByName('VALOR').asFloat;
     INC(linhas,1);
     Next;
   end;

   Width  := 20;
   Height := (DefaultRowHeight * RowCount) + DefaultRowHeight;
   if ((Height + (2 * sbTotItensEnt.Height)) > sbTotItensEnt.Top) then
       Height := Height - (3 * sbTotItensEnt.Height);
   sbTotItensEnt.Panels.clear;
   for i := 0 to 1 do
      sbTotItensEnt.Panels.Add;

   sbTotItensEnt.Left := Left;
   for i := 0 to (ColCount - 1) do
   begin
      Width := Width + ColWidths[i]+1;
      if i <  FORN_CLI_Ent + 1 then
      begin
         sbTotItensEnt.Left := sbTotItensEnt.Left + ColWidths[i]+1;
      end;
   end;
   sbTotItensEnt.Top := Top + Height + 5;
   sbTotItensEnt.Width := 0;
   for i := 0 to (sbTotItensEnt.Panels.Count - 1) do
   begin
       sbTotItensEnt.Panels.Items[i].Width := ColWidths[FORN_CLI_Ent+i+1]+1;
       sbTotItensEnt.Width := sbTotItensEnt.Width + ColWidths[FORN_CLI_Ent+i+1]+1
   end;
   sbTotItensEnt.Panels.Items[0].text  := CompleteString(Canvas,floattostrf(totquant,ffnumber,12,2),ColWidths[QUANT_Ent],false);
   sbTotItensEnt.Panels.Items[1].text  := CompleteString(Canvas,floattostrf(totValor,ffnumber,12,2),ColWidths[VALOR_Ent],false);
//   sbTotItensEnt.Panels.Items[1].text  := CompleteString(Canvas,floattostrf(totValor,ffnumber,12,2),ColWidths[VALOR_Ent],false);


   enabled := true;
   visible := true;
   sbTotItensEnt.Visible := true;


end;








end;


end.



{

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs;

type
  TFrmMediaVendas = class(TForm)
  private
  public
  end;

var
  FrmMediaVendas: TFrmMediaVendas;

implementation


end.}

