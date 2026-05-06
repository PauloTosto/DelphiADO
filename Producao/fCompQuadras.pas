
unit fCompQuadras;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ComCtrls, Grids, StdCtrls, Spin, Buttons, ExtCtrls, Db,  ClassesDivs,funcoes_conversao,//funcoes,
   Printers,dateutils, QRPrntr,QuickRpt,QrCtrls,
   OleServer, ExcelXP,variants,AdoDb, VCLTee.TeEngine, VCLTee.TeeFunci,
  VCLTee.Series, VCLTee.TeeProcs, VCLTee.Chart,funcoes_server, VclTee.TeeGDIPlus;
   // TeEngine, TeeFunci, Series, TeeProcs, Chart, DBChart,ArrowCha,
type
  TF_CompQuadras = class(TForm)
    Panel1: TPanel;
    sbBotaoOk: TSpeedButton;
    Label1: TLabel;
    Label2: TLabel;
    Label3: TLabel;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    CbProduto: TComboBox;
    seAnos: TSpinEdit;
    cbUnidade: TComboBox;
    QrGlebas: TADODataSet;
    QrAreas: TADODataSet;
    Label5: TLabel;
    cbSetores: TComboBox;
    Label6: TLabel;
    cbCentro: TComboBox;
    dsGlebas: TDataSource;
    GroupBox1: TGroupBox;
    rbGlebas: TRadioButton;
    RBQuadras: TRadioButton;
    sbTeste: TSpeedButton;
    QrProdMensal: TADODataSet;
    sbImpDetalhe: TSpeedButton;
    QrPLantio: TADODataSet;
    qrGlebasProdMensal: TADODataSet;
    TabSheet1: TTabSheet;
    ScrollBox1: TScrollBox;
    SBCabecalho: TStatusBar;
    sgCompara: TStringGrid;
    sbTotais: TStatusBar;
    TSDetalhe: TTabSheet;
    ScrollBox2: TScrollBox;
    sbCabMeses: TStatusBar;
    SGMeses: TStringGrid;
    sbTotMeses: TStatusBar;
    TabSheet3: TTabSheet;
  //  Chart1: TChart;
  //  Series1: TBarSeries;
    TabSheet4: TTabSheet;
   // Chart2: TChart;
   // Series2: TLineSeries;
   // Series3: TLineSeries;
   // TeeFunction1: TAddTeeFunction;
   // Series4: TLineSeries;
   // Series5: TLineSeries;
   // Series6: TLineSeries;
    rbSetores: TRadioButton;
    QrSetoresProdMensal: TADODataSet;
   // Series7: TLineSeries;
    sbTipo: TSpeedButton;
    sbMedia: TSpeedButton;
   // Series8: TLineSeries;
    TabSheet5: TTabSheet;
    QueryCusto: TADODataSet;
    ScrollBox3: TScrollBox;
    sgCustos: TStringGrid;
    CabCustos: TStatusBar;
    spExcel: TSpeedButton;
    SaveDialog1: TSaveDialog;
    tsMensal: TTabSheet;
    pagecontrol1: TPageControl;
    ScrollBox4: TScrollBox;
    sbCaBMeses2: TStatusBar;
    SGMeses2: TStringGrid;
    sbTotMeses2: TStatusBar;
    QrProdMensal2: TADODataSet;
    sgMesesPeriodo: TStringGrid;
    Chart1: TChart;
    Series1: TBarSeries;
    Chart2: TChart;
    Series3: TLineSeries;
    TeeFunction1: TAddTeeFunction;
    Series4: TLineSeries;
    Series5: TLineSeries;
    Series6: TLineSeries;
    Series7: TLineSeries;
    Series8: TLineSeries;
    Series2: TLineSeries;

    procedure FormActivate(Sender: TObject);
    procedure sbBotaoOkClick(Sender: TObject);
    procedure cbSetoresEnter(Sender: TObject);
    procedure cbCentroEnter(Sender: TObject);
    procedure cbUnidadeChange(Sender: TObject);
    procedure PageControl1Change(Sender: TObject);
    procedure sbTesteClick(Sender: TObject);


    procedure sbImpDetalheClick(Sender: TObject);
   procedure QRSubDetalheNeedData(Sender: TObject;
    var MoreData: Boolean);
    procedure QuickRep1BeforePrint(Sender: TCustomQuickRep;
      var PrintReport: Boolean);

    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure seAnosChange(Sender: TObject);
    procedure CbProdutoChange(Sender: TObject);
    procedure GroupBox1Click(Sender: TObject);
    procedure sbTipoClick(Sender: TObject);
    procedure sbMediaClick(Sender: TObject);
    procedure spExcelClick(Sender: TObject);


  private
    { Private declarations }

  public
    ListPer : TStrings;
    LinhasImp : Integer;
    ExcelApplication1: TExcelApplication;
    procedure ApronteDetalhe(linhaGeral:integer);
    procedure ApronteQuadras(linhaGeral:integer);
    procedure CustoQuadras(linhaGeral:integer);
    procedure ApronteGrafico(linhaGeral:integer);
    { Public declarations }

  end;

  TImpInfo = class(TObject)
      sgMestre : TStringGrid;
      sgDetalhe : TStringGrid;
      SBCabecalho: TStatusBar;
      sbTotais : TStatusBar;
      Col_fixas : Integer;
  end;




  NovoObj = class(TObject)
    cod : string;
  end;

  TPeriodos = class(TObject)
     data1 : TDateTime;
     data2 : TDateTime;
     total : double;
     totGleba : double;
  end;

  TMeses = class(TObject)
     ano,mes : word;
     valormes : double;
     Percmes : double;
  end;

  TObjGleba = class(TObject)
    //tcod : string;
    Quant_FR  : double;
    Quant_PA  : double;
    Quant_RI  : double;
    setor : string;
    gleba : string;
    bloco : string;
  end;



TValores = record
   valor,QUANT:double;
   dolar,cacau:double;
   ratvalor,ratQUANT:double;
   ratdolar,ratcacau:double;
end;


TobjCusto = class
  valor : array of tvalores;
end;







 {$ifndef QR}
  function Prepare_MestreDetalhe_String(ObjInfo : TImpInfo): boolean;
  {$endif QR}


var
  F_CompQuadras: TF_CompQuadras;
  Col_Fixas : integer = 0;
implementation
uses  fQRComparaQuadras, fQRQuadras,fteste,
  fqr1, fMenu, u_dmadofinan;
{$R *.DFM}

procedure TF_CompQuadras.FormActivate(Sender: TObject);
var
guarde : NovoObj;
Ano,Mes,Dia : word;
begin

CbProduto.Items.Clear;
dmadofinan.AtualQuery('CATPROD');
with dmadofinan.QrCatProd do
begin
 First;
 while not eof do
 begin
   guarde := NovoObj.Create;
   guarde.cod :=FieldbyName('COD').asString;
   CbProduto.Items.AddObject(FieldbyName('DESCRI').asString,guarde);
   Next;
 end;
 First;
end;
if CbProduto.Items.Count > 0 then
   CbProduto.ItemIndex := 0;
DecodeDate(Date,Ano,Mes,Dia);
// inicio safra
if mes < 4 then DEC(ANO,1);
Mes := 4;
Dia := 1;
dtData1.DateTime := EncodeDate(Ano,Mes,Dia);
dtData2.DateTime := Date;





end;




procedure TF_CompQuadras.sbBotaoOkClick(Sender: TObject);
var
tdir,tprod, tsetor, tqua, tgleba : string;
i,ind1,colunas,linhas,j : integer;
velhoCursor : TCursor;
ponto : Tpoint;
str : string;
data1,data2, inicio, fim : TDateTime;
Ano,Mes,Dia : word;
objperiodo : TPeriodos;
//Guia : TStringList;
tarea, totarea ,tplantas, totplantas ,tquant: double;
begin
// pegue o sdo disponivel nas firmas pela ultima atualizacao
//e
Pagecontrol1.Visible := true;
if rbSetores.Checked then
  tsDetalhe.TabVisible := false
else
  if rbGlebas.Checked then
  begin
     tsDetalhe.PageIndex := 1;
     tsMensal.PageIndex := 5;
     tsMensal.TabVisible := false;
     tsDetalhe.TabVisible := true;
  end
  else
  begin
    tsDetalhe.PageIndex := 5;
    tsMensal.PageIndex := 1;
    tsMensal.TabVisible := true;
    tsDetalhe.TabVisible := false;
  end;
ListPer.Clear;
//Guia    := TStringList.Create;

ind1 := seAnos.Value;
if ind1 = 0 then exit;
DEC(ind1,1);

while ind1 > 0 do
begin
  objperiodo := TPeriodos.Create;
  DecodeDate(dtData1.DateTime,Ano,Mes,Dia);
  Ano   := Ano - ind1;
  objPeriodo.data1 := EncodeDate(Ano,Mes,Dia);
  DecodeDate(dtData2.DateTime,Ano,Mes,Dia);
  Ano   := Ano - ind1;
  objPeriodo.data2 := EncodeDate(Ano,Mes,Dia);
  objPeriodo.total := 0.00;
  objPeriodo.totGleba := 0.00;
  ListPer.AddObject(formatDateTime('yyyy',objPeriodo.Data1),objPeriodo);
  DEC(ind1,1);
end;

objperiodo := TPeriodos.Create;
objPeriodo.data1 := dtData1.DateTime;
objPeriodo.data2 := dtData2.DateTime;
objPeriodo.total := 0.00;
objPeriodo.totGleba := 0.00;
ListPer.AddObject(formatDateTime('yyyy',objPeriodo.Data1),objPeriodo);
velhoCursor := Screen.Cursor;
Screen.Cursor := crHourGlass;
//try
tsetor := '';
if (cbSetores.ItemIndex > - 1)  then
  tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;
tprod := '';
if (cbProduto.ItemIndex > - 1)  then
  tprod := NovoObj(cbProduto.Items.Objects[cbProduto.ItemIndex]).cod
else
begin
  ShowMessage('Produto Não Selecionao');
  Screen.Cursor := velhoCursor;
  exit;
end;
objPeriodo := TPeriodos(ListPer.Objects[0]);
inicio := objPeriodo.Data1;
objPeriodo := TPeriodos(ListPer.Objects[ListPer.Count-1]);
fim := objPeriodo.Data2;

if rbGlebas.Checked = true then
begin
  str := 'Select Glebas.setor, Quadras.gleba, Produto.qua, Produto.datap,  sum(Quant_FR+QUANT_PA+QUANT_RI) as totQuant  FROM Produto,Quadras,Glebas '+
           ' where '+
     '  (PRODUTO.QUA = Quadras.QUA) AND '+
     ' (Quadras.Gleba = Glebas.Cod) AND '+

      ' ( DATAP BETWEEN CTOD('''+Formatdatetime('mm/dd/yyyy',inicio) +''') and CTOD('''+Formatdatetime('mm/dd/yyyy',fim) +''') ) '+
      ' and (PROD = '''+tprod+''') ' +
      ' and  (alltrim(DTOS(Quadras.fim)) = '''') AND (alltrim(DTOS(Glebas.fim)) = '''') ';
      if tsetor <> '' then
         str := str + ' and (glebas.SETOR = '''+tsetor+''') ';

      str := str + ' group by Glebas.setor, Quadras.gleba, Produto.qua, Produto.datap '+
             ' order by Glebas.setor, Quadras.gleba, Produto.qua, Produto.datap ';

end
else
begin
    str := 'Select Setor,qua,DataP, sum(Quant_FR+QUANT_PA+QUANT_RI) as totQuant FROM Produto '+
      ' where '+
      ' ( DATAP BETWEEN CTOD('''+Formatdatetime('mm/dd/yyyy',inicio) +''') and CTOD('''+Formatdatetime('mm/dd/yyyy',fim) +''') ) '+
      ' and (PROD = '''+tprod+''') ';
      if tsetor <> '' then
         str := str + ' and (SETOR = '''+tsetor+''') ';

      str := str + ' group by setor,Qua,Datap '+
             ' order by setor,Qua,Datap ';


end;


{QrProdMensal.Close;
QrProdMensal.ParambyName('PData1').AsDateTime := objPeriodo.Data1;
inicio := objPeriodo.Data1;
objPeriodo := TPeriodos(ListPer.Objects[ListPer.Count-1]);
QrProdMensal.ParambyName('PData2').AsDateTime := objPeriodo.Data2;
fim := objPeriodo.Data2;
//QrProdMensal.ParambyName('PQUA').AsString := tqua;
if tsetor <> '' then
   QrProdMensal.ParambyName('PSETOR').AsString := tsetor;
QrProdMensal.ParambyName('PPROD').AsString := tprod;


QrProdMensal.Open;}

QrProdMensal :=  DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',QrProdMensal);
QrProdMensal.First;



{objPeriodo := TPeriodos(ListPer.Objects[0]);
inicio := objPeriodo.Data1;
objPeriodo := TPeriodos(ListPer.Objects[ListPer.Count-1]);
//QrProdMensal2.ParambyName('PData2').AsDateTime := objPeriodo.Data2;
fim := objPeriodo.Data2;
 }

    str := 'Select Setor,qua,DataP, sum(Quant_FR+QUANT_PA+QUANT_RI) as totQuant FROM Produto '+
      ' where '+
      ' ( DATAP BETWEEN CTOD('''+Formatdatetime('mm/dd/yyyy',inicio) +''') and CTOD('''+Formatdatetime('mm/dd/yyyy',fim) +''') ) '+
      ' and (PROD = '''+tprod+''') ';
      if tsetor <> '' then
         str := str + ' and (SETOR = '''+tsetor+''') ';

      str := str + ' group by setor,Qua,Datap '+
             ' order by setor,Qua,Datap ';
QrProdMensal2 :=  DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',QrProdMensal2);
QrProdMensal2.First;


{with QrProdMensal2 do
begin
 Close;
// DataSource := dsGlebas;
 Params.Clear;
 Params.CreateParam(ftDate,'PDATA1',ptunKnown);
 Params.CreateParam(ftString,'PPROD',ptunKnown);
 Params.CreateParam(ftDate,'PDATA2',ptunKnown);
 if tsetor <> '' then
    Params.CreateParam(ftString,'PSETOR',ptunKnown);
 With SQL do
 begin
   Clear;
      Add('Select Setor,qua,DataP, sum(Quant_FR+QUANT_PA+QUANT_RI) as totQuant FROM Produto');
      Add(' where ');
      Add(' ( DATAP BETWEEN :PDATA1 and :PDATA2)');
      Add(' and (PROD = :PPROD)');
      if tsetor <> '' then  Add(' and (SETOR = :PSETOR)');
      Add(' group by Setor,qua,Datap ');
      Add(' order by Setor,qua,Datap ');
 end;
  Prepare;
end;
 }
//objPeriodo := TPeriodos(ListPer.Objects[0]);

//QrProdMensal2.Close;
//QrProdMensal2.ParambyName('PData1').AsDateTime := objPeriodo.Data1;
//inicio := objPeriodo.Data1;
//objPeriodo := TPeriodos(ListPer.Objects[ListPer.Count-1]);
//QrProdMensal2.ParambyName('PData2').AsDateTime := objPeriodo.Data2;
//fim := objPeriodo.Data2;
//if tsetor <> '' then
 //  QrProdMensal2.ParambyName('PSETOR').AsString := tsetor;
//QrProdMensal2.ParambyName('PPROD').AsString := tprod;


//QrProdMensal2.Open;
//QrProdMensal2.First;


QrAreas := DevolveQuery(' SELECT * FROM  Areas '
   ,dmadofinan.PATH_TRABALHO,'',QrAreas);

QrPlantio := DevolveQuery('SELECT QUA,CULTURA,QUANT,TIPOMOV FROM PLANTIO '
    ,dmadofinan.PATH_TRABALHO,'',QrPlantio);
                                          //' WHERE (PLantio.QUA = wqwq) ANA CULTURA = jkjkj'



if rbGlebas.Checked  then
begin
   Col_Fixas := 4;
end
else
   Col_Fixas := 3;

if (TRIM(CbProduto.Items[cbProduto.ItemIndex]) = 'CACAU EM AMENDOAS') then
    INC(Col_Fixas,1);

with SgCompara do
begin
   totarea := 0;
   totplantas := 0;
   enabled := false;
   visible := false;
   Width  := 20;
   sbCabecalho.visible := false;
   sbCabecalho.width := 0;
   sbCabecalho.Panels.Items[0].Width  := 0;

   sbCabecalho.Panels.Items[1].Width := 0;

   sbCabecalho.Left := Left;

   sbTotais.Top := ( TabSheet1.Height - sbTotais.Height - 12);
   sbTotais.visible := false;

   ponto := GetAveCharSize(Canvas);
   ponto.X := 6;
   for ind1 := 0 to RowCount - 1 do
       Rows[ind1].Clear;
   for ind1 := 0 to ColCount - 1 do
       Cols[ind1].Clear;


   ColCount := (2*ListPer.Count) + Col_Fixas;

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

   if rbGlebas.Checked = true then
      Cells[colunas,linhas] :=  'Glebas '
   else if rbQuadras.Checked  then
      Cells[colunas,linhas] :=  'Quadras'
   else if rbSetores.Checked  then
         Cells[colunas,linhas] :=  'Setores';

   ColWidths[colunas] := 20 * ponto.x;
   INC(Colunas,1);

   if rbGlebas.Checked = true then
   begin
      Cells[colunas,linhas] :=  'Quadras';
      ColWidths[colunas] := 28* ponto.x;
      INC(Colunas,1);
   end;

   if (TRIM(CbProduto.Items[cbProduto.ItemIndex]) = 'CACAU EM AMENDOAS') then
   begin
      Cells[colunas,linhas] :=  'Plantas';
      ColWidths[colunas] := 10 * ponto.x;
      INC(Colunas,1);
   end;


   Cells[colunas,linhas] :=  'Area(ha)';
   ColWidths[colunas] := 10 * ponto.x;
   INC(Colunas,1);


   for i := 0 to (Colunas - 1) do
      sbCabecalho.Left := sbCabecalho.Left + ColWidths[i]+1;


   // produçao
   for i := 0 to ListPer.Count-1 do
   begin
        Cells[colunas,linhas] := completestring(Canvas,ListPer.Strings[i],ColWidths[Colunas],false);
        ColWidths[colunas] := 10* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
        sbCabecalho.Width := sbCabecalho.Width + ColWidths[colunas]+1;
        sbCabecalho.Panels.Items[0].Width := sbCabecalho.Panels.Items[0].Width + ColWidths[Colunas]+1;
        sbCabecalho.Panels.Items[1].Width := sbCabecalho.Panels.Items[1].Width + ColWidths[Colunas]+1;
        INC(Colunas,1);
   end;
   sbCabecalho.Panels.Items[0].Text := 'Produção';
   sbCabecalho.Panels.Items[0].Alignment := taCenter;
   if cbUnidade.ItemIndex <> -1 then
      sbCabecalho.Panels.Items[1].Text := LowerCase(cbUnidade.Items.Strings[cbUnidade.ItemIndex])+'/Ha'
   else
      sbCabecalho.Panels.Items[1].Text := 'Kgs/ha';

   sbCabecalho.Panels.Items[1].Alignment := taCenter;

       // produtividades
   for i := 0 to ListPer.Count-1 do
   begin
        Cells[colunas,linhas] := completestring(Canvas,ListPer.Strings[i],ColWidths[Colunas],false);
        ColWidths[colunas] := 10* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
        sbCabecalho.Width := sbCabecalho.Width + ColWidths[colunas]+1;
        INC(Colunas,1);
   end;
   colunas := FixedCols;
   totarea := 0;
   totPLantas := 0;
//   QrGlebas.First;
   linhas  := FixedRows;
   if (rbSetores.Checked ) then
   begin
      while not(QrProdMensal.Eof) do
      begin
        tSetor := QrProdMensal.FieldByName('SETOR').Value;
        if (RowCount-1) < linhas then
            RowCount := Linhas + 1 ;

        Cells[1,linhas] := QrProdMensal.FieldByName('SETOR').asString + ' '+SetorDesc(QrProdMensal.FieldByName('SETOR').asString);
        tarea := 0;
        tplantas := 0;
        for i := 0 to ListPer.Count-1 do
        begin
           objPeriodo := TPeriodos(ListPer.Objects[i]);
           objPeriodo.totGleba := 0.00;
           ListPer.Objects[i] := objPeriodo;
        end;
        // tudo para a Gleba
        while not(QrProdMensal.Eof) and (QrProdMensal.FieldByName('SETOR').Value = tsetor) do
        begin
          with QrAreas do
          begin
            Filter := '';
            Filter := '(QUA = '''+QrProdMensal.FieldByName('Qua').asString+''')';
            Filtered := true;
            if not eof then
               tarea := tarea + (( FieldByName('HA').asFloat * 10000) + (FieldByName('AIR').asFloat * 100) + FieldByName('CENT').asFloat ) / 10000;
            filtered := false;
          end;
          if (TRIM(CbProduto.Items[cbProduto.ItemIndex]) = 'CACAU EM AMENDOAS') then
          with QrPLANTIO do
          begin
            Filter := '';
            Filter := '(QUA = '''+QrProdMensal.FieldByName('Qua').asString+''') ';//AND '+
            Filtered := true;
            while not eof do
            begin
               if FieldbyName('TIPOMOV').asString = 'E' then
                  tplantas := tplantas + FieldbyName('QUANT').asFloat
               else
                 tplantas := tplantas - FieldbyName('QUANT').asFloat;
               next;
            end;
            Filtered := false;
          end;
          i := -1;
          tqua := QrProdMensal.FieldByName('QUA').asString;
          while not(QrProdMensal.Eof) and (QrProdMensal.FieldByName('SETOR').Value = tsetor) and
            (tqua = QrProdMensal.FieldByName('QUA').asString)
          do
          begin
            INC(i,1);
            if i > (ListPer.Count-1) then
               begin
               QrProdMensal.Next;
               Continue;
            end;
            objPeriodo := TPeriodos(ListPer.Objects[i]);
            while not(QrProdMensal.Eof) and (QrProdMensal.FieldByName('SETOR').Value = tsetor) and
               (tqua = QrProdMensal.FieldByName('QUA').asString) and
               (QrProdMensal.FieldByName('DATAP').asDateTime < objPeriodo.Data1) do
               QrProdMensal.Next;
            while not(QrProdMensal.Eof) and (QrProdMensal.FieldByName('SETOR').Value = tsetor) and
                (tqua = QrProdMensal.FieldByName('QUA').asString) and
                (QrProdMensal.FieldByName('DATAP').asDateTime >= objPeriodo.Data1) and
                (QrProdMensal.FieldByName('DATAP').asDateTime <= objPeriodo.Data2)
            do
            begin
               if not QrProdMensal.FieldByName('TotQuant').isNull then
               begin
                  objPeriodo.totGleba := objPeriodo.totGleba + QrProdMensal.FieldByName('TotQuant').asFloat;
               end;
               QrProdMensal.Next;
            end;
            ListPer.Objects[i] := ObjPeriodo;
          end;
        end;
          // grava os valores da gleba
        if tarea <> 0 then
        begin
           totarea := totarea + tarea;
           Cells[(col_fixas-1),linhas] :=  CompleteString(Canvas,floattostrf(tarea,ffnumber,10,4),ColWidths[(Col_fixas-1)],false);
        end;
         if tPLantas <> 0 then
        begin
           totplantas := totplantas + tplantas;
           Cells[(col_fixas-2),linhas] :=  CompleteString(Canvas,floattostrf(tplantas,ffnumber,10,0),ColWidths[(Col_fixas-2)],false);
        end;

        for i := 0 to (ListPer.Count-1) do
        begin
          objPeriodo := TPeriodos(ListPer.Objects[i]);
          if ObjPeriodo.TotGleba <> 0 then
          begin
              if cbunidade.ItemIndex <> 1 then
              begin
                 Cells[Col_Fixas+i,linhas] := CompleteString(Canvas,floattostrf(ObjPeriodo.TotGleba,ffnumber,12,2),ColWidths[Col_Fixas+i],false);
                 if tarea <> 0  then
                    Cells[Col_Fixas+i+ListPer.Count,linhas] := CompleteString(Canvas,floattostrf((ObjPeriodo.TotGleba/tarea),ffnumber,12,2),ColWidths[Col_Fixas+i],false)
              end
              else
              begin
                Cells[Col_Fixas+i,linhas] := CompleteString(Canvas,floattostrf(transfUnid(ObjPeriodo.TotGleba,true),ffnumber,12,2),ColWidths[Col_Fixas+i],false);
                if tarea <> 0  then
                   Cells[Col_Fixas+i+ListPer.Count,linhas] :=CompleteString(Canvas,floattostrf(transfUnid(ObjPeriodo.TotGleba,true)/tarea,ffnumber,12,2),ColWidths[Col_Fixas+i],false);
              end;
              objPeriodo.total := objPeriodo.total + ObjPeriodo.TotGleba;
              ListPer.Objects[i] := ObjPeriodo;
          end;
        end;
        INC(linhas,1);

      end;
   end
   else
   if (rbGlebas.Checked = true) then
   begin
      while not(QrProdMensal.Eof) do
      begin
        tgleba := QrProdMensal.FieldByName('GLEBA').Value;
        if (RowCount-1) < linhas then
            RowCount := Linhas + 1 ;

        Cells[1,linhas] := QrProdMensal.FieldByName('GLEBA').asString;// + ' '+QrProdMensal.FieldByName('Descricao').asString;
        tarea := 0;
        tplantas := 0;
        for i := 0 to ListPer.Count-1 do
        begin
           objPeriodo := TPeriodos(ListPer.Objects[i]);
           objPeriodo.totGleba := 0.00;
           ListPer.Objects[i] := objPeriodo;
        end;
        // tudo para a Gleba
        while not(QrProdMensal.Eof) and (QrProdMensal.FieldByName('GLEBA').Value = tgleba) do
        begin
          with QrAreas do
          begin
            Filter := '';
            Filter := '(QUA = '''+QrProdMensal.FieldByName('Qua').asString+''')';
            Filtered := true;
            if not eof then
               tarea := tarea + (( FieldByName('HA').asFloat * 10000) + (FieldByName('AIR').asFloat * 100) + FieldByName('CENT').asFloat ) / 10000;
            Filtered := false;
          end;
          if (TRIM(CbProduto.Items[cbProduto.ItemIndex]) = 'CACAU EM AMENDOAS') then
          with QrPLANTIO do
          begin
             Filter := '';
             Filter := '(QUA = '''+QrProdMensal.FieldByName('Qua').asString+''')';// AND '+
             Filtered := true;
          
            while not eof do
            begin
               if FieldbyName('TIPOMOV').asString = 'E' then
                  tplantas := tplantas + FieldbyName('QUANT').asFloat
               else
                 tplantas := tplantas - FieldbyName('QUANT').asFloat;
               next;
            end;
            Filtered := false;
          end;
          i := -1;
          tqua := QrProdMensal.FieldByName('QUA').asString;
          if trim(Cells[2,linhas]) = '' then
             Cells[2,linhas] := '('+trim(tqua)
          else
              Cells[2,linhas] := Cells[2,linhas] + ';'+trim(tqua) ;
          while not(QrProdMensal.Eof) and (QrProdMensal.FieldByName('GLEBA').Value = tgleba) and
            (tqua = QrProdMensal.FieldByName('QUA').asString)
          do
          begin
            INC(i,1);
            if i > (ListPer.Count-1) then
               begin
               QrProdMensal.Next;
               Continue;
            end;
            objPeriodo := TPeriodos(ListPer.Objects[i]);
            while not(QrProdMensal.Eof) and (QrProdMensal.FieldByName('GLEBA').Value = tgleba) and
               (tqua = QrProdMensal.FieldByName('QUA').asString) and
               (QrProdMensal.FieldByName('DATAP').asDateTime < objPeriodo.Data1) do
               QrProdMensal.Next;
            while not(QrProdMensal.Eof) and (QrProdMensal.FieldByName('GLEBA').Value = tgleba) and
                (tqua = QrProdMensal.FieldByName('QUA').asString) and
                (QrProdMensal.FieldByName('DATAP').asDateTime >= objPeriodo.Data1) and
                (QrProdMensal.FieldByName('DATAP').asDateTime <= objPeriodo.Data2)
            do
            begin
               if not QrProdMensal.FieldByName('TotQuant').isNull then
               begin
                  objPeriodo.totGleba := objPeriodo.totGleba + QrProdMensal.FieldByName('TotQuant').asFloat;
               end;
               QrProdMensal.Next;
            end;
            ListPer.Objects[i] := ObjPeriodo;
          end;
        end;
          // grava os valores da gleba
        if tarea <> 0 then
        begin
           totarea := totarea + tarea;
           Cells[(col_fixas-1),linhas] :=  CompleteString(Canvas,floattostrf(tarea,ffnumber,10,4),ColWidths[(Col_fixas-1)],false);
        end;
         if tPLantas <> 0 then
        begin
           totplantas := totplantas + tplantas;
           Cells[(col_fixas-2),linhas] :=  CompleteString(Canvas,floattostrf(tplantas,ffnumber,9,0),ColWidths[(Col_fixas-2)],false);
        end;
        if trim(Cells[2,linhas]) <> '' then
           Cells[2,linhas] := Cells[2,linhas] + ')';

        for i := 0 to (ListPer.Count-1) do
        begin
          objPeriodo := TPeriodos(ListPer.Objects[i]);
          if ObjPeriodo.TotGleba <> 0 then
          begin
              if cbunidade.ItemIndex <> 1 then
              begin
                 Cells[Col_Fixas+i,linhas] := CompleteString(Canvas,floattostrf(ObjPeriodo.TotGleba,ffnumber,12,2),ColWidths[Col_Fixas+i],false);
                 if tarea <> 0  then
                    Cells[Col_Fixas+i+ListPer.Count,linhas] := CompleteString(Canvas,floattostrf((ObjPeriodo.TotGleba/tarea),ffnumber,12,2),ColWidths[Col_Fixas+i],false)
              end
              else
              begin
                Cells[Col_Fixas+i,linhas] := CompleteString(Canvas,floattostrf(transfUnid(ObjPeriodo.TotGleba,true),ffnumber,12,2),ColWidths[Col_Fixas+i],false);
                if tarea <> 0  then
                   Cells[Col_Fixas+i+ListPer.Count,linhas] :=CompleteString(Canvas,floattostrf(transfUnid(ObjPeriodo.TotGleba,true)/tarea,ffnumber,12,2),ColWidths[Col_Fixas+i],false);
              end;
              objPeriodo.total := objPeriodo.total + ObjPeriodo.TotGleba;
              ListPer.Objects[i] := ObjPeriodo;
          end;
        end;
        INC(linhas,1);

      end;
   end
   else
   begin
   while not(QrProdMensal.Eof) do
   begin
     if (RowCount-1) < linhas then
         RowCount := Linhas + 1 ;
     Cells[1,linhas] := QrProdMensal.FieldByName('QUA').asString;
     tarea := 0;
     tplantas := 0;
     for i := 0 to ListPer.Count-1 do
     begin
        objPeriodo := TPeriodos(ListPer.Objects[i]);
        objPeriodo.totGleba := 0.00;
        ListPer.Objects[i] := objPeriodo;
     end;
     with QrAreas do
     begin
        Filter := '';
        Filter := '(QUA = '''+QrProdMensal.FieldByName('Qua').asString+''')';
        Filtered := true;
       if not eof then
          tarea := (( FieldByName('HA').asFloat * 10000) + (FieldByName('AIR').asFloat * 100) + FieldByName('CENT').asFloat ) / 10000;
        Filtered := false;
     end;
     if (TRIM(CbProduto.Items[cbProduto.ItemIndex]) = 'CACAU EM AMENDOAS') then
     with QrPLANTIO do
     begin
         Filter := '';
         Filter := '(QUA = '''+QrProdMensal.FieldByName('Qua').asString+''')';// AND '+
                     // '(CULTURA = ''  1'')';
        Filtered := true;
        while not eof do
        begin
           if FieldbyName('TIPOMOV').asString = 'E' then
              tplantas := tplantas + FieldbyName('QUANT').asFloat
           else
              tplantas := tplantas - FieldbyName('QUANT').asFloat;
           next;
        end;
        Filtered := false;
     end;

     i := -1;
     tqua := QrProdMensal.FieldByName('QUA').asString;
     while not(QrProdMensal.Eof) and
            (tqua = QrProdMensal.FieldByName('QUA').asString)
     do
     begin
       INC(i,1);
       if i > (ListPer.Count-1) then
          begin
            QrProdMensal.Next;
            Continue;
          end;
       objPeriodo := TPeriodos(ListPer.Objects[i]);
       while not(QrProdMensal.Eof)  and  (tqua = QrProdMensal.FieldByName('QUA').asString) and
          (QrProdMensal.FieldByName('DATAP').asDateTime < objPeriodo.Data1) do
               QrProdMensal.Next;
       while not(QrProdMensal.Eof)  and (tqua = QrProdMensal.FieldByName('QUA').asString) and
            (QrProdMensal.FieldByName('DATAP').asDateTime >= objPeriodo.Data1) and
                (QrProdMensal.FieldByName('DATAP').asDateTime <= objPeriodo.Data2)
       do begin
          if not QrProdMensal.FieldByName('TotQuant').isNull then
              objPeriodo.totGleba := objPeriodo.totGleba + QrProdMensal.FieldByName('TotQuant').asFloat;
             QrProdMensal.Next;
          end;
          ListPer.Objects[i] := ObjPeriodo;
       end;

       if tarea <> 0 then
       begin
          totarea := totarea + tarea;
          Cells[(col_fixas-1),linhas] :=  CompleteString(Canvas,floattostrf(tarea,ffnumber,10,4),ColWidths[(Col_fixas-1)],false);
       end;
       if tplantas <> 0 then
       begin
          totPLantas := totplantas + tplantas;
          Cells[(col_fixas-2),linhas] :=  CompleteString(Canvas,floattostrf(tplantas,ffnumber,9,0),ColWidths[(Col_fixas-2)],false);
       end;

       for i := 0 to (ListPer.Count-1) do
       begin
            objPeriodo := TPeriodos(ListPer.Objects[i]);
            if ObjPeriodo.TotGleba <> 0 then
            begin
              if cbunidade.ItemIndex <> 1 then
              begin
                 Cells[Col_Fixas+i,linhas] := CompleteString(Canvas,floattostrf(ObjPeriodo.TotGleba,ffnumber,12,2),ColWidths[Col_Fixas+i],false);
                 if tarea <> 0  then
                    Cells[Col_Fixas+i+ListPer.Count,linhas] := CompleteString(Canvas,floattostrf((ObjPeriodo.TotGleba/tarea),ffnumber,12,2),ColWidths[Col_Fixas+i],false)
              end
              else
              begin
                Cells[Col_Fixas+i,linhas] := CompleteString(Canvas,floattostrf(transfUnid(ObjPeriodo.TotGleba,true),ffnumber,12,2),ColWidths[Col_Fixas+i],false);
                if tarea <> 0  then
                   Cells[Col_Fixas+i+ListPer.Count,linhas] :=CompleteString(Canvas,floattostrf(transfUnid((ObjPeriodo.TotGleba/tarea),true),ffnumber,12,2),ColWidths[Col_Fixas+i],false);
              end;
              objPeriodo.total := objPeriodo.total + ObjPeriodo.TotGleba;
              ListPer.Objects[i] := ObjPeriodo;
            end;
       end;
       INC(linhas,1);

      end;
   end;

   Width  := 20;
   Height := (DefaultRowHeight * RowCount) + 10;

   i := 0;
   while (Top + Height + 10) > sbTotais.Top   do
   begin
      INC(i,1);
      Height := DefaultRowHeight * (RowCount-i);
   end;

 //  if (ListPer.Count-1 > 0) then
  // begin
   sbTotais.Panels.clear;
   sbTotais.Panels.Add;
               ///  2 representa a coluna fixa que entra
   for i := 0 to ((ListPer.Count-1)*2) + 2 do
       sbTotais.Panels.Add;
  // end;
   sbTotais.Left := Left;
   for i := 0 to (ColCount - 1) do
   begin
      Width := Width + ColWidths[i]+1;
     { if i < (Col_Fixas -2) then
      begin
         sbTotais.Left := sbTotais.Left + ColWidths[i]+1;
      end;}
   end;

   for i := 0 to Col_Fixas - 3  do
      sbTotais.Left := sbTotais.Left + ColWidths[i]+1;


   sbTotais.Top := Top + Height + 5;
   sbTotais.Width := 0;
   for i := 0 to (sbTotais.Panels.Count - 1) do
   begin
       sbTotais.Panels.Items[i].Width := ColWidths[(Col_Fixas-2)+i]+1;
       sbTotais.Width := sbTotais.Width + ColWidths[(Col_Fixas-2)+i]+1;
   end;

   if (TRIM(CbProduto.Items[cbProduto.ItemIndex]) = 'CACAU EM AMENDOAS') then
   begin
      sbTotais.Panels.Items[0].text  := CompleteString(Canvas,floattostrf(totplantas,ffnumber,9,0),ColWidths[(Col_Fixas-2)],false);
      sbTotais.Panels.Items[1].text  := CompleteString(Canvas,floattostrf(totArea,ffnumber,10,4),ColWidths[(Col_Fixas-1)],false);
   end;
   for i := 0 to ListPer.Count-1 do
   begin
      objPeriodo := TPeriodos(ListPer.Objects[i]);
      if cbunidade.ItemIndex <> 1 then
         sbTotais.Panels.Items[i+2].text  := CompleteString(Canvas,floattostrf(objPeriodo.total,ffnumber,12,2),ColWidths[(Col_Fixas+i)],false)
      else
         sbTotais.Panels.Items[i+2].text  := CompleteString(Canvas,floattostrf(transfUnid(objPeriodo.total,true),ffnumber,12,2),ColWidths[(Col_Fixas+i)],false);
   end;

   for i := 0 to ListPer.Count-1 do
   begin
      objPeriodo := TPeriodos(ListPer.Objects[i]);
      if totarea <> 0 then begin
      if cbunidade.ItemIndex <> 1 then
         sbTotais.Panels.Items[(ListPer.Count)+i+2].text  := CompleteString(Canvas,floattostrf(objPeriodo.total/totarea,ffnumber,12,2),ColWidths[(Col_Fixas+i)],false)
      else
         sbTotais.Panels.Items[(ListPer.Count)+i+2].text  := CompleteString(Canvas,floattostrf(transfUnid(objPeriodo.total,true)/totarea,ffnumber,12,2),ColWidths[(Col_Fixas+i)],false);
     end;
   end;

   enabled := true;
   visible := true;
   sbTotais.Visible := true;
   sbCabecalho.Visible := true;


end;
//Guia.Free;
Screen.Cursor := velhoCursor;

QrProdMensal.First;


end;

procedure TF_CompQuadras.cbSetoresEnter(Sender: TObject);
var
guarde : NovoObj;
begin
with Sender as TComboBox do
begin
   if (Items.Count > 0) then EXIT;
   dmadofinan.AtualQuery('SETORES');
   with dmadofinan.qrsetores do begin
     first;
     while not eof do
     begin
       guarde := NovoObj.Create;
       guarde.Cod := fieldbyName('COD').AsString;
       Items.AddObject(fieldbyName('COD').AsString+' ' + fieldbyName('DESCRI').asString,guarde);
       next;
     end;
   end;
end;

end;

procedure TF_CompQuadras.cbCentroEnter(Sender: TObject);
var
guarde : NovoObj;
tsetor : string;
//adoglebas : TAdoDataSet;
begin
if cbSetores.ItemIndex = -1 then
begin
   exit;
end;
dmadofinan.AtualQuery('GLEBAS');
with Sender as TComboBox do
begin
   if (Items.Count > 0) then EXIT;
   guarde := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]);
   tsetor := guarde.cod;
   dmadofinan.qrGlebas.Filter := 'SETOR = '''+tsetor+'''';
   dmadofinan.qrGlebas.Filtered := true;

   with dmadofinan.qrGlebas do begin
     while (not eof)   do
     begin
        if (fieldbyName('FIM').asDateTime > strtodate('01/01/1990')) then
         begin
           next;
           continue;
         end;

       guarde := NovoObj.Create;
       guarde.cod := fieldbyName('COD').AsString;
       Items.AddObject(fieldbyName('COD').AsString+' ' + fieldbyName('DESCRI').asString,guarde);
       next;
     end;
   end;
   dmadofinan.qrGlebas.Filtered := false;
end;
end;



procedure TF_CompQuadras.cbUnidadeChange(Sender: TObject);
var
ParaArroba : boolean;
lin,colun : integer;
begin
ParaArroba := false;
if (sgCompara.Visible = true) then
begin
   with Sender as TComboBox do if itemindex = 1 then ParaArroba := true;
   with sgCompara do
   begin
      Visible := false;
      for lin := 1 to RowCount-1 do
      begin
          for colun := Col_Fixas to ColCount-1 do
          begin
              if Cells[colun,lin] <> '' then
                 Cells[colun,lin] :=
                 completestring(Canvas,floattostrf(transfUnid(checkstrtofloat(Cells[colun,lin]),ParaArroba),ffnumber,12,2),ColWidths[Colun],false);
          end;
      end;
      sbTotais.Visible := false;
      for colun := 1 to (sbTotais.Panels.Count - 1) do
          sbTotais.Panels[colun].text :=
         completestring(Canvas,floattostrf(transfUnid(checkstrtofloat(sbTotais.Panels[colun].text),ParaArroba),ffnumber,12,2),ColWidths[2],false);
      visible := true;
      sbTotais.Visible := true;
   end;
end;
end;


procedure TF_CompQuadras.PageControl1Change(Sender: TObject);
var
i : integer;
ano : word;
begin
Chart1.Visible := false;
Chart2.Visible := false;
with Sender as TPageCOntrol do
  if (Uppercase(ActivePage.Name) = 'TSDETALHE') or (Uppercase(ActivePage.Name) = 'TSMENSAL') then
  begin
    if   (rbGlebas.Checked )  then
        ApronteQuadras(SgCompara.Row)
    else
       ApronteDetalhe(SgCompara.Row);
  end
  else
  if ActivePage.Name = 'TabSheet3' then
  begin
    if  sgCompara.RowCount > 0 then
    begin
      ano := yearof(dtData1.Date) - seAnos.Value + 1;
      Chart1.SeriesList[0].Clear;
     // Chart1.SeriesList.Items.HasZValues := true;
      Chart1.SeriesList[0].HasZValues := true;
      Chart1.SeriesList[0].StartZ := 1;
      if  Chart1.Title.Text.Count > 1 then
         Chart1.Title.Text.Delete(Chart1.Title.Text.Count-1);
      if rbQuadras.Checked then
         Chart1.Title.Text.Add('Quadra:'+sgCompara.Cells[1,sgCompara.Row])
      else
         Chart1.Title.Text.Add(sgCompara.Cells[1,sgCompara.Row]);
      for i := 0 to (seAnos.Value -1) do
      begin
        Chart1.SeriesList[0].AddXY(i,checkstrtofloat(sgCompara.Cells[seAnos.Value+i+Col_Fixas,sgCompara.Row]),'safra '+inttostr(ano+i),clRed);
        Chart1.SeriesList[0].AddXY(i+0.3,checkstrtofloat(sbTotais.Panels[Seanos.value+2+i].text),'',clBlue);
      end;
      Chart1.Visible := true;
    end;
  end
  else
  if ActivePage.Name = 'TabSheet4' then
  begin
     ApronteGrafico(SgCompara.Row);
  end
  else
  if (ActivePage.Name = 'TabSheet5') then
  begin
    if  (rbQuadras.Checked )  then
        CustoQuadras(SgCompara.Row)
    else
       exit;
   // else
   //    ApronteDetalhe(SgCompara.Row);
  end;




end;


procedure TF_CompQuadras.ApronteDetalhe(linhaGeral:integer);
var
ponto : Tpoint;
tprod, tsetor,tqua, tarea, tcampo, tano, tplantio : string;
j,i,ind1,colunas,linhas, nmeses, imaior : integer;
acum_perc, maior : double;
MesesAno, TotaisAno,MediaMeses : TStrings;
tdata ,inicio, fim: TDateTime;
Ano,MEs,Dia : Word;
DataMensal:TMeses;
ObjPeriodo : TPeriodos;
totprod : double;
begin

//if (rbGlebas.Checked ) then exit;

MesesAno := TStringList.Create;
TotaisAno := TStringList.Create;
MediaMeses := TStringList.Create;

if linhaGeral = -1 then
   LinhaGeral := sgCompara.Row;

if LinhaGeral = -1  then exit;


{if rbGlebas.Checked  then
   Col_Fixas := 4
else
   Col_Fixas := 3;}


tsetor := '';
if (cbSetores.ItemIndex > - 1)  then
  tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;


tprod := '';
if (cbProduto.ItemIndex > - 1)  then
  tprod := NovoObj(cbProduto.Items.Objects[cbProduto.ItemIndex]).cod
else
  begin
  ShowMessage('Produto Não Selecionao');
  //Screen.Cursor := velhoCursor;
  exit;
  end;


if rbQuadras.Checked then
begin
  tarea   := trim(sgCompara.Cells[3,LinhaGeral]);
  tqua    := copy(sgCompara.Cells[1,LinhaGeral],1,3);
  tplantio := trim(sgCompara.Cells[2,LinhaGeral]);
end
else
begin
  tarea   := trim(sgMeses.Cells[3,LinhaGeral]);
  tplantio   := trim(sgMeses.Cells[2,LinhaGeral]);
  tqua    := copy(sgMeses.Cells[1,LinhaGeral],1,3);
 // tplantio :=
end;

objPeriodo := TPeriodos(ListPer.Objects[0]);



inicio := objPeriodo.Data1;
objPeriodo := TPeriodos(ListPer.Objects[ListPer.Count-1]);

fim := objPeriodo.Data2;



nmeses := 0;

// totais ano

for i := 0 to ListPer.Count-1 do
begin
   objPeriodo := TPeriodos(ListPer.Objects[i]);
   tdata := objPeriodo.Data1;
   DecodeDate(tData,Ano,Mes,Dia);

   DataMensal := TMeses.Create;
   DataMensal.ano := Ano;
   DataMensal.mes := Mes;
   DataMensal.valormes := 0;
   DataMensal.Percmes := 0;

   TotaisAno.AddObject('P'+inttostr(integer(ano)),DataMensal);  // acumula

   DataMensal := TMeses.Create;
   DataMensal.ano := Ano;
   DataMensal.mes := Mes;
   DataMensal.valormes := 0;
   DataMensal.Percmes := 0;
   if rbQuadras.Checked then begin
     if sgCompara.Cells[Col_Fixas+i+ListPer.Count,LinhaGeral] <> '' then
      begin
        try
          DataMensal.valormes := checkstrtofloat(trim(sgCompara.Cells[Col_Fixas+i+ListPer.Count,LinhaGeral]));
        except
          DataMensal.valormes := 0;
        end;
     end;
   end
   else begin
      if sgMeses.Cells[Col_Fixas-1+i+ListPer.Count,LinhaGeral] <> '' then
      begin
        try
          DataMensal.valormes := checkstrtofloat(trim(sgMeses.Cells[Col_Fixas-1+i+ListPer.Count,LinhaGeral]));
        except
          DataMensal.valormes := 0;
        end;
      end;
   end;
   TotaisAno.AddObject('p'+inttostr(integer(ano)),DataMensal);
end;

While (not QrProdMensal2.Bof) and (QrProdMensal2.Recno <> 1)
  and (QrProdMensal2.FieldByName('QUA').Value >= tqua) do
  QrProdMensal2.Prior;

While (not QrProdMensal2.Eof) and (QrProdMensal2.FieldByName('QUA').Value < tqua) do
  QrProdMensal2.Next;


for i := 0 to ListPer.Count-1 do
begin
   objPeriodo := TPeriodos(ListPer.Objects[i]);
   tdata := objPeriodo.Data1;
   while tdata <= objPeriodo.Data2 do
   begin
      if i = 0 then INC(nmeses,1);
      DecodeDate(tData,Ano,Mes,Dia);
      DataMensal := TMeses.Create;
      DataMensal.ano := Ano;
      DataMensal.mes := Mes;
      DataMensal.valormes := 0;
      DataMensal.Percmes := 0;
      MesesAno.AddObject(inttostr(i)+inttostr(integer(mes)),DataMensal);
      if i = 0 then
      begin // para calculo das medias mensais
        DecodeDate(tData,Ano,Mes,Dia);
        DataMensal := TMeses.Create;
        DataMensal.ano := Ano;
        DataMensal.mes := Mes;
        DataMensal.valormes := 0;
        DataMensal.Percmes := 0;
        MediaMeses.AddObject(inttostr(nmeses-1),DataMensal);
      end;
      INC(Mes,1);
      IF Mes > 12 then
      begin
         Mes := 1;
         INC(Ano,1);
      end;
      tData := EncodeDate(Ano,Mes,1);
   end;

   While (not QrProdMensal2.Eof) and (QrProdMensal2.FieldByName('DATAP').Value < objPeriodo.Data1)
       and (QrProdMensal2.FieldByName('QUA').Value = tqua) do
     QrProdMensal2.Next;


   While (not QrProdMensal2.Eof) and (QrProdMensal2.FieldByName('DATAP').Value >= objPeriodo.Data1)
       and (QrProdMensal2.FieldByName('DATAP').Value <= objPeriodo.Data2)
        and (QrProdMensal2.FieldByName('QUA').Value = tqua)
       do
   begin
       DecodeDate(QrProdMensal2.FieldByName('DATAP').Value,Ano,Mes,Dia);
       ind1 := MesesAno.IndexOf(inttostr(i)+inttostr(integer(mes)));
       if ind1 > -1 then
       begin
          DataMensal := TMeses(MesesAno.Objects[ind1]);
          DataMensal.valormes := DataMensal.valormes + QrProdMensal2.FieldByName('TotQuant').Value;
          MesesAno.Objects[ind1] := DataMensal;
       end;
       QrProdMensal2.Next;
   end;
end;

totprod  := 0;
// soma os totais em kilos
for i := 0 to ListPer.Count-1 do
begin
   for j := 0 to (nmeses-1) do
   begin
     DataMensal := TMeses(MesesAno.Objects[(i*nmeses)+j]);
     TMeses(TotaisAno.Objects[i*2]).ValorMes := TMeses(TotaisAno.Objects[i*2]).ValorMes  + DAtaMensal.valormes;

     TMeses(MediaMeses.Objects[j]).valormes := TMeses(MediaMeses.Objects[j]).valormes + DAtaMensal.valormes;
     totprod := totProd + DAtaMensal.valormes;
   end;
end;




 //calcula as Percentagens
for i := 0 to ListPer.Count-1 do
begin
 if TMeses(TotaisAno.Objects[i*2]).ValorMes <> 0 then
 begin
   acum_perc := 100;
   maior := 0;
   imaior := -1;
   for j := 0 to (nmeses-1) do
   begin
     DataMensal := TMeses(MesesAno.Objects[(i*nmeses)+j]);
     tcampo := inttostr(integer(DataMensal.mes));
     ind1 := MesesAno.IndexOf(inttostr(i)+tcampo);
     if ind1 > -1 then
        begin
        if TMeses(MesesAno.Objects[ind1]).Valormes <> 0  then
        begin
           DataMensal.Percmes := ptround((DataMensal.valormes/TMeses(TotaisAno.Objects[i*2]).ValorMes)*100,2);
           if DataMensal.Percmes > maior then
           begin
              maior := DataMensal.Percmes;
              imaior := ind1;
           end;
           acum_perc := acum_perc - DAtaMensal.Percmes;
           MesesAno.Objects[ind1] := DataMensal;
        end;

     end;
   end;
   if imaior <> -1 then
   begin
      if (acum_perc > -0.2) and (acum_perc < 0.2) then
      begin
          Tmeses(MesesAno.Objects[iMaior]).PercMes := Tmeses(MesesAno.Objects[iMaior]).PercMes + acum_perc;
      end;
   end;
 end;
end;

 //calcula as Percentagens das Medias Mensais
acum_perc := 100;
maior := 0;
imaior := -1;
for j := 0 to (nmeses-1) do
begin
  DataMensal := TMeses(MediaMeses.Objects[j]);
//  tcampo := inttostr(integer(DataMensal.mes));
  if DataMensal.Valormes <> 0  then
  begin
    DataMensal.Percmes := ptround((DataMensal.valormes/totprod)*100,2);
    if DataMensal.Percmes > maior then
    begin
       maior := DataMensal.Percmes;
       imaior := j;
    end;
    acum_perc := acum_perc - DAtaMensal.Percmes;
    MediaMeses.Objects[j] := DataMensal;
  end;
end;
if imaior <> -1 then
begin
  if (acum_perc > -0.2) and (acum_perc < 0.2) then
   begin
      Tmeses(MediaMeses.Objects[iMaior]).PercMes := Tmeses(MediaMeses.Objects[iMaior]).PercMes + acum_perc;
   end;
end;




// monta sgmeses...
with SgMeses2 do
begin
   enabled := false;
   visible := false;
   Width  := 20;
   sbTotMeses2.Top := ( TabSheet1.Height - sbTotMeses2.Height - 12);
   sbTotMeses2.visible := false;
   ponto := GetAveCharSize(Canvas);
  ponto.X := 6;
   for ind1 := 0 to RowCount - 1 do
       Rows[ind1].Clear;
   for ind1 := 0 to ColCount - 1 do
       Cols[ind1].Clear;

   ColCount := nmeses + 4;  // data ,produto, entrega, fecha, saldo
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

   Cells[colunas,linhas] :=  ' Safra ';
   ColWidths[colunas] := 10 * ponto.x;
   INC(Colunas,1);

    Cells[colunas,linhas] :=  'Produção';
    ColWidths[colunas] := 12* ponto.x;
    INC(Colunas,1);

    if cbUnidade.ItemIndex <> 1 then
       Cells[colunas,linhas] :=  'Kgs/Ha'
    else
       Cells[colunas,linhas] :=  '  @/Ha';
    ColWidths[colunas] := 12* ponto.x;
    INC(Colunas,1);


  // produçao
   for i := 0 to (nmeses-1) do
   begin
        Cells[colunas,linhas] :=  MesLiteral(strtoint(trim(copy(MesesAno.Strings[i],2,2))));
        ColWidths[colunas] := 8* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
        INC(Colunas,1);
   end;

   colunas := FixedCols;

   linhas  := FixedRows;
   ind1 := 0;
   for i := 0 to ListPer.Count - 1  do
   begin
      if (RowCount-1) < linhas then  RowCount := Linhas + 1 ;
      objPeriodo := TPeriodos(ListPer.Objects[i]);
      DecodeDate(ObjPeriodo.Data1,Ano,Mes,dia);
      Cells[1,linhas] := inttostr(integer(ano));
      DataMensal := TMeses(TotaisAno.Objects[i*2]);
      if cbunidade.ItemIndex <> 1 then
         Cells[2,linhas] := CompleteString(Canvas,floattostrf(DataMensal.valormes,ffnumber,12,2),ColWidths[2],false)
      else
         Cells[2,linhas] := CompleteString(Canvas,floattostrf(transfUnid(DataMensal.valormes,true),ffnumber,12,2),ColWidths[2],false);


      DataMensal := TMeses(TotaisAno.Objects[(i*2)+1]);
     // if cbunidade.ItemIndex <> 1 then
      Cells[3,linhas] := CompleteString(Canvas,floattostrf(DataMensal.valormes,ffnumber,12,2),ColWidths[3],false);
     // else
      //    Cells[3,linhas] := CompleteString(Canvas,floattostrf(transfUnid(DataMensal.valormes,true),ffnumber,12,2),ColWidths[3],false);

      For j := 0 to (nmeses - 1) do
      begin
        DataMensal := TMeses(MesesAno.Objects[ind1+j]);
        if cbunidade.ItemIndex <> 1 then
          Cells[4+j,linhas] := CompleteString(Canvas,floattostrf(DataMensal.valormes,ffnumber,10,2),ColWidths[4+j],false)
        else
          Cells[4+j,linhas] := CompleteString(Canvas,floattostrf(transfUnid(DataMensal.valormes,true),ffnumber,10,2),ColWidths[4+j],false);
      end;
      ind1 := (i+1)*nmeses;
      INC(linhas,1);
   end;
  // Periodo da Media Mensal
   if ListPer.Count > 1 then // só calcula se for mais de 1 periodo
   begin
      if (RowCount-1) < linhas then  RowCount := Linhas + 1;
      Cells[1,linhas] := 'Media Anos';

      For j := 0 to (nmeses - 1) do
      begin
        DataMensal := TMeses(MediaMeses.Objects[j]);
        //totprod := totProd + DataMensal.valormes;
        if cbunidade.ItemIndex <> 1 then
          Cells[4+j,linhas] := CompleteString(Canvas,floattostrf(DataMensal.valormes/ListPer.Count,ffnumber,10,2),ColWidths[4+j],false)
        else
          Cells[4+j,linhas] := CompleteString(Canvas,floattostrf(transfUnid(DataMensal.valormes/ListPer.Count,true),ffnumber,10,2),ColWidths[4+j],false);
      end;
      // totprodmedia
      totprod := ptround(totprod/ListPer.Count,0);
      if cbunidade.ItemIndex <> 1 then
      begin
         Cells[2,linhas] := CompleteString(Canvas,floattostrf(totProd,ffnumber,10,2),ColWidths[2],false);
         if trim(tarea) <> '' then
            Cells[3,linhas] := CompleteString(Canvas,floattostrf(ptround(totProd/checkstrtofloat(tarea),2),ffnumber,10,2),ColWidths[2],false);
      end
      else
      begin
         Cells[2,linhas] := CompleteString(Canvas,floattostrf(transfUnid(totprod,true),ffnumber,10,2),ColWidths[2],false);
         if trim(tarea) <> '' then
             Cells[3,linhas] := CompleteString(Canvas,floattostrf(transfUnid(ptround(totProd/checkstrtofloat(tarea),2),true),ffnumber,10,2),ColWidths[3],false);
      end;
      INC(linhas,1);
      // Percentual da Média Mensal Distribuida
      if (RowCount-1) < linhas then
          RowCount := Linhas + 1 ;

      Cells[1,linhas] := 'Média '+ '(%)';
      Cells[2,linhas] := CompleteString(Canvas,floattostrf(100.00,ffnumber,10,2),ColWidths[2],false);
      For j := 0 to (nmeses -1)do
      begin
          DataMensal := TMeses(MediaMeses.Objects[j]);
          Cells[4+j,linhas] := CompleteString(Canvas,floattostrf(DataMensal.PercMes,ffnumber,10,2),ColWidths[4+j],false);
      end;
      INC(linhas,1);

   end
   else
   begin

   // fim
       // distribuicao da producao mensal
     ind1 := 0;
     for i := 0 to ListPer.Count - 1  do
     begin
       if (RowCount-1) < linhas then
          RowCount := Linhas + 1 ;
       objPeriodo := TPeriodos(ListPer.Objects[i]);
       DecodeDate(ObjPeriodo.Data1,Ano,Mes,dia);
       Cells[1,linhas] := inttostr(integer(ano))+ ' (%) ';
       Cells[2,linhas] := CompleteString(Canvas,floattostrf(100.00,ffnumber,10,2),ColWidths[2],false);
       For j := 0 to (nmeses -1)do
       begin
          DataMensal := TMeses(MesesAno.Objects[ind1+j]);
          Cells[4+j,linhas] := CompleteString(Canvas,floattostrf(DataMensal.PercMes,ffnumber,10,2),ColWidths[4+j],false);
       end;


       ind1 := (i+1)*nmeses;
       INC(linhas,1);

      end;
   end;


   Width  := 20;
   Height := DefaultRowHeight * (RowCount+1);

   i := 0;
   while (Top + Height ) > sbTotMeses.Top  do
   begin
      INC(i,1);
      Height := DefaultRowHeight * (RowCount-i);
   end;
   for i := 0 to (ColCount - 1) do
   begin
      Width := Width + ColWidths[i]+1;
   end;
   enabled := true;
   visible := true;
end;

MesesAno.Free;
TotaisAno.Free;
MediaMeses.Free;
end;


procedure TF_CompQuadras.ApronteGrafico(linhaGeral:integer);
const LitMes :array[1..12] of string = ('jan','fev','mar','abr','mai','jun',
                                       'jul','ago','set','out','nov','dez');
var
ponto : Tpoint;
tprod, tsetor,tqua, tarea, tcampo, tano , tgleba: string;
j,i,ind1,colunas,linhas, nmeses, imaior : integer;
acum_perc, maior : double;
MesesAno, TotaisAno : TStrings;
tdata ,inicio, fim: TDateTime;
Ano,MEs,Dia : Word;
DataMensal:TMeses;
ObjPeriodo : TPeriodos;
totproducao : double;
campo , campovalor : string;
str : string;
begin



MesesAno := TStringList.Create;
TotaisAno := TStringList.Create;

if linhaGeral = -1 then
   LinhaGeral := sgCompara.Row;

if LinhaGeral = -1  then exit;



tsetor := '';
if (cbSetores.ItemIndex > - 1)  then
  tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;
{else
  begin
  ShowMessage('Setor Não Selecionao');
//  Screen.Cursor := velhoCursor;
  exit;
  end; }


tprod := '';
if (cbProduto.ItemIndex > - 1)  then
  tprod := NovoObj(cbProduto.Items.Objects[cbProduto.ItemIndex]).cod
else
  begin
  ShowMessage('Produto Não Selecionao');
  //Screen.Cursor := velhoCursor;
  exit;
  end;

objPeriodo := TPeriodos(ListPer.Objects[0]);

inicio := objPeriodo.Data1;
objPeriodo := TPeriodos(ListPer.Objects[ListPer.Count-1]);

fim := objPeriodo.Data2;




if rbQuadras.Checked then
begin
   campovalor    := copy(sgCompara.Cells[1,LinhaGeral],1,3);
   campo := 'QUA';
   tarea   := sgCompara.Cells[2,LinhaGeral];
end
else if rbGlebas.Checked then
begin
 tarea   := sgCompara.Cells[3,LinhaGeral];
 campovalor    := copy(sgCompara.Cells[1,LinhaGeral],1,4);
 if tsetor = '' then
    tsetor := SetorAtual(campovalor);
 campo := 'GLEBA';
 with QrGlebasProdMensal do
 begin
    str := 'Select Glebas.Setor as Setor,Quadras.Gleba as Gleba,Datap,  sum(Quant_FR+QUANT_PA+QUANT_RI) as totQuant  FROM Produto'+
     ' LEFT OUTER JOIN  Quadras ON (PRODUTO.QUA = Quadras.QUA) '+
    'LEFT OUTER JOIN   Glebas ON (Quadras.Gleba = Glebas.Cod)'+
         ' where '+
         '  (PROD = '''+tprod+''')'+
         ' AND (glebas.SETOR = '''+tsetor+''')'+
        ' AND  (Quadras.Gleba = '''+campovalor+''')'+
       'and ( DTOS(DATAP) BETWEEN '''+formatdatetime('yyyymmdd',inicio)+''' and '+
      ''''+formatdatetime('yyyymmdd',fim)+''')'+
        ' and  (alltrim(DTOS(Quadras.fim)) = '''') AND (alltrim(DTOS(Glebas.fim)) = '''') '+
         ' group by glebas.setor,Quadras.Gleba,Datap '+
         ' order by glebas.setor,Quadras.Gleba,Datap ';
    QrGlebasProdMensal:=DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',QrGlebasProdMensal);
   First;
 end;
end
else if rbSetores.Checked then
begin
 tarea   := sgCompara.Cells[2,LinhaGeral];
 campovalor    := copy(sgCompara.Cells[1,LinhaGeral],1,2);
 campo := 'SETOR';
 with QrSetoresProdMensal do
 begin

    str :=   'Select Glebas.Setor as Setor,Datap,  sum(Quant_FR+QUANT_PA+QUANT_RI) as totQuant  FROM Produto,glebas,quadras '+
      //   ' LEFT OUTER JOIN   Quadras ON (PRODUTO.QUA = Quadras.QUA) '+
       //  ' LEFT OUTER JOIN   Glebas ON (Quadras.Gleba = Glebas.Cod) '+
         ' where '+
          '  (PRODUTO.QUA = Quadras.QUA) '+
        '  AND (Quadras.Gleba = Glebas.Cod) and '+
        '  (PROD = '''+tprod+''')'+
         ' AND (glebas.SETOR = '''+campovalor+''')'+
            ' and ( DTOS(DATAP) BETWEEN '''+formatdatetime('yyyymmdd',inicio)+''' and '+
          ''''+formatdatetime('yyyymmdd',fim)+''')'+
        ' and  (alltrim(DTOS(Quadras.fim)) = '''') AND (alltrim(DTOS(Glebas.fim)) = '''') '+
         ' group by glebas.setor,Datap '+
         ' order by glebas.setor,Datap ';
    QrSetoresProdMensal:=DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',QrSetoresProdMensal);
    First;
 end;
end;





// totais ano

for i := 0 to ListPer.Count-1 do
begin
   objPeriodo := TPeriodos(ListPer.Objects[i]);
   tdata := objPeriodo.Data1;
   DecodeDate(tData,Ano,Mes,Dia);
   DataMensal := TMeses.Create;
   DataMensal.ano := Ano;
   DataMensal.mes := Mes;
   DataMensal.valormes := 0;
   DataMensal.Percmes := 0;
   DataMensal.valormes := 0;

   TotaisAno.AddObject('P'+inttostr(integer(ano)),DataMensal);

   DataMensal := TMeses.Create;
   DataMensal.ano := Ano;
   DataMensal.mes := Mes;
   DataMensal.valormes := 0;
   DataMensal.Percmes := 0;
   TotaisAno.AddObject('p'+inttostr(integer(ano)),DataMensal);

end;

nmeses := 0;
for i := 0 to ListPer.Count-1 do
begin
   objPeriodo := TPeriodos(ListPer.Objects[i]);
   tdata := objPeriodo.Data1;
   while tdata <= objPeriodo.Data2 do
   begin
     if i = 0 then   INC(nmeses,1);
     DecodeDate(tData,Ano,Mes,Dia);
     DataMensal := TMeses.Create;
     DataMensal.ano := Ano;
     DataMensal.mes := Mes;
     DataMensal.valormes := 0;
     DataMensal.Percmes := 0;
     MesesAno.AddObject(inttostr(i)+inttostr(integer(mes)),DataMensal);
     INC(Mes,1);
     IF Mes > 12 then
     begin
        Mes := 1;
        INC(Ano,1);
     end;
     tData := EncodeDate(Ano,Mes,1);
   end;
end;

// adiona campo para média
nmeses := 0;
objPeriodo := TPeriodos(ListPer.Objects[0]);
tdata := objPeriodo.Data1;
while tdata <= objPeriodo.Data2 do
begin
  DecodeDate(tData,Ano,Mes,Dia);
  DataMensal := TMeses.Create;
  DataMensal.ano := Ano;
  DataMensal.mes := Mes;
  DataMensal.valormes := 0;
  DataMensal.Percmes := 0;
  MesesAno.AddObject('me'+inttostr(nmeses),DataMensal);
  INC(Mes,1);
  IF Mes > 12 then
  begin
     Mes := 1;
     INC(Ano,1);
  end;
  tData := EncodeDate(Ano,Mes,1);
  INC(nmeses,1);
end;







if rbQuadras.Checked then
begin
  While (not QrProdMensal.Bof) and (QrProdMensal.Recno <> 1)
    and (QrProdMensal.FieldByName(campo).Value >= campovalor) do
    QrProdMensal.Prior;

  While (not QrProdMensal.Eof) and (QrProdMensal.FieldByName(campo).Value < campovalor) do
    QrProdMensal.Next;


  for i := 0 to ListPer.Count-1 do
  begin
     objPeriodo := TPeriodos(ListPer.Objects[i]);
     {tdata := objPeriodo.Data1;
     while tdata <= objPeriodo.Data2 do
     begin
       if i = 0 then
          INC(nmeses,1);
       DecodeDate(tData,Ano,Mes,Dia);
       DataMensal := TMeses.Create;
       DataMensal.ano := Ano;
       DataMensal.mes := Mes;
       DataMensal.valormes := 0;
       DataMensal.Percmes := 0;
       MesesAno.AddObject(inttostr(i)+inttostr(integer(mes)),DataMensal);
       INC(Mes,1);
       IF Mes > 12 then
       begin
          Mes := 1;
          INC(Ano,1);
       end;
       tData := EncodeDate(Ano,Mes,1);
     end;}

     While (not QrProdMensal.Eof) and (QrProdMensal.FieldByName('DATAP').Value < objPeriodo.Data1)
       and (QrProdMensal.FieldByName(campo).Value = campovalor) do
       QrProdMensal.Next;


     While (not QrProdMensal.Eof) and (QrProdMensal.FieldByName('DATAP').Value >= objPeriodo.Data1)
       and (QrProdMensal.FieldByName('DATAP').Value <= objPeriodo.Data2)
        and (QrProdMensal.FieldByName(campo).Value = campovalor)
       do
     begin
       DecodeDate(QrProdMensal.FieldByName('DATAP').Value,Ano,Mes,Dia);
       ind1 := MesesAno.IndexOf(inttostr(i)+inttostr(integer(mes)));
       if ind1 > -1 then
       begin
          DataMensal := TMeses(MesesAno.Objects[ind1]);
          DataMensal.valormes := DataMensal.valormes + QrProdMensal.FieldByName('TotQuant').Value;
          MesesAno.Objects[ind1] := DataMensal;
       end;
       QrProdMensal.Next;
     end;
   end;
end
else  if rbGlebas.Checked then
begin
  for i := 0 to ListPer.Count-1 do
  begin
     objPeriodo := TPeriodos(ListPer.Objects[i]);
     {tdata := objPeriodo.Data1;
     while tdata <= objPeriodo.Data2 do
     begin
       if i = 0 then
          INC(nmeses,1);
       DecodeDate(tData,Ano,Mes,Dia);
       DataMensal := TMeses.Create;
       DataMensal.ano := Ano;
       DataMensal.mes := Mes;
       DataMensal.valormes := 0;
       DataMensal.Percmes := 0;
       MesesAno.AddObject(inttostr(i)+inttostr(integer(mes)),DataMensal);
       INC(Mes,1);
       IF Mes > 12 then
       begin
          Mes := 1;
          INC(Ano,1);
       end;
       tData := EncodeDate(Ano,Mes,1);
     end;}
     if qrGlebasProdMensal.RecordCount > 0 then
     begin
       While (not qrGlebasProdMensal.Eof) and (qrGlebasProdMensal.FieldByName('DATAP').Value < objPeriodo.Data1)
         and (qrGlebasProdMensal.FieldByName(campo).Value = campovalor) do
         qrGlebasProdMensal.Next;


        While (not qrGlebasProdMensal.Eof) and (qrGlebasProdMensal.FieldByName('DATAP').Value >= objPeriodo.Data1)
         and (qrGlebasProdMensal.FieldByName('DATAP').Value <= objPeriodo.Data2)
          and (qrGlebasProdMensal.FieldByName(campo).Value = campovalor)
         do
        begin
         DecodeDate(qrGlebasProdMensal.FieldByName('DATAP').Value,Ano,Mes,Dia);
         ind1 := MesesAno.IndexOf(inttostr(i)+inttostr(integer(mes)));
         if ind1 > -1 then
         begin
          DataMensal := TMeses(MesesAno.Objects[ind1]);
          DataMensal.valormes := DataMensal.valormes + qrGlebasProdMensal.FieldByName('TotQuant').Value;
          MesesAno.Objects[ind1] := DataMensal;
         end;
         qrGlebasProdMensal.Next;
       end;
     end;
  end;
  //qrGlebasProdMensal.active := false;
end
else  if rbSetores.Checked then
begin
  for i := 0 to ListPer.Count-1 do
  begin
     objPeriodo := TPeriodos(ListPer.Objects[i]);
     {tdata := objPeriodo.Data1;
     while tdata <= objPeriodo.Data2 do
     begin
       if i = 0 then
          INC(nmeses,1);
       DecodeDate(tData,Ano,Mes,Dia);
       DataMensal := TMeses.Create;
       DataMensal.ano := Ano;
       DataMensal.mes := Mes;
       DataMensal.valormes := 0;
       DataMensal.Percmes := 0;
       MesesAno.AddObject(inttostr(i)+inttostr(integer(mes)),DataMensal);
       INC(Mes,1);
       IF Mes > 12 then
       begin
          Mes := 1;
          INC(Ano,1);
       end;
       tData := EncodeDate(Ano,Mes,1);
     end;}

     While (not qrSetoresProdMensal.Eof) and (qrSetoresProdMensal.FieldByName('DATAP').Value < objPeriodo.Data1)
       and (qrSetoresProdMensal.FieldByName(campo).Value = campovalor) do
       qrSetoresProdMensal.Next;


     While (not qrSetoresProdMensal.Eof) and (qrSetoresProdMensal.FieldByName('DATAP').Value >= objPeriodo.Data1)
       and (qrSetoresProdMensal.FieldByName('DATAP').Value <= objPeriodo.Data2)
        and (qrSetoresProdMensal.FieldByName(campo).Value = campovalor)
       do
     begin
       DecodeDate(qrSetoresProdMensal.FieldByName('DATAP').Value,Ano,Mes,Dia);
       ind1 := MesesAno.IndexOf(inttostr(i)+inttostr(integer(mes)));
       if ind1 > -1 then
       begin
          DataMensal := TMeses(MesesAno.Objects[ind1]);
          DataMensal.valormes := DataMensal.valormes + qrSetoresProdMensal.FieldByName('TotQuant').Value;
          MesesAno.Objects[ind1] := DataMensal;
       end;
       qrSetoresProdMensal.Next;
     end;
  end;
 // qrSetoresProdMensal.active := false;
end;



// soma os totais
for i := 0 to ListPer.Count-1 do
begin
   for j := 0 to (nmeses-1) do
   begin
     DataMensal := TMeses(MesesAno.Objects[(i*nmeses)+j]);
     TMeses(TotaisAno.Objects[i*2]).ValorMes := TMeses(TotaisAno.Objects[i*2]).ValorMes  + DAtaMensal.valormes;
   end;
end;




 //calcula as Percentagens
for i := 0 to ListPer.Count-1 do
begin
 if TMeses(TotaisAno.Objects[i*2]).ValorMes <> 0 then
 begin
   acum_perc := 100;
   maior := 0;
   imaior := -1;
   for j := 0 to (nmeses-1) do
   begin
     DataMensal := TMeses(MesesAno.Objects[(i*nmeses)+j]);
     tcampo := inttostr(integer(DataMensal.mes));
     ind1 := MesesAno.IndexOf(inttostr(i)+tcampo);
     if ind1 > -1 then
        begin
        if TMeses(MesesAno.Objects[ind1]).Valormes <> 0  then
        begin
           DataMensal.Percmes := ptround((DataMensal.valormes/TMeses(TotaisAno.Objects[i*2]).ValorMes)*100,2);
           if DataMensal.Percmes > maior then
           begin
              maior := DataMensal.Percmes;
              imaior := ind1;
           end;
           acum_perc := acum_perc - DAtaMensal.Percmes;
           MesesAno.Objects[ind1] := DataMensal;
        end;

     end;
   end;
   if imaior <> -1 then
   begin
      if (acum_perc > -0.2) and (acum_perc < 0.2) then
      begin
          Tmeses(MesesAno.Objects[iMaior]).PercMes := Tmeses(MesesAno.Objects[iMaior]).PercMes + acum_perc;
      end;
   end;
 end;

end;

// calcula a media mensal
for i := 0 to ListPer.Count-1 do
begin
 for j := 0 to (nmeses-1) do
 begin
     DataMensal := TMeses(MesesAno.Objects[(i*nmeses)+j]);
  //   tcampo := inttostr(integer(DataMensal.mes));
     ind1 := MesesAno.IndexOf('me'+trim(inttostr(j)));
     if ind1 > -1 then
     begin
       TMeses(MesesAno.Objects[ind1]).valormes := TMeses(MesesAno.Objects[ind1]).valormes + DataMensal.valormes;
       TMeses(MesesAno.Objects[ind1]).Percmes := TMeses(MesesAno.Objects[ind1]).Percmes + DataMensal.Percmes;
     end;
 end;
end;

for j := 0 to (nmeses-1) do
begin
  ind1 := MesesAno.IndexOf('me'+trim(inttostr(j)));
  if ind1 > -1 then
  begin
    TMeses(MesesAno.Objects[ind1]).valormes := TMeses(MesesAno.Objects[ind1]).valormes/ListPer.Count;
    TMeses(MesesAno.Objects[ind1]).Percmes := TMeses(MesesAno.Objects[ind1]).Percmes/ListPer.Count;
  end;
end;



if  Chart2.Title.Text.Count > 1 then
    Chart2.Title.Text.Delete(Chart2.Title.Text.Count-1);
if (UPPERCASE(sbTipo.Caption) = 'NUM.ABSOLUTOS') then
begin
    Chart2.Title.Text[0] := 'Distribuição % da Produção no Periodo ';
    Chart2.LeftAxis.Title.Caption := 'Produção (%)';
end
else
begin
    Chart2.LeftAxis.Title.Caption  := 'Produção '+cbUnidade.Text;
    Chart2.Title.Text[0] := 'Distribuição da Produção no Periodo ';
end;
if rbQuadras.Checked then
   Chart2.Title.Text.Add('Quadra:'+sgCompara.Cells[1,LinhaGeral])
else
   Chart2.Title.Text.Add(sgCompara.Cells[1,LinhaGeral]);
//Chart2.TopAxis.Maximum := maior;
 totProducao := 0;
 for i := 0 to ListPer.Count - 1  do
 begin
    if  i > (Chart2.SeriesCount - 2) then break;
    ind1 := (i*nmeses);
    objPeriodo := TPeriodos(ListPer.Objects[i]);
    DecodeDate(ObjPeriodo.Data1,Ano,Mes,dia);
    tano := inttostr(integer(ano));
    DataMensal := TMeses(TotaisAno.Objects[i*2]);
    totproducao := totproducao + DataMensal.valormes;
    if cbunidade.ItemIndex <> 1 then
       tprod := CompleteString(Canvas,floattostrf(DataMensal.valormes,ffnumber,12,2),12,false)
    else
       tprod := CompleteString(Canvas,floattostrf(transfUnid(DataMensal.valormes,true),ffnumber,12,2),12,false);

    Chart2.SeriesList.Items[i].Title := 'Safra '+tano +'  Produção:'+tprod;
    Chart2.SeriesList.Items[i].Clear;
    Chart2.SeriesList.Items[i].HasZValues := true;
    Chart2.SeriesList.Items[i].StartZ := 1;

    for j := 0 to (nmeses - 1) do
    begin
       DataMensal := TMeses(MesesAno.Objects[ind1+j]);
       if (UPPERCASE(sbTipo.Caption) = 'NUM.ABSOLUTOS') then
           Chart2.SeriesList.Items[i].AddXY(j+2,DAtaMensal.percmes,LitMes[DataMensal.mes])
       else
       begin
          if cbunidade.ItemIndex <> 1 then
            Chart2.SeriesList.Items[i].AddXY(j+2,DAtaMensal.valormes,LitMes[DataMensal.mes])
          else
            Chart2.SeriesList.Items[i].AddXY(j+2,transfUnid(DAtaMensal.valormes,true),LitMes[DataMensal.mes])
       end;
    end;
     Chart2.SeriesList.Items[i].Active := true;
    Chart2.SeriesList.Items[i].Repaint;
 end;


 if (ListPer.Count - 1)  < (Chart2.SeriesCount - 1) then
 begin
   for i := (ListPer.Count - 1) + 1  to (Chart2.SeriesCount - 1) do
      Chart2.SeriesList.Items[i].Active := false;
 end;

 if (ListPer.Count > 1) and (trim(sbMedia.Caption) = 'S/Média')      then
 begin
   i := 0;
   totproducao := totproducao/ListPer.count;

   if cbunidade.ItemIndex <> 1 then
      tprod := CompleteString(Canvas,floattostrf(totproducao,ffnumber,12,2),12,false)
   else
      tprod := CompleteString(Canvas,floattostrf(transfUnid(totproducao,true),ffnumber,12,2),12,false);

   Chart2.SeriesList.Items[Chart2.SeriesList.Count -1].Title := 'Média '+'  Produção:'+tprod;
   Chart2.SeriesList.Items[Chart2.SeriesList.Count -1].Clear;
   Chart2.SeriesList.Items[Chart2.SeriesList.Count -1].HasZValues := true;
   Chart2.SeriesList.Items[Chart2.SeriesList.Count -1].StartZ := 1;
   for j := 0 to (nmeses - 1) do
   begin
       ind1 := MesesAno.IndexOf('me'+trim(inttostr(j)));
       //if ind1 = -1 then continue;
       DataMensal := TMeses(MesesAno.Objects[ind1]);
       if (UPPERCASE(sbTipo.Caption) = 'NUM.ABSOLUTOS') then
           Chart2.SeriesList.Items[Chart2.SeriesList.Count -1].AddXY(j+2,DAtaMensal.percmes,LitMes[DataMensal.mes])
       else
       begin
          if cbunidade.ItemIndex <> 1 then
            Chart2.SeriesList.Items[Chart2.SeriesList.Count -1].AddXY(j+2,DAtaMensal.valormes,LitMes[DataMensal.mes])
          else
            Chart2.SeriesList.Items[Chart2.SeriesList.Count -1].AddXY(j+2,transfUnid(DAtaMensal.valormes,true),LitMes[DataMensal.mes])
       end;
    end;
    Chart2.SeriesList.Items[Chart2.SeriesList.Count -1].Active := true;
    Chart2.SeriesList.Items[Chart2.SeriesList.Count -1].Repaint;
 end;




 Chart2.Visible := true;






MesesAno.Free;
TotaisAno.Free;
end;










procedure TF_CompQuadras.ApronteQuadras(linhaGeral:integer);
var
ponto : Tpoint;
tprod, tsetor,tgleba,  tcampo : string;
j,i,ind1,colunas,linhas, nmeses, COl_Fixa,imaior : integer;
acum_perc, maior : double;
tarea,totarea, tquant,totquant,totprod : double;
tplantas, totplantas : double;
tdata ,inicio, fim: TDateTime;
Ano,MEs,Dia : Word;
DataMensal:TMeses;
ObjPeriodo : TPeriodos;
MesesAno,MediaMeses : TStringList;

begin


if linhaGeral = -1 then
   LinhaGeral := sgCompara.Row;

if LinhaGeral = -1  then exit;

if rbGlebas.Checked = false then exit;

tsetor := '';
if (cbSetores.ItemIndex > - 1)  then
  tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;


tprod := '';
if (cbProduto.ItemIndex > - 1)  then
  tprod := NovoObj(cbProduto.Items.Objects[cbProduto.ItemIndex]).cod
else
  begin
  ShowMessage('Produto Não Selecionao');
  //Screen.Cursor := velhoCursor;
  exit;
  end;

MesesAno := TStringList.Create;

MediaMeses := TStringList.Create;


//tarea   := sgCompara.Cells[2,LinhaGeral];
tgleba    := copy(sgCompara.Cells[1,LinhaGeral],1,4);


objPeriodo := TPeriodos(ListPer.Objects[ListPer.Count-1]);

fim := objPeriodo.Data2;

inicio := objPeriodo.Data1;

nmeses := 0;



While (not QrProdMensal.Bof) and (QrProdMensal.Recno <> 1)
  and (QrProdMensal.FieldByName('GLEBA').Value >= tgleba) do
  QrProdMensal.Prior;

While (not QrProdMensal.Eof) and (QrProdMensal.FieldByName('GLEBA').Value < tgleba) do
  QrProdMensal.Next;

for i := 0 to ListPer.Count-1 do
begin
   objPeriodo := TPeriodos(ListPer.Objects[i]);
   tdata := objPeriodo.Data1;
   while tdata <= objPeriodo.Data2 do
   begin
      if i = 0 then INC(nmeses,1);
      DecodeDate(tData,Ano,Mes,Dia);
      DataMensal := TMeses.Create;
      DataMensal.ano := Ano;
      DataMensal.mes := Mes;
      DataMensal.valormes := 0;
      DataMensal.Percmes := 0;
      MesesAno.AddObject(inttostr(i)+inttostr(integer(mes)),DataMensal);
      if i = 0 then
      begin // para calculo das medias mensais
        DecodeDate(tData,Ano,Mes,Dia);
        DataMensal := TMeses.Create;
        DataMensal.ano := Ano;
        DataMensal.mes := Mes;
        DataMensal.valormes := 0;
        DataMensal.Percmes := 0;
        MediaMeses.AddObject(inttostr(nmeses-1),DataMensal);
      end;
      INC(Mes,1);
      IF Mes > 12 then
      begin
         Mes := 1;
         INC(Ano,1);
      end;
      tData := EncodeDate(Ano,Mes,1);
   end;


end;
with SgMesesPeriodo do
begin
  enabled := false;
  visible := false;
end;

with SgMeses do
begin
   totarea := 0;
   totPlantas := 0;
   enabled := false;
   visible := false;
   Width  := 20;
   sbCabMeses.visible := false;
   sbCabMeses.width := 0;
   sbCabMeses.Panels.Items[0].Width  := 0;
   sbCabMeses.Panels.Items[1].Width := 0;

   sbCabMeses.Left := Left;

   sbTotMeses.Top := ( TabSheet1.Height - sbTotMeses.Height - 12);
   sbTotMeses.visible := false;
   ponto := GetAveCharSize(Canvas);
   ponto.X := 6;
   for ind1 := 0 to RowCount - 1 do
       Rows[ind1].Clear;
   for ind1 := 0 to ColCount - 1 do
       Cols[ind1].Clear;

   if (TRIM(CbProduto.Items[cbProduto.ItemIndex]) = 'CACAU EM AMENDOAS') then
      col_fixa := 4
   else
       col_fixa := 3;

   ColCount := (2*ListPer.Count) + col_fixa;  //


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

   Cells[colunas,linhas] :=  'Quadras';

   ColWidths[colunas] := 20 * ponto.x;
   INC(Colunas,1);

   if (TRIM(CbProduto.Items[cbProduto.ItemIndex]) = 'CACAU EM AMENDOAS') then
   begin
      Cells[colunas,linhas] :=  'Plantio';
      ColWidths[colunas] := 9* ponto.x;
      INC(Colunas,1);
   end;

    Cells[colunas,linhas] :=  'Area(ha)';
    ColWidths[colunas] := 12* ponto.x;
    INC(Colunas,1);

   for i := 0 to (Colunas - 1) do
      sbCabMeses.Left := sbCabMeses.Left + ColWidths[i]+1;


   // produçao
   for i := 0 to ListPer.Count-1 do
   begin
        Cells[colunas,linhas] := completestring(Canvas,ListPer.Strings[i],ColWidths[Colunas],false);
        ColWidths[colunas] := 10* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
        sbCabMeses.Width := sbCabMeses.Width + ColWidths[colunas]+1;
        sbCabMeses.Panels.Items[0].Width := sbCabMeses.Panels.Items[0].Width + ColWidths[Colunas]+1;
        sbCabMeses.Panels.Items[1].Width := sbCabMeses.Panels.Items[1].Width + ColWidths[Colunas]+1;
        INC(Colunas,1);
   end;
   sbCabMeses.Panels.Items[0].Text := 'Produção';
   sbCabMeses.Panels.Items[0].Alignment := taCenter;
   if cbUnidade.ItemIndex <> -1 then
      sbCabMeses.Panels.Items[1].Text := LowerCase(cbUnidade.Items.Strings[cbUnidade.ItemIndex])+'/Ha'
   else
      sbCabMeses.Panels.Items[1].Text := 'Kgs/ha';

   sbCabMeses.Panels.Items[1].Alignment := taCenter;

       // produtividades
   for i := 0 to ListPer.Count-1 do
   begin
        Cells[colunas,linhas] := completestring(Canvas,ListPer.Strings[i],ColWidths[Colunas],false);
        ColWidths[colunas] := 10* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
        sbCabMeses.Width := sbCabMeses.Width + ColWidths[colunas]+1;
        INC(Colunas,1);
        objPeriodo := TPeriodos(ListPer.Objects[i]);
        objPeriodo.total := 0;
        ListPer.Objects[i] := ObjPeriodo;
   end;

   colunas := FixedCols;
   totarea := 0;
   totPlantas := 0;
//   QrGlebas.First;
   linhas  := FixedRows;
   i := -1;
   while not(QrProdMensal.Eof) and (QrProdMensal.FieldByName('GLEBA').Value = tgleba) do
   begin
     if (RowCount-1) < linhas then
        RowCount := Linhas + 1 ;
     //if i = 0 then
     Cells[1,linhas] := QrProdMensal.FieldByName('QUA').asString;
     tarea := 0;
     with QrAreas do
     begin
        Filter := '';
        Filter := '(QUA = '''+QrProdMensal.FieldByName('Qua').asString+''')';
        Filtered := true;
         if not eof then
            tarea := (( FieldByName('HA').asFloat * 10000) + (FieldByName('AIR').asFloat * 100) + FieldByName('CENT').asFloat ) / 10000;
        Filtered := false;
     end;
     tplantas := 0;
     if (TRIM(CbProduto.Items[cbProduto.ItemIndex]) = 'CACAU EM AMENDOAS') then
     with QrPLANTIO do
     begin
        Filter := '';
        Filter := '(QUA = '''+QrProdMensal.FieldByName('Qua').asString+''')';// AND '+
                     // '(CULTURA = ''  1'')';
        Filtered := true;
        while not eof do
        begin
           if FieldbyName('TIPOMOV').asString = 'E' then
              tplantas := tplantas + FieldbyName('QUANT').asFloat
            else
               tplantas := tplantas - FieldbyName('QUANT').asFloat;
            next;
        end;
        Filtered := false;
     end;
     if tPLantas <> 0 then
     begin
         totPLantas := totPLantas + tPLantas;
         Cells[2,linhas] :=  CompleteString(Canvas,floattostrf(tplantas,ffnumber,9,0),ColWidths[2],false);
     end;
     if tarea <> 0 then
     begin
         totarea := totarea + tarea;
         Cells[col_fixa-1,linhas] :=  CompleteString(Canvas,floattostrf(tarea,ffnumber,10,4),ColWidths[col_fixa-1],false);
     end;
     i := -1;
     while not(QrProdMensal.Eof) and (QrProdMensal.FieldByName('GLEBA').Value = tgleba) and
       (Cells[1,linhas] = QrProdMensal.FieldByName('QUA').asString)
      do
      begin
         INC(i,1);
         if i > (ListPer.Count-1) then
         begin
            QrProdMensal.Next;
            Continue;
         end;
         objPeriodo := TPeriodos(ListPer.Objects[i]);
         tquant := 0;
         while not(QrProdMensal.Eof) and (QrProdMensal.FieldByName('GLEBA').Value = tgleba) and
                 (Cells[1,linhas] = QrProdMensal.FieldByName('QUA').asString) and
                 (QrProdMensal.FieldByName('DATAP').asDateTime < objPeriodo.Data1) do
             QrProdMensal.Next;
         while not(QrProdMensal.Eof) and (QrProdMensal.FieldByName('GLEBA').Value = tgleba) and
                 (Cells[1,linhas] = QrProdMensal.FieldByName('QUA').asString) and
                 (QrProdMensal.FieldByName('DATAP').asDateTime >= objPeriodo.Data1) and
                 (QrProdMensal.FieldByName('DATAP').asDateTime <= objPeriodo.Data2)
         do
         begin
            if not QrProdMensal.FieldByName('TotQuant').isNull then
            begin
               tquant := tquant + QrProdMensal.FieldByName('TotQuant').asFloat;
               DecodeDate(QrProdMensal.FieldByName('DATAP').Value,Ano,Mes,Dia);
               ind1 := MesesAno.IndexOf(inttostr(i)+inttostr(integer(mes)));
               if ind1 > -1 then
               begin
                  DataMensal := TMeses(MesesAno.Objects[ind1]);
                  DataMensal.valormes := DataMensal.valormes + QrProdMensal.FieldByName('TotQuant').Value;
                  MesesAno.Objects[ind1] := DataMensal;
               end;
            end;
            QrProdMensal.Next;
         end;

         if tquant <> 0 then
         begin
            if cbunidade.ItemIndex <> 1 then
            begin
               Cells[col_fixa+i,linhas] := CompleteString(Canvas,floattostrf(tquant,ffnumber,10,2),ColWidths[col_fixa+i],false);
               if tarea <> 0  then
                  Cells[col_fixa+i+ListPer.Count,linhas] := CompleteString(Canvas,floattostrf((tquant/tarea),ffnumber,10,2),ColWidths[col_fixa+i],false)
            end
            else
            begin
               Cells[col_fixa+i,linhas] := CompleteString(Canvas,floattostrf(transfUnid(tquant,true),ffnumber,10,2),ColWidths[col_fixa+i],false);
               if tarea <> 0  then
                  Cells[col_fixa+i+ListPer.Count,linhas] :=CompleteString(Canvas,floattostrf((transfUnid(tquant,true)/tarea),ffnumber,10,2),ColWidths[col_fixa+i],false);
            end;
            objPeriodo.total := objPeriodo.total + tquant;
         end;
         ListPer.Objects[i] := ObjPeriodo;
      end;
      INC(linhas,1);
   end;

   Width  := 20;
   Height := (DefaultRowHeight * RowCount) + DefaultRowHeight;

   i := 0;
   if (Top + Height ) > sbTotMeses.Top then
       sbTotMeses.Top := (Top + Height )+ DefaultRowHeight;
   while (Top + Height ) > sbTotMeses.Top  do
   begin
      INC(i,1);
      Height := DefaultRowHeight * (RowCount-i);
   end;

 //  if (ListPer.Count-1 > 0) then
  // begin
   sbTotMeses.Panels.clear;
   for i := 1 to ((ListPer.Count)*2) + (Col_fixa - 2) do
       sbTotMeses.Panels.Add;
  // end;
   sbTotMeses.Left := sgMeses.Left;
   for i := 0 to (ColCount - 1) do
   begin
      Width := Width + ColWidths[i]+1;
      if i < ((col_fixa)-2) then
      begin
         sbTotMeses.Left := sbTotMeses.Left + ColWidths[i]+1;
      end;
   end;

   sbTotMeses.Top := Top + Height + 5;
   sbTotMeses.Width := 0;
   for i := 0 to (sbTotMeses.Panels.Count - 1) do
   begin
       sbTotMeses.Panels.Items[i].Width := ColWidths[(col_fixa-2)+i]+1;
       sbTotMeses.Width := sbTotMeses.Width + ColWidths[(col_fixa-2)+i]+1;
   end;
   sbTotMeses.Panels.Items[0].text  := CompleteString(Canvas,floattostrf(totArea,ffnumber,10,4),ColWidths[2],false);
   if (TRIM(CbProduto.Items[cbProduto.ItemIndex]) = 'CACAU EM AMENDOAS') then
   begin
      sbTotMeses.Panels.Items[0].text  := CompleteString(Canvas,floattostrf(totPLantas,ffnumber,9,0),ColWidths[2],false);
      sbTotMeses.Panels.Items[1].text  := CompleteString(Canvas,floattostrf(totArea,ffnumber,10,4),ColWidths[3],false);
   end;
   for i := 0 to ListPer.Count-1 do
   begin
      objPeriodo := TPeriodos(ListPer.Objects[i]);
      if cbunidade.ItemIndex <> 1 then
         sbTotMeses.Panels.Items[(col_fixa-3)+i+1].text  := CompleteString(Canvas,floattostrf(objPeriodo.total,ffnumber,10,2),ColWidths[COL_FIXA+I],false)
      else
         sbTotMeses.Panels.Items[(col_fixa-3)+i+1].text  := CompleteString(Canvas,floattostrf(transfUnid(objPeriodo.total,true),ffnumber,10,2),ColWidths[COL_FIXA+I],false);
   end;

   for i := 0 to ListPer.Count-1 do
   begin
      objPeriodo := TPeriodos(ListPer.Objects[i]);
      if totarea <> 0 then begin
      if cbunidade.ItemIndex <> 1 then
         sbTotMeses.Panels.Items[(col_fixa-3)+(ListPer.Count)+i+1].text  := CompleteString(Canvas,floattostrf(objPeriodo.total/totarea,ffnumber,10,2),ColWidths[COL_FIXA+I],false)
      else
         sbTotMeses.Panels.Items[(col_fixa-3)+(ListPer.Count)+i+1].text  := CompleteString(Canvas,floattostrf(transfUnid(objPeriodo.total/totarea,true),ffnumber,10,2),ColWidths[COL_FIXA+I],false);
     end;
   end;

   enabled := true;
   visible := true;
   sbTotMeses.Visible := true;
   sbCabMeses.Visible := true;
end;

/// Começa aqui o periodo

totprod  := 0;
// soma os totais em kilos
for i := 0 to ListPer.Count-1 do
begin
   for j := 0 to (nmeses-1) do
   begin
     DataMensal := TMeses(MesesAno.Objects[(i*nmeses)+j]);
     //TMeses(TotaisAno.Objects[i*2]).ValorMes := TMeses(TotaisAno.Objects[i*2]).ValorMes  + DAtaMensal.valormes;

     TMeses(MediaMeses.Objects[j]).valormes := TMeses(MediaMeses.Objects[j]).valormes + DAtaMensal.valormes;
     totprod := totProd + DAtaMensal.valormes;
   end;
end;
 //calcula as Percentagens das Medias Mensais
acum_perc := 100;
maior := 0;
imaior := -1;
for j := 0 to (nmeses-1) do
begin
  DataMensal := TMeses(MediaMeses.Objects[j]);
//  tcampo := inttostr(integer(DataMensal.mes));
  if DataMensal.Valormes <> 0  then
  begin
    DataMensal.Percmes := ptround((DataMensal.valormes/totprod)*100,2);
    if DataMensal.Percmes > maior then
    begin
       maior := DataMensal.Percmes;
       imaior := j;
    end;
    acum_perc := acum_perc - DAtaMensal.Percmes;
    MediaMeses.Objects[j] := DataMensal;
  end;
end;
if imaior <> -1 then
begin
  if (acum_perc > -0.2) and (acum_perc < 0.2) then
   begin
      Tmeses(MediaMeses.Objects[iMaior]).PercMes := Tmeses(MediaMeses.Objects[iMaior]).PercMes + acum_perc;
   end;
end;






with SgMesesPeriodo do
begin
top := sbTotMeses.Top + sbTotMeses.Height + 8;
left := sgmeses.Left;
for ind1 := 0 to RowCount - 1 do
       Rows[ind1].Clear;
for ind1 := 0 to ColCount - 1 do
     Cols[ind1].Clear;
   ColCount := nmeses + 4;  // data ,produto, entrega, fecha, saldo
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

   Cells[colunas,linhas] :=  ' Safra ';
   ColWidths[colunas] := 10 * ponto.x;
   INC(Colunas,1);
   Cells[colunas,linhas] :=  ' Producao ';
   ColWidths[colunas] := 10 * ponto.x;
   INC(Colunas,1);
   Cells[colunas,linhas] :=  trim(Lowercase(cbunidade.Text))+'/ha)' ;
   ColWidths[colunas] := 10 * ponto.x;
   INC(Colunas,1);
   for i := 0 to (nmeses-1) do
   begin
        Cells[colunas,linhas] :=  MesLiteral(strtoint(trim(copy(MesesAno.Strings[i],2,2))));
        ColWidths[colunas] := 8* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
        INC(Colunas,1);
   end;

   colunas := FixedCols;

   linhas  := FixedRows;
   ind1 := 0;
  for i := 0 to ListPer.Count - 1  do
  begin
    if (RowCount-1) < linhas then  RowCount := Linhas + 1 ;
    objPeriodo := TPeriodos(ListPer.Objects[i]);
    DecodeDate(ObjPeriodo.Data1,Ano,Mes,dia);
    Cells[1,linhas] := inttostr(integer(ano));
    totprod := 0;
    for j := 0 to (nmeses - 1) do
    begin
       DataMensal := TMeses(MesesAno.Objects[ind1+j]);
       totprod := totprod +  datamensal.valormes;
       if cbunidade.ItemIndex <> 1 then
          Cells[4+j,linhas] := CompleteString(Canvas,floattostrf(DataMensal.valormes,ffnumber,10,2),ColWidths[4+j],false)
       else
          Cells[4+j,linhas] := CompleteString(Canvas,floattostrf(transfUnid(DataMensal.valormes,true),ffnumber,10,2),ColWidths[4+j],false);
    end;
    if cbunidade.ItemIndex <> 1 then
       Cells[2,linhas] := CompleteString(Canvas,floattostrf(totprod,ffnumber,10,2),ColWidths[2],false)
    else
      Cells[2,linhas] := CompleteString(Canvas,floattostrf(transfUnid(totprod,true),ffnumber,10,2),ColWidths[2],false);

    if totarea <> 0 then
    begin
        if cbunidade.ItemIndex <> 1 then
           Cells[3,linhas] := CompleteString(Canvas,floattostrf(totprod/totarea,ffnumber,10,2),ColWidths[3],false)
        else
           Cells[3,linhas] := CompleteString(Canvas,floattostrf(transfUnid(totprod/totarea,true),ffnumber,10,2),ColWidths[3],false);

    end;
    ind1 := (i+1)*nmeses;
    INC(linhas,1);
  end;
  // Periodo da Media Mensal
  if ListPer.Count > 1 then // só calcula se for mais de 1 periodo
  begin
      if (RowCount-1) < linhas then  RowCount := Linhas + 1;
      Cells[1,linhas] := 'Media Anos';
      totprod := 0;
      for j := 0 to (nmeses - 1) do
      begin
        DataMensal := TMeses(MediaMeses.Objects[j]);
        totprod :=totProd+DataMensal.valormes;
        if cbunidade.ItemIndex <> 1 then
          Cells[4+j,linhas] := CompleteString(Canvas,floattostrf(DataMensal.valormes/ListPer.Count,ffnumber,10,2),ColWidths[4+j],false)
        else
          Cells[4+j,linhas] := CompleteString(Canvas,floattostrf(transfUnid(DataMensal.valormes/ListPer.Count,true),ffnumber,10,2),ColWidths[4+j],false);
      end;
      totprod := ptround(totprod/ListPer.Count,0);
      if cbunidade.ItemIndex <> 1 then
      begin
         Cells[2,linhas] := CompleteString(Canvas,floattostrf(totProd,ffnumber,10,2),ColWidths[2],false);
      end
      else
      begin
         Cells[2,linhas] := CompleteString(Canvas,floattostrf(transfUnid(totprod,true),ffnumber,10,2),ColWidths[2],false);
      end;
      if totarea <> 0 then
      begin
        if cbunidade.ItemIndex <> 1 then
           Cells[3,linhas] := CompleteString(Canvas,floattostrf(totprod/totarea,ffnumber,10,2),ColWidths[3],false)
        else
           Cells[3,linhas] := CompleteString(Canvas,floattostrf(transfUnid(totprod/totarea,true),ffnumber,10,2),ColWidths[3],false);
      end;
      INC(linhas,1);
      // Percentual da Média Mensal Distribuida
      if (RowCount-1) < linhas then
          RowCount := Linhas + 1 ;
      Cells[1,linhas] := 'Média '+ '(%)';
      Cells[2,linhas] := CompleteString(Canvas,floattostrf(100.00,ffnumber,10,2),ColWidths[2],false);
      For j := 0 to (nmeses -1)do
      begin
          DataMensal := TMeses(MediaMeses.Objects[j]);
          Cells[4+j,linhas] := CompleteString(Canvas,floattostrf(DataMensal.PercMes,ffnumber,10,2),ColWidths[4+j],false);
      end;
      INC(linhas,1);

   end;
   Height := (DefaultRowHeight * RowCount) + DefaultRowHeight;
   i := 0;
   Width := 10;
   for i := 0 to (ColCount - 1) do
   begin
      Width := Width + ColWidths[i]+1;
   end;
   enabled := true;
   visible := true;
end;

MesesAno.Free;
MediaMeses.Free;





end;


{procedure TF_CompQuadras.ApronteQuadras(linhaGeral:integer);
var
ponto : Tpoint;
tprod, tsetor,tgleba,  tcampo : string;
j,i,ind1,colunas,linhas, nmeses, COl_Fixa : integer;
tarea,totarea, tquant,totquant : double;
tplantas, totplantas : double;
tdata ,inicio, fim: TDateTime;
Ano,MEs,Dia : Word;
DataMensal:TMeses;
ObjPeriodo : TPeriodos;
begin


if linhaGeral = -1 then
   LinhaGeral := sgCompara.Row;

if LinhaGeral = -1  then exit;

if rbGlebas.Checked = false then exit;

tsetor := '';
if (cbSetores.ItemIndex > - 1)  then
  tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;


tprod := '';
if (cbProduto.ItemIndex > - 1)  then
  tprod := NovoObj(cbProduto.Items.Objects[cbProduto.ItemIndex]).cod
else
  begin
  ShowMessage('Produto Não Selecionao');
  //Screen.Cursor := velhoCursor;
  exit;
  end;



//tarea   := sgCompara.Cells[2,LinhaGeral];
tgleba    := copy(sgCompara.Cells[1,LinhaGeral],1,4);

objPeriodo := TPeriodos(ListPer.Objects[0]);

While (not QrProdMensal.Bof) and (QrProdMensal.Recno <> 1)
  and (QrProdMensal.FieldByName('GLEBA').Value >= tgleba) do
  QrProdMensal.Prior;

While (not QrProdMensal.Eof) and (QrProdMensal.FieldByName('GLEBA').Value < tgleba) do
  QrProdMensal.Next;





with SgMeses do
begin
   totarea := 0;
   totPlantas := 0;
   enabled := false;
   visible := false;
   Width  := 20;
   sbCabMeses.visible := false;
   sbCabMeses.width := 0;
   sbCabMeses.Panels.Items[0].Width  := 0;
   sbCabMeses.Panels.Items[1].Width := 0;

   sbCabMeses.Left := Left;

   sbTotMeses.Top := ( TabSheet1.Height - sbTotMeses.Height - 12);
   sbTotMeses.visible := false;
   ponto := GetAveCharSize(Canvas);
   for ind1 := 0 to RowCount - 1 do
       Rows[ind1].Clear;
   for ind1 := 0 to ColCount - 1 do
       Cols[ind1].Clear;

   if (CbProduto.Items[cbProduto.ItemIndex] = 'CACAU EM AMENDOAS') then
      col_fixa := 4
   else
       col_fixa := 3;

   ColCount := (2*ListPer.Count) + col_fixa;  // data ,produto, entrega, fecha, saldo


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

   Cells[colunas,linhas] :=  'Quadras';

   ColWidths[colunas] := 20 * ponto.x;
   INC(Colunas,1);

   if (CbProduto.Items[cbProduto.ItemIndex] = 'CACAU EM AMENDOAS') then
   begin
      Cells[colunas,linhas] :=  'Plantio';
      ColWidths[colunas] := 9* ponto.x;
      INC(Colunas,1);
   end;

    Cells[colunas,linhas] :=  'Area(ha)';
    ColWidths[colunas] := 12* ponto.x;
    INC(Colunas,1);

   for i := 0 to (Colunas - 1) do
      sbCabMeses.Left := sbCabMeses.Left + ColWidths[i]+1;


   // produçao
   for i := 0 to ListPer.Count-1 do
   begin
        Cells[colunas,linhas] := completestring(Canvas,ListPer.Strings[i],ColWidths[Colunas],false);
        ColWidths[colunas] := 10* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
        sbCabMeses.Width := sbCabMeses.Width + ColWidths[colunas]+1;
        sbCabMeses.Panels.Items[0].Width := sbCabMeses.Panels.Items[0].Width + ColWidths[Colunas]+1;
        sbCabMeses.Panels.Items[1].Width := sbCabMeses.Panels.Items[1].Width + ColWidths[Colunas]+1;
        INC(Colunas,1);
   end;
   sbCabMeses.Panels.Items[0].Text := 'Produção';
   sbCabMeses.Panels.Items[0].Alignment := taCenter;
   if cbUnidade.ItemIndex <> -1 then
      sbCabMeses.Panels.Items[1].Text := LowerCase(cbUnidade.Items.Strings[cbUnidade.ItemIndex])+'/Ha'
   else
      sbCabMeses.Panels.Items[1].Text := 'Kgs/ha';

   sbCabMeses.Panels.Items[1].Alignment := taCenter;

       // produtividades
   for i := 0 to ListPer.Count-1 do
   begin
        Cells[colunas,linhas] := completestring(Canvas,ListPer.Strings[i],ColWidths[Colunas],false);
        ColWidths[colunas] := 10* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
        sbCabMeses.Width := sbCabMeses.Width + ColWidths[colunas]+1;
        INC(Colunas,1);
        objPeriodo := TPeriodos(ListPer.Objects[i]);
        objPeriodo.total := 0;
        ListPer.Objects[i] := ObjPeriodo;
   end;

   colunas := FixedCols;
   totarea := 0;
   totPlantas := 0;
//   QrGlebas.First;
   linhas  := FixedRows;
   i := -1;
   while not(QrProdMensal.Eof) and (QrProdMensal.FieldByName('GLEBA').Value = tgleba) do
   begin
     if (RowCount-1) < linhas then
        RowCount := Linhas + 1 ;
     //if i = 0 then
     Cells[1,linhas] := QrProdMensal.FieldByName('QUA').asString;
     tarea := 0;
     with QrAreas do
     begin
         close;
         ParambyName('PQUA').asString := QrProdMensal.FieldByName('Qua').asString;
         Open;
         if not eof then
            tarea := (( FieldByName('HA').asFloat * 10000) + (FieldByName('AIR').asFloat * 100) + FieldByName('CENT').asFloat ) / 10000;
     end;
     tplantas := 0;
     if (CbProduto.Items[cbProduto.ItemIndex] = 'CACAU EM AMENDOAS') then
     with QrPLANTIO do
     begin
        close;
        ParambyName('PQUA').asString := QrProdMensal.FieldByName('Qua').asString;
        ParambyName('PCULTURA').asString := '  1';
        Open;
        while not eof do
        begin
           if FieldbyName('TIPOMOV').asString = 'E' then
              tplantas := tplantas + FieldbyName('QUANT').asFloat
            else
               tplantas := tplantas - FieldbyName('QUANT').asFloat;
            next;
        end;

     end;
     if tPLantas <> 0 then
     begin
         totPLantas := totPLantas + tPLantas;
         Cells[2,linhas] :=  CompleteString(Canvas,floattostrf(tplantas,ffnumber,9,0),ColWidths[2],false);
     end;
     if tarea <> 0 then
     begin
         totarea := totarea + tarea;
         Cells[col_fixa-1,linhas] :=  CompleteString(Canvas,floattostrf(tarea,ffnumber,10,4),ColWidths[col_fixa-1],false);
     end;
     i := -1;
     while not(QrProdMensal.Eof) and (QrProdMensal.FieldByName('GLEBA').Value = tgleba) and
       (Cells[1,linhas] = QrProdMensal.FieldByName('QUA').asString)
      do
      begin
         INC(i,1);
         if i > (ListPer.Count-1) then
         begin
            QrProdMensal.Next;
            Continue;
         end;
         objPeriodo := TPeriodos(ListPer.Objects[i]);
         tquant := 0;
         while not(QrProdMensal.Eof) and (QrProdMensal.FieldByName('GLEBA').Value = tgleba) and
                 (Cells[1,linhas] = QrProdMensal.FieldByName('QUA').asString) and
                 (QrProdMensal.FieldByName('DATAP').asDateTime < objPeriodo.Data1) do
             QrProdMensal.Next;
         while not(QrProdMensal.Eof) and (QrProdMensal.FieldByName('GLEBA').Value = tgleba) and
                 (Cells[1,linhas] = QrProdMensal.FieldByName('QUA').asString) and
                 (QrProdMensal.FieldByName('DATAP').asDateTime >= objPeriodo.Data1) and
                 (QrProdMensal.FieldByName('DATAP').asDateTime <= objPeriodo.Data2)
         do
         begin
            if not QrProdMensal.FieldByName('TotQuant').isNull then
               tquant := tquant + QrProdMensal.FieldByName('TotQuant').asFloat;
            QrProdMensal.Next;
         end;
         if tquant <> 0 then
         begin
            if cbunidade.ItemIndex <> 1 then
            begin
               Cells[col_fixa+i,linhas] := CompleteString(Canvas,floattostrf(tquant,ffnumber,10,2),ColWidths[col_fixa+i],false);
               if tarea <> 0  then
                  Cells[col_fixa+i+ListPer.Count,linhas] := CompleteString(Canvas,floattostrf((tquant/tarea),ffnumber,10,2),ColWidths[col_fixa+i],false)
            end
            else
            begin
               Cells[col_fixa+i,linhas] := CompleteString(Canvas,floattostrf(transfUnid(tquant,true),ffnumber,10,2),ColWidths[col_fixa+i],false);
               if tarea <> 0  then
                  Cells[col_fixa+i+ListPer.Count,linhas] :=CompleteString(Canvas,floattostrf((transfUnid(tquant,true)/tarea),ffnumber,10,2),ColWidths[col_fixa+i],false);
            end;
            objPeriodo.total := objPeriodo.total + tquant;
         end;
         ListPer.Objects[i] := ObjPeriodo;
      end;
      INC(linhas,1);
   end;

   Width  := 20;
   Height := (DefaultRowHeight * RowCount) + DefaultRowHeight;

   i := 0;
   if (Top + Height ) > sbTotMeses.Top then
       sbTotMeses.Top := (Top + Height )+ DefaultRowHeight;
   while (Top + Height ) > sbTotMeses.Top  do
   begin
      INC(i,1);
      Height := DefaultRowHeight * (RowCount-i);
   end;

 //  if (ListPer.Count-1 > 0) then
  // begin
   sbTotMeses.Panels.clear;
   for i := 1 to ((ListPer.Count)*2) + (Col_fixa - 2) do
       sbTotMeses.Panels.Add;
  // end;
   sbTotMeses.Left := sgMeses.Left;
   for i := 0 to (ColCount - 1) do
   begin
      Width := Width + ColWidths[i]+1;
      if i < ((col_fixa)-2) then
      begin
         sbTotMeses.Left := sbTotMeses.Left + ColWidths[i]+1;
      end;
   end;

   sbTotMeses.Top := Top + Height + 5;
   sbTotMeses.Width := 0;
   for i := 0 to (sbTotMeses.Panels.Count - 1) do
   begin
       sbTotMeses.Panels.Items[i].Width := ColWidths[(col_fixa-2)+i]+1;
       sbTotMeses.Width := sbTotMeses.Width + ColWidths[(col_fixa-2)+i]+1;
   end;
   sbTotMeses.Panels.Items[0].text  := CompleteString(Canvas,floattostrf(totArea,ffnumber,10,4),ColWidths[2],false);
   if (CbProduto.Items[cbProduto.ItemIndex] = 'CACAU EM AMENDOAS') then
   begin
      sbTotMeses.Panels.Items[0].text  := CompleteString(Canvas,floattostrf(totPLantas,ffnumber,9,0),ColWidths[2],false);
      sbTotMeses.Panels.Items[1].text  := CompleteString(Canvas,floattostrf(totArea,ffnumber,10,4),ColWidths[3],false);
   end;
   for i := 0 to ListPer.Count-1 do
   begin
      objPeriodo := TPeriodos(ListPer.Objects[i]);
      if cbunidade.ItemIndex <> 1 then
         sbTotMeses.Panels.Items[(col_fixa-3)+i+1].text  := CompleteString(Canvas,floattostrf(objPeriodo.total,ffnumber,10,2),ColWidths[COL_FIXA+I],false)
      else
         sbTotMeses.Panels.Items[(col_fixa-3)+i+1].text  := CompleteString(Canvas,floattostrf(transfUnid(objPeriodo.total,true),ffnumber,10,2),ColWidths[COL_FIXA+I],false);
   end;

   for i := 0 to ListPer.Count-1 do
   begin
      objPeriodo := TPeriodos(ListPer.Objects[i]);
      if totarea <> 0 then begin
      if cbunidade.ItemIndex <> 1 then
         sbTotMeses.Panels.Items[(col_fixa-3)+(ListPer.Count)+i+1].text  := CompleteString(Canvas,floattostrf(objPeriodo.total/totarea,ffnumber,10,2),ColWidths[COL_FIXA+I],false)
      else
         sbTotMeses.Panels.Items[(col_fixa-3)+(ListPer.Count)+i+1].text  := CompleteString(Canvas,floattostrf(transfUnid(objPeriodo.total,true)/totarea,ffnumber,10,2),ColWidths[COL_FIXA+I],false);
     end;
   end;

   enabled := true;
   visible := true;
   sbTotMeses.Visible := true;
   sbCabMeses.Visible := true;
end;

end;

 }




procedure TF_CompQuadras.CustoQuadras(linhaGeral:integer);
var
ponto : Tpoint;
tprod, tsetor,tgleba, tquadra, tcampo, tnum,tcodser : string;
j,i,ind1,colunas,linhas, nmeses, COl_Fixa ,indcusto: integer;

tvalor ,tquant: double;
tdata ,inicio, fim: TDateTime;
Ano,MEs,Dia : Word;
DataMensal:TMeses;
ObjPeriodo : TPeriodos;
oQuery : TAdoDataSet;
ListaCusto : TStrings;
//DataMensal : TMeses;
oInd : TCacau_Dolar;
oCusto : TObjCusto;
tpercrateio, ttotais, totaisdolar, totaisprod : array of double;
str : string;
begin

if ((dmadofinan.TabelasDBF.IndexOf('NOVACLTFOLHA')= -1) or (dmadofinan.TabelasDBF.IndexOf('MOVEST')= -1) or
     (dmadofinan.TabelasDBF.IndexOf('PRODUTO')= -1) ) then
begin
   ShowMessage('Indisponivel Nesse Nivel');
   exit;

end;

if linhaGeral = -1 then
   LinhaGeral := sgCompara.Row;

if LinhaGeral = -1  then exit;

if rbQuadras.Checked = false then exit;

tsetor := '';
if (cbSetores.ItemIndex > - 1)  then
  tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;


tprod := '';
if (cbProduto.ItemIndex > - 1)  then
  tprod := NovoObj(cbProduto.Items.Objects[cbProduto.ItemIndex]).cod
else
  begin
  ShowMessage('Produto Não Selecionao');
  //Screen.Cursor := velhoCursor;
  exit;
  end;

objPeriodo := TPeriodos(ListPer.Objects[0]);

tquadra    := copy(sgCompara.Cells[1,LinhaGeral],1,3);

tgleba := Gleba_Pela_Data(tquadra,objPeriodo.data1);//GlebaAtual(dmtrab,tquadra,objPeriodo.data1);

oInd := TCacau_Dolar.Create;
ListaCusto := TStringList.Create;
with ListaCusto as TStringList do
   sorted := true;

{str := 'Select Qua ,Datap,  sum(Quant_FR+QUANT_RI) as tquant ,SUM( QUANT_PA) as tparc  FROM Produto'+
     ' where '+
      '  (PROD = '''+tprod+''')'+
     ' and (GLEBA = '''+tgleba+''')'+
     'and ( DTOS(DATAP) BETWEEN '''+formatdatetime('yyyymmdd',TPeriodos(ListPer.Objects[I]).data1)+''' and '+
      ''''+formatdatetime('yyyymmdd',TPeriodos(ListPer.Objects[I]).data2)+''')'+
     ' group by Qua,Datap';

QueryCusto := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',QueryCusto);
 }

with QueryCusto do
begin
   for i := 0 to ListPer.Count - 1 do
   begin
     str := 'Select Qua ,Datap,  sum(Quant_FR+QUANT_RI) as tquant ,SUM( QUANT_PA) as tparc  FROM Produto'+
     ' where '+
      '  (PROD = '''+tprod+''')'+
     ' and (GLEBA = '''+tgleba+''')'+
     'and ( DTOS(DATAP) BETWEEN '''+formatdatetime('yyyymmdd',TPeriodos(ListPer.Objects[I]).data1)+''' and '+
      ''''+formatdatetime('yyyymmdd',TPeriodos(ListPer.Objects[I]).data2)+''')'+
     ' group by Qua,Datap';

     QueryCusto := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',QueryCusto);

     if recordcount < 1 then
        continue;

     if (recordCount = 1) and (FieldbyName('tquant').asFloat= 0)  then  continue;

     first;
     if FieldbyName('DATAP').isnull then
        continue;
     oind.Cacau_Dolar(FieldbyName('DATAP').asDateTime);
     while not eof do
     begin
        if FieldbyName('DATAP').isnull then
        begin
          Next;
          continue;
        end;
        if formatDateTime('yyyymm',oind.data) <> formatDateTime('yyyymm',FieldbyName('DATAP').asDateTime) then
               oind.Cacau_Dolar(FieldbyName('DATAP').asDateTime);

        indcusto := ListaCusto.IndexOf('       '+' '+' ');
        if indcusto = -1 then
        begin
            oCusto := TobjCusto.create;
            SetLength(oCusto.valor,ListPer.Count);
            ListaCusto.AddObject('       '+' '+' ',oCusto);
            indcusto := ListaCusto.IndexOf('       '+' '+' ');
        end;

        tquant   := FieldbyName('tquant').asFloat;
        tvalor   := ptRound(tquant * oind.Cacau,2);

        if fieldbyname('QUA').asString <> tquadra then
        begin
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratQUANT := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratquant +
                      tquant;
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratcacau := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratcacau +
                   oInd.ValoremCacau(tvalor);
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratdolar := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratdolar +
                   oInd.ValoremDolar(tvalor);

        end
        else
        begin
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].valor :=
             TObjCusto(ListaCusto.Objects[indcusto]).valor[i].valor + tvalor;
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].QUANT :=
            TObjCusto(ListaCusto.Objects[indcusto]).valor[i].quant +
                     tquant;
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].cacau :=
             TObjCusto(ListaCusto.Objects[indcusto]).valor[i].cacau +
                   oInd.ValoremCacau(tvalor);
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].dolar :=
             TObjCusto(ListaCusto.Objects[indcusto]).valor[i].dolar +
                   oInd.ValoremDolar(tvalor);

        end;

        Next;
     end;
   end;
   active := false;
end;

oQuery := TAdoDataSet.Create(self);

with oQuery do
begin
   for i := 0 to ListPer.Count - 1 do
   begin
     str :=  'SELECT SETOR,CENTRO,QUADRA,DATA, NUM_MOD,CODSER, SUM(SALARIO) as tsaL ,SUM(VLR_HXA) as thxa, SUM(VLR_HXN) as tHXN,  SUM(VLR_HXS) as thxs , SUM(SALFAM) tsalfam, SUM(INSS) as tinss,'+
      ' SUM(QUANT) as QrQuant, SUM(EDUC) as teduc, SUM(TERC) as tTerc, SUM(FGTS) as tfgts , '+
      ' SUM(FGTS_FE) as tfgts_fe, SUM(FERIAS) as tferias, SUM(DECIMO) as tdecimo, SUM(FGTS_DEC) as tfgts_dec '+
      '  FROM NOVACLTFOLHA as CLTFOLHA'+
      ' where '+
           ' ( DTOS(DATA) <= '''+formatdatetime('yyyymmdd',TPeriodos(ListPer.Objects[I]).data2)+''') and '+
              '( DTOS(DATA) >= '''+formatdatetime('yyyymmdd',TPeriodos(ListPer.Objects[I]).data1)+''')'+
           ' and (CENTRO = '''+tgleba+''')';
     if (tquadra <> '') then
      str := str +  ' and (QUADRA = '''+tquadra+''')';
      str := str +       ' group by Setor,Centro,QUADRA,Num_mod,CodSer,DATA'+
          ' order by Setor,Centro,QUADRA,Num_mod,Codser,DATA';
     oQuery := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',oQuery);
     if recordCount < 1 then  continue;
     if (recordCount = 1) and ((oQuery.FieldbyName('tSAL').asFloat +
           oQuery.FieldbyName('tHXA').asFloat+oQuery.FieldbyName('tHXN').asFloat+
           oQuery.FieldbyName('tHXS').asFloat)= 0)  then  continue;
     first;
     oind.Cacau_Dolar(FieldbyName('DATA').asDateTime);
     while not eof do
     begin
        if ModeloProduto(FieldbyName('NUM_MOD').asString) <> tprod then
        begin
           next;
           continue;
        end;
        if (trim(ModeloNatureza(FieldbyName('NUM_MOD').asString)) = 'CUST.PARCEIRO') then
        begin
           next;
           continue;
        end;
        if formatDateTime('yyyymm',oind.data) <> formatDateTime('yyyymm',FieldbyName('DATA').asDateTime) then
               oind.Cacau_Dolar(FieldbyName('DATA').asDateTime);

        indcusto := ListaCusto.IndexOf(FieldbyName('NUM_MOD').asString+FieldbyName('CODSER').asString+'A'+'1');
        if indcusto = -1 then
        begin
            oCusto := TobjCusto.create;
            SetLength(oCusto.valor,ListPer.Count);
            ListaCusto.AddObject(FieldbyName('NUM_MOD').asString+FieldbyName('CODSER').asString+'A'+'1',oCusto);
            indCusto := ListaCusto.IndexOf(FieldbyName('NUM_MOD').asString+FieldbyName('CODSER').asString+'A'+'1');
        end;

        tvalor   := oQuery.FieldbyName('tSAL').asFloat +
           oQuery.FieldbyName('tHXA').asFloat+oQuery.FieldbyName('tHXN').asFloat+
           oQuery.FieldbyName('tHXS').asFloat +  oQuery.FieldbyName('tfgts').asFloat +
           oQuery.FieldbyName('tferias').asFloat +  oQuery.FieldbyName('tfgts_fe').asFloat +
            oQuery.FieldbyName('tdecimo').asFloat +  oQuery.FieldbyName('tfgts_dec').asFloat +
            oQuery.FieldbyName('teduc').asFloat +  oQuery.FieldbyName('tterc').asFloat;


        if fieldbyname('QUADRA').asString = '' then
        begin
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratvalor := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratvalor + tvalor;
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratQUANT := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratquant +
                      oQuery.FieldbyName('qrquant').asFloat;
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratcacau := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratcacau +
                   oInd.ValoremCacau(tvalor);
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratdolar := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratdolar +
                   oInd.ValoremDolar(tvalor);


        end
        else
        begin
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].valor := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].valor + tvalor;
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].QUANT := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].quant +
                      oQuery.FieldbyName('qrquant').asFloat;
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].cacau := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].cacau +
                   oInd.ValoremCacau(tvalor);
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].dolar := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].dolar +
                   oInd.ValoremDolar(tvalor);

        end;

        oquery.Next;
     end;
   end;
 end;

  // Insumos do Estoque (tipo = 2)
oQuery := TAdoDataSet.Create(self);
//oQuery := TQuery.Create(self);
with oQuery do
begin
   //active := false;
   for i := 0 to ListPer.Count - 1 do
   begin
      str :=
       'SELECT QUADRA,DATA,NUM_MOD,CODSER, SUM(VLR_FR) as tval, SUM(QUANT_FR) as tquant '+
       '  FROM MOVEST '+
      ' where '+
           ' ( DTOS(DATA) <= '''+formatdatetime('yyyymmdd',TPeriodos(ListPer.Objects[I]).data2)+''') and '+
              '( DTOS(DATA) >= '''+formatdatetime('yyyymmdd',TPeriodos(ListPer.Objects[I]).data1)+''')'+
             ' and ( TIPO = ''S'') '+
             ' and ( TIPO2 = '''') '+
           ' and (GLEBA = '''+tgleba+''')';
     if (tquadra <> '') then
      str := str +  ' and (QUADRA = '''+tquadra+''')';
      str := str +       ' group by Setor,Centro,QUADRA,Num_mod,CodSer,DATA';

     oQuery := DevolveQuery(str,dmadofinan.PATH_ESCRITOR,'',oQuery);

     if recordCount < 1 then
        continue;
     if (recordCount = 1) and (fieldbyname('tval').asfloat = 0) and (fieldbyname('tquant').asfloat = 0) then
        continue;
     first;
     oind.Cacau_Dolar(FieldbyName('DATA').asDateTime);
     while not eof do
     begin
        if ModeloProduto(FieldbyName('NUM_MOD').asString) <> tprod then
        begin
           next;
           continue;
        end;
        if (trim(ModeloNatureza(FieldbyName('NUM_MOD').asString)) = 'CUST.PARCEIRO') then
        begin
           next;
           continue;
        end;
        if formatDateTime('yyyymm',oind.data) <> formatDateTime('yyyymm',FieldbyName('DATA').asDateTime) then
               oind.Cacau_Dolar(FieldbyName('DATA').asDateTime);

        indcusto := ListaCusto.IndexOf(FieldbyName('NUM_MOD').asString+FieldbyName('CODSER').asString+'B'+'1');
        if indcusto = -1 then
        begin
            oCusto := TobjCusto.create;
            SetLength(oCusto.valor,ListPer.Count);
            ListaCusto.AddObject(FieldbyName('NUM_MOD').asString+FieldbyName('CODSER').asString+'B'+'1',oCusto);
            indcusto := ListaCusto.IndexOf(FieldbyName('NUM_MOD').asString+FieldbyName('CODSER').asString+'B'+'1');
        end;

        tvalor   := oQuery.FieldbyName('tval').asFloat;

        if fieldbyname('QUADRA').asString = '' then
        begin
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratvalor := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratvalor + tvalor;
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratQUANT := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratquant +
                      oQuery.FieldbyName('tquant').asFloat;
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratcacau := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratcacau +
                   oInd.ValoremCacau(tvalor);
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratdolar := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratdolar +
                   oInd.ValoremDolar(tvalor);


        end
        else
        begin
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].valor := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].valor + tvalor;
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].QUANT := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].quant +
                      oQuery.FieldbyName('tquant').asFloat;
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].cacau := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].cacau +
                   oInd.ValoremCacau(tvalor);
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].dolar := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].dolar +
                   oInd.ValoremDolar(tvalor);

        end;
        oquery.Next;
     end;
   end;

 end;
oQuery := TAdoDataSet.Create(self);
with oQuery do
begin

   for i := 0 to ListPer.Count - 1 do
   begin
     str :=
       'SELECT QUADRA,NUM_MOD,CODSER,ICODSER,DATA, SUM(VALOR) as tval '+
       '  FROM CTACENTR '+
      ' where '+
           ' ( DTOS(DATA) <= '''+formatdatetime('yyyymmdd',TPeriodos(ListPer.Objects[I]).data2)+''') and '+
              '( DTOS(DATA) >= '''+formatdatetime('yyyymmdd',TPeriodos(ListPer.Objects[I]).data1)+''')'+
             ' and ( DBCR = ''D'') '+
           ' and (GLEBA = '''+tgleba+''')';
     if (tquadra <> '') then
      str := str +  ' and (QUADRA = '''+tquadra+''')';
      str := str +       ' group by QUADRA,Num_mod,CodSer,ICODSER,DATA';

     oQuery := DevolveQuery(str,dmadofinan.PATH_ESCRITOR,'',oQuery);

     if recordCount < 1 then
        continue;
     if (recordCount = 1) and (fieldbyname('tval').asfloat = 0) then
        continue;
     first;
     oind.Cacau_Dolar(FieldbyName('DATA').asDateTime);
     while not eof do
     begin
        if ModeloProduto(FieldbyName('NUM_MOD').asString) <> tprod then
        begin
           next;
           continue;
        end;
        if (trim(ModeloNatureza(FieldbyName('NUM_MOD').asString)) = 'CUST.PARCEIRO') then
        begin
           next;
           continue;
        end;
        if formatDateTime('yyyymm',oind.data) <> formatDateTime('yyyymm',FieldbyName('DATA').asDateTime) then
               oind.Cacau_Dolar(FieldbyName('DATA').asDateTime);

        indcusto := ListaCusto.IndexOf(FieldbyName('NUM_MOD').asString+FieldbyName('CODSER').asString+'C'+trim(fieldbyName('ICODSER').asstring));
        if indcusto = -1 then
        begin
            oCusto := TobjCusto.create;
            SetLength(oCusto.valor,ListPer.Count);
            ListaCusto.AddObject(FieldbyName('NUM_MOD').asString+FieldbyName('CODSER').asString+'C'+trim(fieldbyName('ICODSER').asstring),oCusto);
            indcusto := ListaCusto.IndexOf(FieldbyName('NUM_MOD').asString+FieldbyName('CODSER').asString+'C'+trim(fieldbyName('ICODSER').asstring));
        end;

        tvalor   := oQuery.FieldbyName('tval').asFloat;

        if fieldbyname('QUADRA').asString = '' then
        begin
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratvalor := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratvalor + tvalor;
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratcacau := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratcacau +
                   oInd.ValoremCacau(tvalor);
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratdolar := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].ratdolar +
                   oInd.ValoremDolar(tvalor);


        end
        else
        begin
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].valor := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].valor + tvalor;
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].cacau := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].cacau +
                   oInd.ValoremCacau(tvalor);
          TObjCusto(ListaCusto.Objects[indcusto]).valor[i].dolar := TObjCusto(ListaCusto.Objects[indcusto]).valor[i].dolar +
                   oInd.ValoremDolar(tvalor);

        end;
        oquery.Next;
     end;
   end;
   active := false;
 end;
 oQuery.Destroy;

SetLength(tpercrateio,ListPer.Count);
SetLength(ttotais,ListPer.Count);
SetLength(totaisdolar,ListPer.Count);
SetLength(totaisprod,ListPer.Count);
//scroolBox3.enabled := false;
scrollBox3.visible := false;
with SgCustos do
begin
   Width  := 20;
   CabCustos.visible := false;
   CabCustos.width := 0;
   CabCustos.Panels.Items[0].Width  := 0;
   CabCustos.Panels.Items[1].Width := 0;
   CabCustos.Panels.Items[2].Width := 0;

   CabCustos.Left := Left;

  // TotaisCustos.Top := ( TabSheet1.Height - TotaisCustos.Height - 12);
  // TotaisCustos.visible := false;
   ponto := GetAveCharSize(Canvas);
   ponto.X := 6;
   for ind1 := 0 to RowCount - 1 do
       Rows[ind1].Clear;
   for ind1 := 0 to ColCount - 1 do
       Cols[ind1].Clear;

   //if (CbProduto.Items[cbProduto.ItemIndex] = 'CACAU EM AMENDOAS') then
    col_fixa := 4;
 //  else
   //    col_fixa := 3;

   ColCount := (3*ListPer.Count) + col_fixa;  // data ,produto, entrega, fecha, saldo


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

   Cells[colunas,linhas] :=  'Modelo';

   ColWidths[colunas] := 17 * ponto.x;
   INC(Colunas,1);

{   if (CbProduto.Items[cbProduto.ItemIndex] = 'CACAU EM AMENDOAS') then
   begin
      Cells[colunas,linhas] :=  'Plantio';
      ColWidths[colunas] := 9* ponto.x;
      INC(Colunas,1);
   end;}

    Cells[colunas,linhas] :=  'Eventos ';
    ColWidths[colunas] := 28* ponto.x;
    INC(Colunas,1);

    Cells[colunas,linhas] :=  'Tipo ';
    ColWidths[colunas] := 6* ponto.x;
    INC(Colunas,1);


   for i := 0 to (Colunas - 1) do
      CabCustos.Left := CabCustos.Left + ColWidths[i]+1;

   CabCustos.Left := CabCustos.Left + 2;

   for i := 0 to ListPer.Count-1 do
   begin
      Cells[colunas,linhas] := completestring(Canvas,ListPer.Strings[i],ColWidths[Colunas],false);
      ColWidths[colunas] := 9* ponto.x;
      CabCustos.Width := CabCustos.Width + ColWidths[colunas]+1;
      CabCustos.Panels.Items[0].Width := CabCustos.Panels.Items[0].Width + ColWidths[Colunas]+1;
     //
     // CabCustos.Panels.Items[2].Width := CabCustos.Panels.Items[2].Width + ColWidths[Colunas]+1;
      INC(Colunas,1);
   end;

   CabCustos.Panels.Items[0].Text := ' Resultado (R$) ';
   CabCustos.Panels.Items[0].Alignment := taCenter;



       // dolar
   for i := 0 to ListPer.Count-1 do
   begin
        Cells[colunas,linhas] := completestring(Canvas,ListPer.Strings[i],ColWidths[Colunas],false);
        ColWidths[colunas] := 8* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
        CabCustos.Width := CabCustos.Width + ColWidths[colunas]+1;
        CabCustos.Panels.Items[1].Width := CabCustos.Panels.Items[1].Width + ColWidths[Colunas]+1;
        INC(Colunas,1);
        objPeriodo := TPeriodos(ListPer.Objects[i]);
        objPeriodo.total := 0;
        ListPer.Objects[i] := ObjPeriodo;
   end;
      // cacau
   for i := 0 to ListPer.Count-1 do
   begin
        Cells[colunas,linhas] := completestring(Canvas,ListPer.Strings[i],ColWidths[Colunas],false);
        ColWidths[colunas] := 8* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
        CabCustos.Width := CabCustos.Width + ColWidths[colunas]+1;
        CabCustos.Panels.Items[2].Width := CabCustos.Panels.Items[1].Width + ColWidths[Colunas]+1;
        INC(Colunas,1);
        objPeriodo := TPeriodos(ListPer.Objects[i]);
        objPeriodo.total := 0;
        ListPer.Objects[i] := ObjPeriodo;
   end;

   CabCustos.Panels.Items[1].Text := '  (Dolar) ';
   CabCustos.Panels.Items[1].Alignment := taCenter;
   CabCustos.Panels.Items[2].Text := '  (Cacau) ';
   CabCustos.Panels.Items[2].Alignment := taCenter;

   colunas := FixedCols;

   linhas  := FixedRows;
   if trim(Copy(ListaCusto.Strings[0],1,7)) = '' then
   begin
      for i := 0 to high(TObjCusto(ListaCusto.Objects[0]).valor)  do
        if (TObjCusto(ListaCusto.Objects[0]).valor[i].ratQUANT <> 0) then
         tpercrateio[i] := (TObjCusto(ListaCusto.Objects[0]).valor[i].QUANT /
                             TObjCusto(ListaCusto.Objects[0]).valor[i].ratQUANT)
        else
           tpercrateio[i] := 0.0;
   end;

   tnum := '';
   tcodser := '';
   For i := 0 to ListaCusto.Count - 1 do
   begin
     if (RowCount-1) < linhas then
        RowCount := Linhas + 1 ;

     if trim(Copy(ListaCusto.Strings[i],1,7)) = '' then
     begin
        Cells[1,linhas] :=  ProdutoDesc(tprod);;//'Vlr Produção Empresa';
        Cells[2,linhas] := 'RECEITA ';
        for j := 0 to high(TObjCusto(ListaCusto.Objects[i]).valor) do
        begin
           tvalor := TObjCusto(ListaCusto.Objects[0]).valor[j].valor;
           ttotais[j] := ttotais[j] + tvalor;
           if tvalor <> 0 then
             Cells[col_fixa+j,linhas] := CompleteString(Canvas,floattostrf(tvalor,ffnumber,9,2),ColWidths[col_fixa+j],false);
        end;
        for j := 0 to high(TObjCusto(ListaCusto.Objects[i]).valor) do
        begin
           tvalor := TObjCusto(ListaCusto.Objects[0]).valor[j].dolar;
           totaisdolar[j] := totaisdolar[j] + tvalor;
           if tvalor <> 0 then
             Cells[col_fixa+j+ListPer.Count,linhas] := CompleteString(Canvas,floattostrf(tvalor,ffnumber,8,2),ColWidths[col_fixa+j+ListPer.Count],false);
        end;
         for j := 0 to high(TObjCusto(ListaCusto.Objects[i]).valor) do
        begin
           tvalor := TObjCusto(ListaCusto.Objects[0]).valor[j].cacau;
           totaisprod[j] := totaisprod[j] + tvalor;
           if tvalor <> 0 then
             Cells[col_fixa+j+ListPer.Count+ListPer.Count,linhas] := CompleteString(Canvas,floattostrf(tvalor,ffnumber,8,2),ColWidths[col_fixa+j+ListPer.Count+ListPer.Count],false);
        end;
        INC(linhas,1);
        continue;
     end;
     if tnum <> Copy(ListaCusto.Strings[i],1,2) then
     begin
        tnum := Copy(ListaCusto.Strings[i],1,2);
        Cells[1,linhas] := ModeloDesc(tnum);
     end;
     if tcodser <> Copy(ListaCusto.Strings[i],3,3) then
     begin
         tcodser := Copy(ListaCusto.Strings[i],3,3);
        Cells[2,linhas] := ServicoDesc(tcodser);
     end;
     if Copy(ListaCusto.Strings[i],6,1) = 'A' then
        Cells[3,linhas] := 'Folha';
     if Copy(ListaCusto.Strings[i],6,1) = 'B' then
        Cells[3,linhas] := 'Insumos';
     if Copy(ListaCusto.Strings[i],6,1) = 'C' then
     begin
        try
           strtoint(Copy(ListaCusto.Strings[i],8,2));
        finally
           Cells[3,linhas] := TipoMOvDesc(strtoint(Copy(ListaCusto.Strings[i],8,2)));
        end;
     end;

     for j := 0 to high(TObjCusto(ListaCusto.Objects[i]).valor)  do
     begin
         tvalor := ptround((TObjCusto(ListaCusto.Objects[i]).valor[j].ratvalor * tpercrateio[j]),2);
         tvalor := tvalor + TObjCusto(ListaCusto.Objects[i]).valor[j].valor;
         ttotais[j] := ttotais[j] - tvalor;
         if tvalor <> 0 then
         Cells[col_fixa+j,linhas] := CompleteString(Canvas,floattostrf(tvalor,ffnumber,9,2),ColWidths[col_fixa+j],false);
     end;
     for j := 0 to high(TObjCusto(ListaCusto.Objects[i]).valor)  do
     begin
         tvalor := ptround((TObjCusto(ListaCusto.Objects[i]).valor[j].ratdolar * tpercrateio[j]),2);
         tvalor := tvalor + TObjCusto(ListaCusto.Objects[i]).valor[j].dolar;
         totaisdolar[j] := totaisdolar[j] - tvalor;
         if tvalor <> 0 then
         Cells[col_fixa+j+ListPer.Count,linhas] := CompleteString(Canvas,floattostrf(tvalor,ffnumber,8,2),ColWidths[col_fixa+j+ListPer.Count],false);
     end;
     for j := 0 to high(TObjCusto(ListaCusto.Objects[i]).valor)  do
     begin
         tvalor := ptround((TObjCusto(ListaCusto.Objects[i]).valor[j].ratcacau * tpercrateio[j]),2);
         tvalor := tvalor + TObjCusto(ListaCusto.Objects[i]).valor[j].cacau;
         totaisprod[j] := totaisprod[j] - tvalor;
         if tvalor <> 0 then
         Cells[col_fixa+j+ListPer.Count+ListPer.Count,linhas] := CompleteString(Canvas,floattostrf(tvalor,ffnumber,8,2),ColWidths[col_fixa+j+ListPer.Count+ListPer.Count],false);
     end;


     INC(linhas,1);
   end;

   if (RowCount-1) < linhas then
      RowCount := Linhas + 1 ;

   Cells[1,linhas] :=  'R E S U L T A D O   ';

   for j := 0 to high(ttotais)  do
   begin
       tvalor := ttotais[j];
       Cells[col_fixa+j,linhas] := CompleteString(Canvas,floattostrf(tvalor,ffnumber,9,2),ColWidths[col_fixa+j],false);
   end;
   for j := 0 to high(ttotais)  do
   begin
       tvalor := totaisdolar[j];
       Cells[col_fixa+j+ListPer.Count,linhas] := CompleteString(Canvas,floattostrf(tvalor,ffnumber,8,2),ColWidths[col_fixa+j+ListPer.Count],false);
   end;
   for j := 0 to high(ttotais)  do
   begin
       tvalor := totaisprod[j];
       Cells[col_fixa+j+ListPer.Count+ListPer.Count,linhas] := CompleteString(Canvas,floattostrf(tvalor,ffnumber,8,2),ColWidths[col_fixa+j+ListPer.Count+ListPer.Count],false);
   end;


   Width  := 20;
   Height := (DefaultRowHeight * RowCount) + DefaultRowHeight;

   i := 0;
 {  if (Top + Height ) > TotaisCustos.Top then
       TotaisCustos.Top := (Top + Height )+ DefaultRowHeight;
   while (Top + Height ) > TotaisCustos.Top  do
   begin
      INC(i,1);
      Height := DefaultRowHeight * (RowCount-i);
   end;

 //  if (ListPer.Count-1 > 0) then
  // begin
   TotaisCustos.Panels.clear;
   for i := 1 to ((ListPer.Count)*2) + (Col_fixa - 2) do
       TotaisCustos.Panels.Add;
  // end;
   TotaisCustos.Left := sgMeses.Left;
   for i := 0 to (ColCount - 1) do
   begin
      Width := Width + ColWidths[i]+1;
      if i < ((col_fixa)-2) then
      begin
         TotaisCustos.Left := TotaisCustos.Left + ColWidths[i]+1;
      end;
   end;

   TotaisCustos.Top := Top + Height + 5;
   TotaisCustos.Width := 0;
   for i := 0 to (TotaisCustos.Panels.Count - 1) do
   begin
       TotaisCustos.Panels.Items[i].Width := ColWidths[(col_fixa-2)+i]+1;
       TotaisCustos.Width := TotaisCustos.Width + ColWidths[(col_fixa-2)+i]+1;
   end;
 {  TotaisCustos.Panels.Items[0].text  := CompleteString(Canvas,floattostrf(totArea,ffnumber,10,4),ColWidths[2],false);
   if (CbProduto.Items[cbProduto.ItemIndex] = 'CACAU EM AMENDOAS') then
   begin
      TotaisCustos.Panels.Items[0].text  := CompleteString(Canvas,floattostrf(totPLantas,ffnumber,9,0),ColWidths[2],false);
      TotaisCustos.Panels.Items[1].text  := CompleteString(Canvas,floattostrf(totArea,ffnumber,10,4),ColWidths[3],false);
   end;}
  { for i := 0 to ListPer.Count-1 do
   begin
      objPeriodo := TPeriodos(ListPer.Objects[i]);
     // if cbunidade.ItemIndex <> 1 then
    //     TotaisCustos.Panels.Items[(col_fixa-3)+i+1].text  := CompleteString(Canvas,floattostrf(ttotais[i],ffnumber,10,2),ColWidths[COL_FIXA+I],false)
     // else
       //TotaisCustos.Panels.Items[(col_fixa-3)+i+1].text  := CompleteString(Canvas,floattostrf(transfUnid(objPeriodo.total,true),ffnumber,10,2),ColWidths[COL_FIXA+I],false);
   end;

   {for i := 0 to ListPer.Count-1 do
   begin
      objPeriodo := TPeriodos(ListPer.Objects[i]);
      if totarea <> 0 then begin
      if cbunidade.ItemIndex <> 1 then
         TotaisCustos.Panels.Items[(col_fixa-3)+(ListPer.Count)+i+1].text  := CompleteString(Canvas,floattostrf(objPeriodo.total/totarea,ffnumber,10,2),ColWidths[COL_FIXA+I],false)
      else
         TotaisCustos.Panels.Items[(col_fixa-3)+(ListPer.Count)+i+1].text  := CompleteString(Canvas,floattostrf(transfUnid(objPeriodo.total,true)/totarea,ffnumber,10,2),ColWidths[COL_FIXA+I],false);
     end;
   end;}

   enabled := true;

   scrollBox3.enabled := true;
   scrollBox3.visible := true;
   visible := true;
//   TotaisCustos.Visible := true;
   CabCustos.Visible := true;
end;
Finalize(tpercrateio);
Finalize(ttotais);
Finalize(totaisdolar);
Finalize(totaisprod);
for i := 0 to ListaCusto.Count - 1 do
begin
  Finalize(TObjCusto(Listacusto.Objects[i]).valor);
  TObjCusto(Listacusto.Objects[i]).Free;
end;
Listacusto.Free;

end;








procedure TF_CompQuadras.sbTesteClick(Sender: TObject);
var
i ,j, z, g, y : integer;
tlinha , tcampo: string;
posicao, incremento,tamanholabel, posicao_inicial, tamanho  : integer;
begin
incremento := 5;
{$ifndef QR}
Application.CreateForm(TfrmTeste,frmTeste);
with frmTeste do begin
 i := 0;
 while i < QRStrings.ControlCount do
 begin
    if ((copy(QRStrings.Controls[i].Name,1,3) = 'Exp') or
       (copy(QRStrings.Controls[i].Name,1,3) = 'Lab') or
       (copy(QRStrings.Controls[i].Name,1,5) = 'SVert')) then
       TQRExpr(QRStrings.Controls[i]).Free
    else
       INC(i,1);
 end;
 i := 0;
 while i < QRColuna.ControlCount do
 begin
    if ((copy(QRColuna.Controls[i].Name,1,4) = 'CExp') or
       (copy(QRColuna.Controls[i].Name,1,4) = 'CLab') or
       (copy(QRColuna.Controls[i].Name,1,3) = 'Cab') or
       (copy(QRColuna.Controls[i].Name,1,5) = 'CVert')) then
       TQRExpr(QRColuna.Controls[i]).Free
    else
       INC(i,1);
 end;


 //Quando Houver sobre-cabecalho;
 tamanholabel := 17;
 //
 QRColuna.Height := (tamanholabel * 2) + 3;

 posicao := 0;
 posicao_inicial := sgCompara.Left+sgCompara.ColWidths[0] + 1;
 //posicao := posicao + incremento;
 for z := 1 to sgCompara.ColCount - 1 do
 begin
   if posicao_inicial < sbCabecalho.Left then
   begin
      posicao := posicao + sgCompara.ColWidths[z]+incremento;
      posicao_inicial := (posicao_inicial + sgCompara.ColWidths[z] + 1)
   end
   else
   begin
      with TQRShape.Create(frmTeste) do
      begin
         INC(j);
         name := 'Cab'+inttostr(j);
         left := 0;
         top := 1+tamanholabel;
         Height := 1;
         width := posicao;
         parent := QRColuna;
         caption := '';
         //Frame.DrawBottom := true;
      end;
      with TQRShape.Create(frmTeste) do
      begin
        INC(j);
        name := 'CabS'+inttostr(j);
        left := posicao;
        top := 1;
        Height := tamanholabel;
        width := 1;
        parent := QRColuna;
      end;
      posicao := posicao + incremento;
      break;
   end;
 end;

 for i := 0 to sbCabecalho.Panels.Count -1 do
 begin
     tamanho := 0;
     posicao_inicial := 0;
     while (z < sgCompara.ColCount) and (posicao_inicial < (sbCabecalho.Panels.Items[i].width)) do
     begin
        if not(z < sgCompara.ColCount) then break;
        tamanho := tamanho + sgCompara.ColWidths[z] + incremento;
        posicao_inicial := (posicao_inicial + sgCompara.ColWidths[z] + 1);
        INC(z);
     end;
     with TQRLabel.Create(frmTeste) do
      begin
         INC(j,1);
         name := 'Cab'+inttostr(j);
         left := posicao;
         top := 1;
         Height := tamanholabel;
         width := (tamanho-incremento);
         parent := QRColuna;
         //Alignment := taCenter;
         caption := '';
         y := length(sbCabecalho.Panels.Items[i].text);
         y := ((tamanho-incremento) div 6) - y;
         y := Y div 2;
         if y > 2 then
         for g := 0 to y do
             caption := caption + ' ';
         caption := caption + sbCabecalho.Panels.Items[i].text;
         y := ( (tamanho-incremento) div 6);
         while length(caption) <  y do
             caption := caption + ' ';
         //Alignment := taCenter;
        // Frame.DrawBottom := true;
        // Frame.DrawTop := true;
      end;
      with TQRShape.Create(frmTeste) do
      begin
         INC(j);
         name := 'Cab'+inttostr(j);
         left := posicao-incremento;
         top := 1+tamanholabel;
         Height := 1;
         width := tamanho;
         parent := QRColuna;
         caption := '';
         //Frame.DrawBottom := true;
      end;
      with TQRShape.Create(frmTeste) do
      begin
         INC(j);
         name := 'Cab'+inttostr(j);
         left := posicao-incremento;
         top := 1;
         Height := 1;
         width := tamanho;
         parent := QRColuna;
         caption := '';
         //Frame.DrawBottom := true;
      end;
      posicao := posicao + tamanho;
      with TQRShape.Create(frmTeste) do
      begin
         INC(j,1);
         name := 'CabS'+inttostr(j);
         left := (posicao-incremento);
         top := 1;
         Height := tamanholabel;
         width := 1;
         parent := QRColuna;
      end;
  end;
 i := 1;
 posicao := 0;
  // shape |
 j := 0;
 with TQRShape.Create(frmTeste) do
 begin
   name := 'CVert'+inttostr(j);
   left := posicao;
   top :=  2 + tamanholabel;
   Height := tamanholabel;
   width := 1;
   parent := QRColuna;
 end;
 for j := 1 to sgCompara.ColCount - 1 do
 begin
   posicao := posicao + incremento ;
   with TQRLabel.Create(frmTeste) do
   begin
     name := 'CLab'+inttostr(j);
     left := posicao;
     top := 2 + tamanholabel;
     Height := tamanholabel;
     width := sgCompara.ColWidths[j];
     parent := QRColuna;
     caption := sgCompara.Cells[j,0];
   end;
   posicao := posicao + sgCompara.ColWidths[j]; // + (incremento div 2);
   with TQRShape.Create(frmTeste) do
   begin
      name := 'CVert'+inttostr(j);
      left := posicao;
      top := 2 + tamanholabel;
      Height := tamanholabel;
      width := 1;
      parent := QRColuna;
   end;
 end;

 posicao := posicao + 1;
    // shape  -
 with TQRShape.Create(frmTeste) do
 begin
   name := 'CVert'+inttostr(j+1);
   left := 0;
   top := QRColuna.Height - 1;
   Height := 1;
   width := posicao;
   parent := QRColuna;
 end;


 i := 1;
 posicao := 0;
 j := 0;
 with TQRShape.Create(frmTeste) do
 begin
     name := 'SVert'+inttostr(j);
     left := posicao;
     top := 0;
     Height := QRStrings.Height - 1;
     width := 1;
     parent := QRStrings;
 end;
 for j := 1 to sgCompara.ColCount - 1 do
 begin
   posicao := posicao + incremento;
   with TQRExpr.Create(frmTeste) do
   begin
     name := 'Expr'+inttostr(j);
     left := posicao;
     top := 0;
     Height := QRStrings.Height - 1;
     width := sgCompara.ColWidths[j];
     Expression := 'copy(QRStrings,'+inttostr(i)+','+inttostr(sgCompara.ColWidths[j] div 6)+ ')';
//     QrCabecalho.Expression := 'copy(QRStrings,'+inttostr(i)+','+inttostr(sgCompara.ColWidths[j] div 6)+ ')';
     i := i + (sgCompara.ColWidths[j] div 6);
     parent := QRStrings;
   end;
   posicao := posicao + sgCompara.ColWidths[j]; // + (incremento div 2);
   with TQRShape.Create(frmTeste) do
   begin
    name := 'SVert'+inttostr(j);
    left := posicao;
    top := 0;
     Height := QRStrings.Height - 1;
     width := 1;
     parent := QRStrings;
   end;
 end;

 posicao := posicao + 1;

  // horizontal
 with TQRShape.Create(frmTeste) do
 begin
     name := 'SVert'+inttostr(j+1);
     left := 0;
     top := QRStrings.Height - 1;
     Height := 1;
     width := posicao;
     parent := QRStrings;
 end;

 // carrega lista
  QRStrings.Items.Clear;

  for i := 1 to sgCompara.RowCount - 1 do
  begin
    tlinha := '';
    for j := 1 to sgCompara.ColCount - 1 do
       begin
          tcampo := '';
          if i = 0 then
             tcampo := sgCompara.Cells[j,i]
          else
          begin
             if (j = 1) and (sgCompara.Cells[j,i] = '') then
                 break;
             tcampo := sgCompara.Cells[j,i];
          end;
          tcampo := trim(tcampo);
          if j < 2 then
             while (length(tcampo) < (sgCompara.ColWidths[j] div 6)) do
                 tcampo := tcampo + ' '
          else
             while (length(tcampo) < (sgCompara.ColWidths[j] div 6)) do
                 tcampo := ' '+tcampo;

          tlinha := tlinha + tcampo;
       end;

       if tlinha <> '' then
       begin
           QRStrings.Items.add(tlinha);
       end;
  end;

      // totais
  z := 0;
  tlinha := '';
  for j := 1 to sgCompara.ColCount - 1 do
  begin
     tcampo := '';
     if j = 1 then tcampo := ' TOTAIS';
     if j < 2 then
        while (length(tcampo) < (sgCompara.ColWidths[j] div 6)) do
            tcampo := tcampo + ' '
     else
     begin
        if z < sbTotais.Panels.Count then
           tcampo := sbTotais.Panels.Items[z].Text;
        tcampo := trim(tcampo);
        INC(Z,1);
        while (length(tcampo) < (sgCompara.ColWidths[j] div 6)) do
                 tcampo := ' '+tcampo;
     end;
     tlinha := tlinha + tcampo;
  end;
  if tlinha <> '' then
  begin
     QRStrings.Items.add(tlinha);
  end;

  QuickRep1.Preview;

end;
FrmTeste.Destroy;
{$endif}
end;


{$ifndef QR}

procedure TF_CompQuadras.QRSubDetalheNeedData(Sender: TObject;
  var MoreData: Boolean);
var
 i,j:integer;
 tlinha,tcampo:string;
begin

  if MoredaTa = true then
  begin
    INC(linhasImp,1);
    if LinhasImp > (sgCompara.RowCount -1)  then
    begin

     frmQR1.QRDetalhe.Items.Clear;
     exit;
    end;
     if (rbGlebas.Checked = true) then
        F_CompQuadras.ApronteQuadras(LinhasImp)
     else
       F_CompQuadras.ApronteDetalhe(LinhasImp);


    frmQR1.QRDetalhe.Items.Clear;
    with  F_CompQuadras.SgMeses do
    begin
      //cabecalho

      for i := 0 to RowCount - 1 do
      begin
        tlinha := '';

        for j := 1 to ColCount - 1 do
        begin
          tcampo := '';
          if i = 0 then
             tcampo := Cells[j,i]
          else
          begin
             if (j = 1) and (Cells[j,i] = '') then
                 break;
             tcampo := Cells[j,i];
          end;
          tcampo := trim(tcampo);
          if j < 2 then
             while (length(tcampo) < (ColWidths[j] div 6)) do
                 tcampo := tcampo + ' '
          else
             while (length(tcampo) < (ColWidths[j] div 6)) do
                 tcampo := ' '+tcampo;

          tlinha := tlinha + tcampo;
        end;
        if tlinha <> '' then
           frmQR1.QRDetalhe.Items.add(tlinha);
           //frmQRPadrao.QRDetalhe.Items.add(tlinha);
      end;
      // totais
      tlinha := '';
      tcampo := 'Totais';
      while (length(tcampo) < (ColWidths[1] div 6)) do
           tcampo := tcampo+ ' ';
      tlinha := tlinha + tcampo;
      for j := 0 to sbTotMeses.Panels.Count - 1  do
      begin
          tcampo := trim(sbTotMeses.Panels.Items[j].text); //trim(sbTotMeses.Panels.Items[j].text);
          if j < 0 then
             while (length(tcampo) < (ColWidths[2+j] div 6)) do
                 tcampo := tcampo + ' '
          else
             while (length(tcampo) < (ColWidths[2+j] div 6)) do
                 tcampo := ' ' +tcampo;
          tlinha := tlinha + tcampo;
      end;
      if tlinha <> '' then
         frmQR1.QRDetalhe.Items.add(tlinha);
         //frmQRPadrao.QRDetalhe.Items.add(tlinha);

    end;

  end;

end;
{$endif}

procedure TF_CompQuadras.FormCreate(Sender: TObject);
var
Ano,Mes,Dia : word;
begin
ExcelApplication1 := TExcelApplication.Create(self);
{$ifndef QR}
Application.CreateForm(TFrmQr1,FrmQr1);
ListPer := TStringList.Create;
DecodeDate(Date,Ano,Mes,Dia);
// inicio safra
  Dia := 1;
  Mes := 1;

{$ifdef MLSA}
  Mes := 4;
{$endif}
  dtData1.DateTime := EncodeDate(Ano,Mes,Dia);
  dtData2.DateTime := Date;
{$endif}

end;

procedure TF_CompQuadras.FormDestroy(Sender: TObject);
begin
ExcelApplication1.Destroy;
ListPer.Free;
{$ifndef QR}
FrmQr1.Destroy;
{$endif}
end;

{$ifndef QR}
procedure TF_CompQuadras.QuickRep1BeforePrint(Sender: TCustomQuickRep;
  var PrintReport: Boolean);
begin
  LinhasImp := 0;
end;



procedure TF_CompQuadras.sbImpDetalheClick(Sender: TObject);
var
i ,j, z, g, y : integer;
tlinha , tcampo: string;
posicao, incremento,tamanholabel, posicao_inicial, tamanho  : integer;
objInfo : TImpInfo;
begin
objInfo :=  TImpInfo.Create;

objInfo.sgMestre := sgCompara;
objInfo.sgDetalhe := sgMeses;
objInfo.SBCabecalho := sbCabMeses;
objInfo.sbTotais := sbtotMeses;
objInfo.Col_fixas := 0;
if (TRIM(CbProduto.Items[cbProduto.ItemIndex]) = 'CACAU EM AMENDOAS') then
   objInfo.Col_fixas := 1;
if Prepare_MestreDetalhe_String(objInfo)= false then
begin
   objInfo.Free;
   exit;
end;
objInfo.Free;

with frmQr1 do begin
 QRLbFazenda.Caption := cbSetores.Items.Strings[cbSetores.ItemIndex];
 j := 1;
 with TQRLabel.Create(frmQr1) do
 begin
   name := 'PtLab'+inttostr(j);
   left := QrLbFazenda.left;
   top :=  QrLbFazenda.top+QrLbFazenda.height+1;
   Height := QrLbFazenda.height;
   parent := QRBand1;
   caption := 'Periodo:'+formatDateTime('dd/mm/yyyy',dtData1.DateTime)+' a '+formatDateTime('dd/mm/yyyy',dtData2.DateTime);// +
      //'        n.periodos:'+seanos.Text;
   posicao := left + width;
 end;
 Inc(j,1);
 with TQRLabel.Create(frmQr1) do
 begin
   name := 'PtLab'+inttostr(j);
   top :=  QrLbFazenda.top+QrLbFazenda.height+1;
   Height := QrLbFazenda.height;
   parent := QRBand1;
   caption := cbProduto.Items.Strings[cbProduto.ItemIndex];
   caption := caption +'('+cbUnidade.Items.Strings[cbUnidade.ItemIndex]+')';
   //idth := length(caption);
   left := QrLbFazenda.left+ posicao + 20;
 end;

  QrLabel1.Caption := frmMenu.Caption;


//  QRLbFazenda.Width := length(QRlbFazenda.caption) * 6;
  QuickRep1.Page.LeftMargin := 10;
  //QuickRep1.Page.PaperSize := TQRPaperSize(A4);
  QuickRep1.Page.Orientation := poPortrait;
  QuickRep1.Page.Width := 210;
  QuickRep1.Page.Length := 297;
  if sgMeses.ColCount > 12 then
  begin
    QuickRep1.Page.Orientation := poLandScape;
    QuickRep1.Page.Width := 297;
    QuickRep1.Page.Length := 210;
  end;

  QuickRep1.BeforePrint := QuickRep1BeforePrint;
  QuickRep1.Preview;
end;



end;



function Prepare_MestreDetalhe_String(ObjInfo : TImpInfo): boolean;
var
i ,j, z, g, y : integer;
tlinha , tcampo: string;
posicao, incremento,tamanholabel, posicao_inicial, tamanho  : integer;
begin
result := true;
// o default está vertical
incremento := 5;
posicao := 0;
with frmQr1 do begin
 i := 0;
 with QrPrincipal do
   while i < ControlCount do
   begin
      if (copy(Controls[i].Name,1,4) = 'Shap') then
         TQRShape(Controls[i]).Free
      else
        if (copy(Controls[i].Name,1,4) = 'Expr') then
           TQRExpr(Controls[i]).Free
        else
           if (copy(Controls[i].Name,1,4) = 'Labe') then
               TQRLabel(Controls[i]).Free
           else
               INC(i,1);
   end;

 i := 0;
 with QrDetalhe do
   while i < ControlCount do
   begin
       if (copy(Controls[i].Name,1,4) = 'Shap') then
         TQRShape(Controls[i]).Free
      else
        if (copy(Controls[i].Name,1,4) = 'Expr') then
           TQRExpr(Controls[i]).Free
        else
           if (copy(Controls[i].Name,1,4) = 'Labe') then
               TQRLabel(Controls[i]).Free
           else
               INC(i,1);
   end;

 i := 0;
 with QrCabecalho do
   while i < ControlCount do
   begin
       if (copy(Controls[i].Name,1,4) = 'Shap') then
         TQRShape(Controls[i]).Free
      else
        if (copy(Controls[i].Name,1,4) = 'Expr') then
           TQRExpr(Controls[i]).Free
        else
           if (copy(Controls[i].Name,1,4) = 'Labe') then
               TQRLabel(Controls[i]).Free
           else
               INC(i,1);
   end;

 i := 0;
 with ChildBand1 do
   while i < ControlCount do
   begin
    if (copy(Controls[i].Name,1,4) = 'Shap') then
         TQRShape(Controls[i]).Free
      else
        if (copy(Controls[i].Name,1,4) = 'Expr') then
           TQRExpr(Controls[i]).Free
        else
           if (copy(Controls[i].Name,1,4) = 'Labe') then
               TQRLabel(Controls[i]).Free
           else
               INC(i,1);

   end;

 i := 0;
 while i < QRBand1.ControlCount do
 begin
    if (copy(QRBand1.Controls[i].Name,1,5) = 'PtLab') then
       TQRLabel(QRBand1.Controls[i]).Free
    else
       INC(i,1);
 end;




 // carrega lista
  QrPrincipal.Items.Clear;
        // a carga do principal
  for i := 1 to objInfo.sgMestre.RowCount - 1 do
  begin
    tlinha := '';
    for j := 1 to objInfo.sgMestre.ColCount - 1 do
       begin
          tcampo := '';
          if i = 0 then
             tcampo := objInfo.sgMestre.Cells[j,i]
          else
          begin
             if (j = 1) and (objInfo.sgMestre.Cells[j,i] = '') then
                 break;
             tcampo := objInfo.sgMestre.Cells[j,i];
          end;
          tcampo := trim(tcampo);
          if j < 2 then
             while (length(tcampo) < (objInfo.sgMestre.ColWidths[j] div 6)) do
                 tcampo := tcampo + ' '
          else
             while (length(tcampo) < (objInfo.sgMestre.ColWidths[j] div 6)) do
                 tcampo := ' '+tcampo;

          tlinha := tlinha + tcampo;
       end;

       if tlinha <> '' then
       begin
           QrPrincipal.Items.add(tlinha);
       end;
  end;


  QrSubDetalhe.OnNeedData := F_compQuadras.QRSubDetalheNeedData;




 if F_CompQuadras.rbGlebas.Checked = true then
    F_CompQuadras.ApronteQuadras(-1)
 else
    F_CompQuadras.ApronteDetalhe(-1);




  i := 1;
  for j := 1 to 1 do
  begin
   posicao := posicao + incremento;
   with TQRExpr.Create(FrmQr1) do
   begin
     name := 'Expr_Cab'+inttostr(j);
     left := posicao;
     top := 0;
     Height := QrCabecalho.Height - 1;
     width  := objInfo.sgDetalhe.ColWidths[j];
     Expression := 'copy(QRPrincipal,'+inttostr(i)+','+inttostr(objInfo.sgMestre.ColWidths[j] div 6)+ ')';
     i := i + (objInfo.sgMestre.ColWidths[j] div 6);
     parent := QrCabecalho;
   end;
     posicao := posicao + objInfo.sgMestre.ColWidths[j];
  end;

 posicao := 0;
 for j := 1 to objInfo.sgDetalhe.ColCount - 1 do
 begin
   posicao := posicao + incremento;
   posicao := posicao + objInfo.sgDetalhe.ColWidths[j]; // + (incremento div 2);
 end;
 posicao := posicao + 1;

 //criação do sobrecabecalho de Impressao
 // linha de baixo
 with TQRShape.Create(frmQr1) do
 begin
     name := 'Shap_Cab'+inttostr(0);
     left := 0;
     top := QrCabecalho.Height-1;
     Height := 1;
     width := posicao;
     parent := QrCabecalho;
 end;


 posicao := 0;
 for j := 1 to (2+objInfo.Col_fixas) do // numero de colunas antes do inicio do sobre-cab
 begin
   posicao := posicao + incremento;
   posicao := posicao + objInfo.sgDetalhe.ColWidths[j]; // + (incremento div 2);
 end;
 posicao_inicial := posicao;
 //posicao := posicao + 1;

 with TQRShape.Create(frmQr1) do
 begin
   name := 'Shap_Cab'+inttostr(1); //já existe
   left := posicao_inicial;
   top := 0;
   Height := QrCabecalho.Height - 1;
   width := 1;
   parent := QrCabecalho;
 end;
// z := 2;
 tamanho := posicao;
 posicao := posicao + incremento;
 for j := 0 to  objInfo.sbCabecalho.Panels.Count - 1  do
 begin

   with TQRLabel.Create(FrmQr1) do
   begin
     name := 'Labe_Cab'+inttostr(j);
     left := posicao;
     top := 0;
     Height := QrCabecalho.Height - 1;
     width  := objInfo.sbCabecalho.Panels.Items[j].Width;
     Caption := objInfo.sbCabecalho.Panels.Items[j].text;
     Alignment := taCenter;
     parent := QrCabecalho;
   end;
   posicao := posicao + objInfo.sbCabecalho.Panels.Items[j].Width - 1;
   //posicao := posicao + incremento;
   z := 2+ objInfo.Col_fixas;
   while (z < objInfo.sgDetalhe.ColCount) and (tamanho < posicao) do
   begin
       inc(z,1);
       tamanho := tamanho + objInfo.sgDetalhe.ColWidths[z]+incremento;
   end;
  // if (tamanho  < posicao) then
  // begin
      posicao := tamanho ;

  // end;
   with TQRShape.Create(frmQr1) do
   begin
       name := 'Shap_Cab'+inttostr(j+2);
       left := posicao;
       top := 0;
       Height := QrCabecalho.Height - 1;
       width := 1;
       parent := QrCabecalho;
   end;
 end;
// posicao := posicao + 1;
    // shape  -
 with TQRShape.Create(frmQr1) do
 begin
   name := 'Shap_Cab'+inttostr(j+2+1);
   left := Posicao_inicial;
   top := 0;
   Height := 1;
   width := (posicao- posicao_inicial);
   parent := QrCabecalho;
 end;



// Banda de Continuidade

  ChildBand1.Enabled := false;
  ChildBand1.Top := QrCabecalho.Top;
  ChildBand1.Height := QrCabecalho.Height;
  posicao := 0;
  i := 1;
  j := 1;
  posicao := posicao + incremento;
  with TQRLabel.Create(FrmQr1) do
  begin
     name := 'Labe_Child'+inttostr(0);
     left := posicao;
     top := 0;
     Height := ChildBand1.Height - 1;
     width  := objInfo.sgDetalhe.ColWidths[j];
     caption := '(cont.) ';
     parent := ChildBand1;
  end;
  posicao := posicao + incremento+40;
  with TQRExpr.Create(FrmQr1) do
  begin
     name := 'Expr_Child'+inttostr(j);
     left := posicao;
     top := 0;
     Height := ChildBand1.Height - 1;
     width  := objInfo.sgDetalhe.ColWidths[j];
     Expression := 'copy(QRPrincipal,'+inttostr(i)+','+inttostr(objInfo.sgMestre.ColWidths[j] div 6)+ ')';
//     i := i + (objInfo.sgMestre.ColWidths[j] div 6);
     parent := ChildBand1;
   end;




 posicao := 0;
 for j := 1 to objInfo.sgDetalhe.ColCount - 1 do
 begin
   posicao := posicao + incremento;
   posicao := posicao + objInfo.sgDetalhe.ColWidths[j]; // + (incremento div 2);
 end;
 posicao := posicao + 1;

 //criação do sobrecabecalho de Impressao
 // linha de baixo
 with TQRShape.Create(FrmQr1) do
 begin
     name := 'Shap_Child'+inttostr(0);
     left := 0;
     top := ChildBand1.Height-1;
     Height := 1;
     width := posicao;
     parent := ChildBand1;
 end;


 posicao := 0;

 for j := 1 to 2 do // numero de colunas antes do inicio do sobre-cab
 begin
   posicao := posicao + incremento;
   posicao := posicao + objInfo.sgDetalhe.ColWidths[j]; // + (incremento div 2);
 end;
 posicao_inicial := posicao;
 //posicao := posicao + 1;

 with TQRShape.Create(FrmQr1) do
 begin
   name := 'Shap_Child'+inttostr(1);
   left := posicao;
   top := 0;
   Height := ChildBand1.Height - 1;
   width := 1;
   parent := ChildBand1;
 end;

 z := 2;
 tamanho := posicao;
 posicao := posicao + incremento;
 for j := 0 to  objInfo.sbCabecalho.Panels.Count - 1  do
 begin
      //    tcampo := trim(objInfo.sbCabecalho.Panels.Items[j].text);

   with TQRLabel.Create(FrmQr1) do
   begin
     name := 'Labe_Child'+inttostr(1+j);
     left := posicao;
     top := 0;
     Height := ChildBand1.Height - 1;
     width  := objInfo.sbCabecalho.Panels.Items[j].Width;
     Caption := objInfo.sbCabecalho.Panels.Items[j].text;
     Alignment := taCenter;
     parent := ChildBand1;
   end;

   posicao := posicao + objInfo.sbCabecalho.Panels.Items[j].Width - 1;

   while (z < objInfo.sgDetalhe.ColCount) and (tamanho < posicao) do
   begin
       inc(z,1);
       tamanho := tamanho + objInfo.sgDetalhe.ColWidths[z]+incremento;
   end;

   if tamanho > posicao then
      posicao := tamanho;

    with TQRShape.Create(FrmQr1) do
    begin
       name := 'Shap_Child'+inttostr(j+2);
       left := posicao;
       top := 0;
       Height := ChildBand1.Height - 1;
       width := 1;
       parent := ChildBand1;
    end;
 end;
// posicao := posicao + 1;
    // shape  -
 with TQRShape.Create(FrmQr1) do
 begin
   name := 'Shap_Child'+inttostr(j+2+1);
   left := Posicao_inicial;
   top := 0;
   Height := 1;
   width := (posicao- posicao_inicial)+1;
   parent := ChildBand1;
 end;









 posicao := 0;
 j := 0;
 with TQRShape.Create(frmQr1) do
 begin
   name := 'Shap_Detal'+inttostr(1);
   left := posicao;
   top := 0;
   Height := QrDetalhe.Height - 1;
   width := 1;
   parent := QrDetalhe;
 end;

 i := 1;
 for j := 1 to objInfo.sgDetalhe.ColCount - 1 do
 begin
   posicao := posicao + incremento;
   with TQRExpr.Create(FrmQr1) do
   begin
     name := 'Expr_Detal'+inttostr(j);
     left := posicao;
     top := 0;
     Height := QrDetalhe.Height - 1;
     width  := objInfo.sgDetalhe.ColWidths[j];
     Expression := 'copy(QRDetalhe,'+inttostr(i)+','+inttostr(objInfo.sgDetalhe.ColWidths[j] div 6)+ ')';
     i := i + (objInfo.sgDetalhe.ColWidths[j] div 6);
     parent := QrDetalhe;
   end;
    posicao := posicao + objInfo.sgDetalhe.ColWidths[j];
    with TQRShape.Create(frmQr1) do
    begin
       name := 'Shap_Detal'+inttostr(2+j);
       left := posicao;
       top := 0;
       Height := QrDetalhe.Height - 1;
       width := 1;
       parent := QrDetalhe;
    end;
 end;
 posicao := posicao + 1;
    // shape  -
 with TQRShape.Create(frmQr1) do
 begin
   name := 'Shap_Detal'+inttostr(j+2+1);
   left := 0;
   top := QrDetalhe.Height - 1;
   Height := 1;
   width := posicao;
   parent := QrDetalhe;
 end;



end;



end;

{$endif}

procedure TF_CompQuadras.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
Action := CAFREE;
end;

procedure TF_CompQuadras.seAnosChange(Sender: TObject);
begin
pagecontrol1.Visible := false;
end;

procedure TF_CompQuadras.CbProdutoChange(Sender: TObject);
begin
pagecontrol1.Visible := false;
end;

procedure TF_CompQuadras.GroupBox1Click(Sender: TObject);
begin
pagecontrol1.visible := false;
end;

procedure TF_CompQuadras.sbTipoClick(Sender: TObject);
begin
  with Sender as TSpeedButton do
  begin
     if UPPERCASE(caption) = 'NUM.ABSOLUTOS' then
     begin
        Caption := 'Num.Relativos';
        ApronteGrafico(sgCompara.Row);
     end
     else
     begin
        Caption := 'Num.Absolutos';
        ApronteGrafico(sgCompara.Row);
     end;
  end;
end;

procedure TF_CompQuadras.sbMediaClick(Sender: TObject);
begin
  with Sender as TSpeedButton do
  begin
     if trim(caption) = 'S/Média' then
     begin
        Caption := 'Inclui Média';
        ApronteGrafico(sgCompara.Row);
     end
     else
     begin
        Caption := 'S/Média';
        ApronteGrafico(sgCompara.Row);
     end;
  end;


end;

procedure TF_CompQuadras.spExcelClick(Sender: TObject);
const
Letras : array[1..20] of char = ('A','B','C','D','E','F','G','H','I','J',
                                 'K', 'L','M','N','O','P','Q','R','S','T');

var
i ,j, z, g, y : integer;
tlinha , tcampo: string;
posicao, incremento,tamanholabel, posicao_inicial, tamanho  : integer;
objInfo : TImpInfo;
Before : OleVariant;
NumLinha, NumCol,ind : Integer;
LinhaStr,tquadra,tgleba,tespaco : String;
LCID : Integer;
nmeses : integer;
tdata : tdatetime;
ano,mes,dia:word;
begin
nmeses := 0;
tdata := TPeriodos(ListPer.Objects[0]).data1;
while tdata <= TPeriodos(ListPer.Objects[0]).data2 do
begin
 inc(nmeses,1);
 DecodeDate(tData,Ano,Mes,Dia);
 INC(Mes,1);
 IF Mes > 12 then
 begin
    Mes := 1;
    INC(Ano,1);
 end;
 tData := EncodeDate(Ano,Mes,1);
end;


 if rbQuadras.Checked then
 with SaveDialog1 do begin
    FileName := '';
    Filter   := 'Documentos do Excel|*.XLS;Todos Arquivos|*.*';
    DefaultExt := 'XLS';
    title := 'Exportação para o Excel';
    if Execute then begin
       LCID := GetUserDefaultLCID;
       with ExcelApplication1 do begin
          connect;
          try
            visible[LCID] := true;
            Workbooks.Add(EmptyParam,LCID);
            posicao := 1;
            for i := 1 to sgCompara.RowCount - 1 do
            begin

               tquadra := 'Quadra:'+copy(sgCompara.Cells[1,i],1,3);
               tgleba  :=  Gleba_pela_data(tquadra,dtData1.DateTime);//GlebaAtual(dmtrab,tquadra,dtdata1.DateTime);

               LinhaStr := IntToStr(posicao);
               Range[Letras[3]+LinhaStr,Letras[3]+LinhaStr].Value2 :=
                   tquadra + '   Gleba:'+tgleba;
               inc(posicao,1);
               ApronteDetalhe(i);
               with SGMeses do
               begin
                 for NumLinha := 0 To RowCount -1 do begin
                   for numcol := FixedCols to ColCount-1 do begin
                     LinhaStr := IntToStr(posicao + Numlinha+1);
                      if (numcol > FixedCols) and (NumLinha <> 0) then
                         Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                                    checkstrtofloat( trim(Cells[numcol,numlinha]))
                      else
                         Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                                     Cells[numcol,numlinha];
                   end;
                 end;
               posicao := posicao + RowCount + 4;
               end;
             end;

            ActiveWorkBook.SaveAs(FileName,OleVariant(xlNormal),
                     '','',False,False,xlNochange,xlUserResolution,False,
                     EmptyPAram, EmptyPAram,EmptyPAram,LCID);
            Quit;
          finally
            Disconnect;
          end;
       end;
    end;
 end
 else
 if rbGlebas.Checked then
 with SaveDialog1 do
 begin
    FileName := '';
    Filter   := 'Documentos do Excel|*.XLS;Todos Arquivos|*.*';
    DefaultExt := 'XLS';
    title := 'Exportação para o Excel';
    if Execute then
    begin
       LCID := GetUserDefaultLCID;

       with ExcelApplication1 do
       begin
          connect;
          try
            visible[LCID] := true;
            Workbooks.Add(EmptyParam,LCID);

            if Sheets.Count < (sgCompara.RowCount-1) then
            begin
              Sheets.Add(emptyparam,emptyParam,((sgCompara.RowCount-1)-Sheets.Count),emptyparam,LCID);

            end;
            for ind := 1 to  sgCompara.RowCount - 1 do //
            begin
              posicao := 1;
              with  Sheets[ind] as  _worksheet  do
              begin
                  name := system.copy(sgCompara.Cells[1,ind],1,4);
                  LinhaStr := IntToStr(posicao);
                  numcol :=1;
                  for i := 4 to (nmeses + 4 )do
                     Range[Letras[i]+LinhaStr,Letras[i]+LinhaStr].EntireColumn.ColumnWidth := 7.20;
                  Range[Letras[1]+LinhaStr,Letras[4]+LinhaStr].EntireColumn.ColumnWidth := 9.5;


                  Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                   'Relatorio Comparativo Safras '+inttostr(seanos.Value)+' anos no periodo:'+formatDateTime('dd/mm/yyyy',dtData1.DateTime) +
                             ' a '+ formatDateTime('dd/mm/yyyy',dtData2.DateTime) + '  (expresso em '+Lowercase(cbUnidade.Text)+ ')';

                  with Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Font do
                  begin
                       bold := true;
                  end;

                  ApronteQuadras(ind);
                  inc(posicao,2);
                  LinhaStr := IntToStr(posicao);
                  numcol :=SGMeses.FixedCols+3;

                  tespaco := '';

                  for i := 2 to listper.Count do
                      tespaco := tespaco + '    ';

                  Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                        tespaco+ tespaco+ sbcabmeses.Panels.Items[0].Text;
                  numcol :=SGMeses.FixedCols+3+ListPer.Count;
                  Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                        tespaco +   sbcabmeses.Panels.Items[1].Text;
                  {with Range[Letras[SGMeses.FixedCols+3]+LinhaStr,Letras[numcol+listPer.Count-1]+LinhaStr].Interior do
                  begin
                     colorIndex := 15;
                     Pattern :=xlSolid;
                  end;}

                  with SGMeses do
                  begin
                    for NumLinha := 0 To RowCount -1 do
                    begin
                      if (NumLinha = 0) then
                      begin
                         LinhaStr := IntToStr(posicao + Numlinha+1);
                         with Range[Letras[FixedCols]+LinhaStr,Letras[ColCount-1]+LinhaStr].Interior do
                         begin
                           colorIndex := 15;
                           Pattern :=xlSolid;
                         end;
                      end;
                      for numcol := FixedCols to ColCount-1 do
                      begin
                        LinhaStr := IntToStr(posicao + Numlinha+1);
                        if (numcol > FixedCols) and (NumLinha <> 0) then
                        begin
                          if cbunidade.ItemIndex <> 1 then
                              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat := '_(* ##.##0_);_(* (##.##0);_(* ""-""??_);_(@_)'
                          else
                              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat := '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';

                          Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                                      checkstrtofloat( trim(Cells[numcol,numlinha]));
                        end
                        else
                        begin
                          Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].HorizontalAlignment
                               := xlRight;
                          Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                                     Cells[numcol,numlinha];

                        end;
                      end;
                    end;
                    posicao := posicao + RowCount + 4;
                  end;
                  for i := 1 To SGMeses.RowCount -1 do
                  begin
                    ApronteDetalhe(i);
                    tquadra := 'Quadra:'+system.copy(sgMeses.Cells[1,i],1,3);
                    LinhaStr := IntToStr(posicao);

                    with Range[Letras[1]+LinhaStr,Letras[1+1]+LinhaStr].Interior do
                    begin
                       colorIndex := 15;
                       Pattern :=xlSolid;
                    end;
                    Range[Letras[1]+LinhaStr,Letras[1]+LinhaStr].Value2 :=
                    tquadra ;
                    //inc(posicao,1);
                    with SGMeses2 do
                    begin
                       for NumLinha := 0 To RowCount -1 do
                       begin
                         if (NumLinha = 0) then
                         begin
                            LinhaStr := IntToStr(posicao + Numlinha+1);
                            with Range[Letras[FixedCols]+LinhaStr,Letras[ColCount-1]+LinhaStr].Interior do
                            begin
                              colorIndex := 15;
                              Pattern :=xlSolid;
                            end;
                         end;
                         if ( NumLinha = (ListPer.Count+1)) then
                         begin
                            LinhaStr := IntToStr(posicao + Numlinha+1);
                            with Range[Letras[FixedCols]+LinhaStr,Letras[ColCount-1]+LinhaStr].Font do
                                bold := true;
                         end;
                         for numcol := FixedCols to ColCount-1 do
                         begin
                            LinhaStr := IntToStr(posicao + Numlinha+1);
                            if (numcol > FixedCols) and (NumLinha <> 0) then
                            begin
                               if cbunidade.ItemIndex <> 1 then
                                   Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat := '_(* ##.##0_);_(* (##.##0);_(* ""-""??_);_(@_)'
                               else
                                  Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat := '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';


                               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                                      checkstrtofloat( trim(Cells[numcol,numlinha]));
                            end
                            else
                               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                                     Cells[numcol,numlinha];
                          end;

                       end;
                       posicao := posicao + RowCount + 3;
                     end;
                  end;



              end;
            end;


            ActiveWorkBook.SaveAs(FileName,OleVariant(xlNormal),
                     '','',False,False,xlNochange,xlUserResolution,False,
                     EmptyPAram, EmptyPAram,EmptyPAram,LCID);
            Quit;
          finally
            Disconnect;
          end;

       end;
    end;
 end;

end;

end.
