unit fcompara_Velho;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ExtCtrls, Buttons, StdCtrls, ComCtrls, Spin, Grids, Db, ADODB,funcoes_conversao,funcoes_server;

type
  TfrmCompara_Velho = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    CbProduto: TComboBox;
    sbBotaoOk: TSpeedButton;
    sgCompara: TStringGrid;
    sbTotais: TStatusBar;
    Label1: TLabel;
    Label2: TLabel;
    seAnos: TSpinEdit;
    dsSetores: TDataSource;
    cbUnidade: TComboBox;
    Label3: TLabel;
    AdoSegue: TADODataSet;
    adoSetores: TADODataSet;
    procedure FormActivate(Sender: TObject);
    procedure sbBotaoOkClick(Sender: TObject);
    procedure cbUnidadeChange(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

  NovoObj = class(TObject)
    cod : string;
  end;

  TPeriodos = class(TObject)
     data1 : TDateTime;
     data2 : TDateTime;
     total : double;
  end;


var
  frmCompara_Velho: TfrmCompara_Velho;

implementation
uses u_dmadofinan;
{$R *.DFM}

procedure TfrmCompara_Velho.FormActivate(Sender: TObject);
var
guarde : NovoObj;
Ano,Mes,Dia : word;
begin

dmadofinan.AtualQuery('CATPROD');

CbProduto.Items.Clear;
with dmadofinan.QrCatProd do
begin
 First;
 while not eof do
 begin
   guarde := NovoObj.Create;
   guarde.cod :=FieldbyName('COD').asString;
   CbProduto.Items.AddObject(FieldbyName('DESC').asString,guarde);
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

procedure TfrmCompara_Velho.sbBotaoOkClick(Sender: TObject);
var
tprod : string;
i,ind1,colunas,linhas : integer;
velhoCursor : TCursor;
ponto : Tpoint;
ListPer : TStringList;
data1,data2 : TDateTime;
Ano,Mes,Dia : word;
objperiodo : TPeriodos;
adoProduto : TAdoDataSet;
str : string;
begin
// pegue o sdo disponivel nas firmas pela ultima atualizacao
//e

ListPer := TStringList.Create;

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
  ListPer.AddObject(formatDateTime('yyyy',objPeriodo.Data1),objPeriodo);
  DEC(ind1,1);
end;
objperiodo := TPeriodos.Create;
objPeriodo.data1 := dtData1.DateTime;
objPeriodo.data2 := dtData2.DateTime;
objPeriodo.total := 0.00;
ListPer.AddObject(formatDateTime('yyyy',objPeriodo.Data1),objPeriodo);


velhoCursor := Screen.Cursor;
Screen.Cursor := crHourGlass;


tprod := '';
if (cbProduto.ItemIndex > - 1)  then
  tprod := NovoObj(cbProduto.Items.Objects[cbProduto.ItemIndex]).cod
else
  begin
  ShowMessage('Produto Não Selecionao');
  exit;
  end;

{with dmTRab.tblProduto do
begin
 active := true;
 indexName := 'IPro2';
end;

with QrSetores do
begin
 Close;

 With SQL do
 begin
    Clear;
    Add('SELECT Setores."DESC" as Descricao,COD FROM SETORES');
 end;
 prepare;
end;
 }
adoProduto := TAdoDataSet.Create(self);
{with AdoSegue do
begin
 Close;
 DataSource := dsSetores;
 Params.Clear;
 Params.CreateParam(ftDate,'PDATA1',ptunKnown);
 Params.CreateParam(ftString,'PPROD',ptunKnown);
 Params.CreateParam(ftDate,'PDATA2',ptunKnown);
 Params.CreateParam(ftString,'PCOD',ptunKnown);
 With SQL do
 begin
   Clear;
   Add('Select sum(Quant) as totQuant  FROM Produto');
   Add(' where ');
   Add(' ( DATAP BETWEEN :PDATA1 and :PDATA2)');
   Add(' and (PROD = :PPROD)');
   Add(' and (SETOR = :PCOD)');
 end;
  Prepare;
end;
}



with SgCompara do
begin
   enabled := false;
   visible := false;
   sbTotais.visible := false;
   ponto := GetAveCharSize(Canvas);
   for ind1 := 0 to RowCount - 1 do
       Rows[ind1].Clear;
   for ind1 := 0 to ColCount - 1 do
       Cols[ind1].Clear;



   ColCount := ListPer.Count + 2;  // data ,produto, entrega, fecha, saldo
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
   Cells[colunas,linhas] :=  'Setores';
   ColWidths[colunas] := 25 * ponto.x;
   INC(Colunas,1);

   for i := 0 to ListPer.Count-1 do
   begin
        Cells[colunas,linhas] := completestring(Canvas,ListPer.Strings[i],ColWidths[Colunas],false);
        ColWidths[colunas] := 10* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
        INC(Colunas,1);
   end;

   //QrSetores.Open;


   colunas := FixedCols;

   objPeriodo := TPeriodos(ListPer.Objects[0]);
   data1 := objPeriodo.Data1;

   objPeriodo := TPeriodos(ListPer.Objects[ ListPer.Count-1]);
   data2 := objPeriodo.Data2;
   linhas  := FixedRows;
   dmadofinan.AtualQuery('SETORES');
   dmadofinan.QrSetores.First;
   //
   while not(dmadofinan.QrSetores.Eof)  do
   begin
     if (RowCount-1) < linhas then
          RowCount := Linhas + 1;

    str := 'Select sum(Quant) as totQuant  FROM Produto '+
   ' where '+
   ' ( DATAP BETWEEN CTOD('''+Formatdatetime('mm/dd/yyyy',Data1) +''') and CTOD('''+Formatdatetime('mm/dd/yyyy',Data2) +''') ) '+
      ' and (PROD = '''+tprod+''') ' +
   ' and (SETOR = '''+dmadofinan.QrSetores.FieldbyName('COD').asString+''') ';

     adoSegue := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',adosegue);
     if adoSegue.FieldByName('TotQuant').isNull then
     begin
         dmadofinan.QrSetores.next;
         continue;
     end;
     Cells[1,linhas] :=  dmadofinan.QrSetores.FieldbyName('Desc').asString;
     for i := 0 to ListPer.Count-1 do
     begin
        objPeriodo := TPeriodos(ListPer.Objects[i]);
        str := 'Select sum(Quant) as totQuant  FROM Produto '+
        ' where '+
        ' ( DATAP BETWEEN CTOD('''+Formatdatetime('mm/dd/yyyy',objPeriodo.Data1) +''') and CTOD('''+Formatdatetime('mm/dd/yyyy',objPeriodo.Data2) +''') ) '+
          ' and (PROD = '''+tprod+''') ' +
         ' and (SETOR = '''+dmadofinan.QrSetores.FieldbyName('COD').asString+''') ';

       adoSegue := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',adosegue);
      if cbunidade.ItemIndex <> 1 then
           Cells[2+i,linhas] := CompleteString(Canvas,floattostrf(adoSegue.FieldByName('TotQuant').asFloat,ffnumber,12,2),ColWidths[2+i],false)
        else
           Cells[2+i,linhas] := CompleteString(Canvas,floattostrf(transfUnid(adoSegue.FieldByName('TotQuant').asFloat,true),ffnumber,12,2),ColWidths[2+i],false);
        objPeriodo.total := objPeriodo.total + adoSegue.FieldByName('TotQuant').asFloat;
        ListPer.Objects[i] := objPeriodo;
     end;
     INC(linhas,1);
     dmadofinan.QrSetores.Next;
   end;

   Width  := 20;
   Height := DefaultRowHeight * RowCount;
   if (ListPer.Count-1 > 0) then
   begin
      sbTotais.Panels.clear;
      for i := 0 to ListPer.Count-1 do
          sbTotais.Panels.Add;
   end;
   sbTotais.Left := Left;
   for i := 0 to (ColCount - 1) do
   begin
      Width := Width + ColWidths[i]+1;
      if i < 2 then
      begin
         sbTotais.Left := sbTotais.Left + ColWidths[i]+1;
      end;
   end;
   sbTotais.Top := Top + Height + 5;
   sbTotais.Width := 0;
   for i := 0 to (sbTotais.Panels.Count - 1) do
   begin
       sbTotais.Panels.Items[i].Width := ColWidths[2+i]+1;
       sbTotais.Width := sbTotais.Width + ColWidths[2+i]+1
   end;
   for i := 0 to ListPer.Count-1 do
   begin
      objPeriodo := TPeriodos(ListPer.Objects[i]);
      if cbunidade.ItemIndex <> 1 then
         sbTotais.Panels.Items[i].text  := CompleteString(Canvas,floattostrf(objPeriodo.total,ffnumber,12,2),ColWidths[2],false)
      else
         sbTotais.Panels.Items[i].text  := CompleteString(Canvas,floattostrf(transfUnid(objPeriodo.total,true),ffnumber,12,2),ColWidths[2],false);
   end;
   enabled := true;
   visible := true;
   sbTotais.Visible := true;
end;
ListPer.Free;
Screen.Cursor := velhoCursor;
end;




procedure TfrmCompara_Velho.cbUnidadeChange(Sender: TObject);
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
          for colun := 2 to ColCount-1 do
          begin
              if Cells[colun,lin] <> '' then
                 Cells[colun,lin] :=
                 completestring(Canvas,floattostrf(transfUnid(checkstrtofloat(Cells[colun,lin]),ParaArroba),ffnumber,12,2),ColWidths[Colun],false);
          end;
      end;
      sbTotais.Visible := false;
      for colun := 0 to (sbTotais.Panels.Count - 1) do
          sbTotais.Panels[colun].text :=
         completestring(Canvas,floattostrf(transfUnid(checkstrtofloat(sbTotais.Panels[colun].text),ParaArroba),ffnumber,12,2),ColWidths[2],false);
      visible := true;
      sbTotais.Visible := true;
   end;
end;
end;


procedure TfrmCompara_Velho.FormClose(Sender: TObject; var Action: TCloseAction);
begin
action := CAFREE;
end;

end.
