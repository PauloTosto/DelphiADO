unit FSselOrdemParc;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, ExtCtrls, Db, DBCtrls,  Buttons, ComCtrls, Grids,
  DBGrids, funcoes_server, AdoDb,Mask,
     ntableAdo,  // DBFuncoes,
    DBXJSON,funcoes_uti,funcoes_conversao;
//DbTables;

type
  TfrmSelOrdemParc = class(TForm)
    Panel1: TPanel;
    Label1: TLabel;
    CbProduto: TComboBox;
    Label2: TLabel;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    SpOk: TSpeedButton;
    dsPVendas: TDataSource;
    DBGridPVenda: TDBGrid;
    sbNovo: TSpeedButton;
    sbEdita: TSpeedButton;
    Label3: TLabel;
    medSafra: TMaskEdit;
    sbExclui: TSpeedButton;
    adoPVendas: TADODataSet;
    adoPesqCont: TADODataSet;
    procedure FormActivate(Sender: TObject);
    procedure dtData1Change(Sender: TObject);
    procedure SpOkClick(Sender: TObject);
    procedure sbNovoClick(Sender: TObject);
    procedure sbEditaClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure FormDestroy(Sender: TObject);
    procedure dtData2Change(Sender: TObject);
    procedure MonteGrids;
  private



    { Private declarations }
  public
    { Public declarations }

     oFiltro : TAdoFiltroEspecial;
  end;

 NovoObj = class(TObject)
  cod : string;
 end;


var
  frmSelOrdemParc: TfrmSelOrdemParc;

implementation
uses u_dmadofinan, FOrdemParc;//, Reindexar;
{$R *.DFM}

procedure TfrmSelOrdemParc.FormCreate(Sender: TObject);
var
adoCatProd : TadoDataSet;
guarde : NovoObj;
tprod,str : string;
begin
tprod := '  1';
adoCatProd := TAdoDataSet.Create(self);

adoCatProd :=
  DevolveQuery('SELECT * FROM  CATPROD ORDER BY COD',dmadofinan.PATH_TRABALHO,'', adoCatProd);

CbProduto.Items.Clear;
with adoCatProd do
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


 Application.CreateForm(TFrmOrdemParc,FrmOrdemParc);
{ QrTotPVendas.Params.Clear;
 QrTotPVendas.Params.CreateParam(ftDate,'PDATA1',ptunKnown);

 QrTotPVendas.Params.CreateParam(ftDate,'PDATA2',ptunKnown);

 QrTotPVendas.Params.CreateParam(ftString,'PPROD',ptunKnown);
 QrPVendas.Params.CreateParam(ftString,'PSAFRA',ptunKnown);

 With QrTotPVendas.SQL do
 begin
    Clear;
    Add('Select prod,Safra,sum(quant) as totquant,sum(valor) as totvalor from PFECHA');
    Add(' where data BETWEEN :PDATA1 and :PDATA2');
    Add(' and PROD = :PPROD');
    Add(' and SAFRA = :PSAFRA');
    Add(' Group by prod,safra');

 end;

 QrTotPVendas.Prepare;

 With QrPVendas do
 begin
   Params.Clear;
   Params.CreateParam(ftDate,'PDATA1',ptunKnown);
   Params.CreateParam(ftDate,'PDATA2',ptunKnown);
   Params.CreateParam(ftString,'PPROD',ptunKnown);
   Params.CreateParam(ftString,'PSAFRA',ptunKnown);
   with SQL do
   begin
     Clear;
     Add('Select prod,data,Safra,cont, sum(quant) as totquant,sum(valor) as totvalor ,(sum(valor)/sum(quant)) as preco  from PFECHA');
     Add(' where data BETWEEN :PDATA1 and :PDATA2');
     Add(' and PROD = :PPROD');
     Add(' and SAFRA = :PSAFRA');
     Add(' Group by prod,safra,cont,data');
   end;

   Prepare;

 end;}
 sbEdita.Enabled := false;
 sbExclui.Enabled := false;
 oFiltro := TAdoFiltroEspecial.Create(self);
  str :=   'Select prod,data,Safra,cont, sum(quant) as totquant,sum(valor) as totvalor ,(sum(valor)/sum(quant)) as preco  from PFECHA '+
    ' where  ' +

    ' (DATA BETWEEN '+
     ' CTOD(''' + formatdatetime('mm/dd/yyyy', dtData1.DateTime) + ''') AND  '
    + 'CTOD(''' + formatdatetime('mm/dd/yyyy', dtData2.DateTime) +    ''') ) AND '+
   ' (PROD = '''+tprod+''') AND '+
   ' (SAFRA = '''+medSafra.Text+''') '+
   ' Group by prod,safra,cont,data';

 adoPVendas := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'', adoPVendas);

 with oFiltro do
 begin
   otable := adoPVendas;
   dbGrid := DBGridPVenda;
   dsPVendas.DataSet := otable;
 end;
 DBGridPVenda.DataSource := dsPVendas;
 MonteGrids;
 oFiltro.ConfigureDBGrid;




end;


procedure TfrmSelOrdemParc.FormActivate(Sender: TObject);
var

dia,mes,ano:Word;
begin
// adoPVendas
//

//if dmTRab.tblCatProd.Active = false then
  // dmTRab.tblCatProd.Active := true;


medSafra.text := formatDatetime('yyyy',dtData1.DateTime);


DecodeDate(Date,Ano,Mes,Dia);
// inicio safra
Dia := 1;
dtData1.DateTime := EncodeDate(Ano,Mes,Dia);
inc(Mes,1);
if mes > 12 then
begin
   INC(Ano,1);
   mes := 1;
end;
dtData2.DateTime := EncodeDate(Ano,Mes,Dia) - 1;

end;


procedure TfrmSelOrdemParc.MonteGrids;
begin
  //
  with oFiltro do
    begin

      Campos.Clear;
      Campos.AddValores('DATA', 'DATA', 8, false, 0);
      Campos.AddValores('SAFRA', 'SAFRA', 8, false, 0);
      Campos.AddValores('CONT', 'Ordem N.', 8, false, 0);
      Campos.AddValores('totQUANT', 'QUANT', 12, false, 0);
       Campos.AddValores('totVALOR', 'VALOR', 12, false, 0);
        Campos.AddValores('PRECO', 'PRECO', 12, false, 0);



    end;

end;





procedure TfrmSelOrdemParc.dtData1Change(Sender: TObject);
begin
  dtData2.MinDate := TDateTimePicker(Sender).DateTime;
end;

procedure TfrmSelOrdemParc.SpOkClick(Sender: TObject);
var
tprod : string;
str : string;
begin

tprod := '';
if (cbProduto.ItemIndex > - 1)  then
  tprod := NovoObj(cbProduto.Items.Objects[cbProduto.ItemIndex]).cod
else
  begin
  ShowMessage('Tema Não Selecionao');
//  exit;
  end;
if medSafra.text = '' then
begin
   ShowMessage('Informe Safra');
   exit;
end;

//with FrmOrdemParc do
//begin




 //if QrPVendas.Active = true then QrPVendas.Active := false;


 //DBGridPVenda.Columns.Clear;

  str :=   'Select prod,data,Safra,cont, sum(quant) as totquant,sum(valor) as totvalor ,(sum(valor)/sum(quant)) as preco  from PFECHA '+
    ' where  ' +

    ' (DATA BETWEEN '+
     ' CTOD(''' + formatdatetime('mm/dd/yyyy', dtData1.DateTime) + ''') AND  '
    + 'CTOD(''' + formatdatetime('mm/dd/yyyy', dtData2.DateTime) +    ''') ) AND '+
   ' (PROD = '''+tprod+''') AND '+
   ' (SAFRA = '''+medSafra.Text+''') '+
   ' Group by prod,safra,cont,data';

 adoPVendas := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'', adoPVendas);

 frmOrdemParc.tProd  := tprod;
 frmOrdemParc.tsafra := medSafra.Text;


{ QrPVendas.Open;

 QrpVendas.FieldbyName('DATA').EditMask := '99/99/9999;1; ';
 with QrpVendas.FieldbyName('totQUANT') as TFloatField do
 begin
    EditFormat := '#,###,##0.00';
    DisplayFormat := '#,###,##0.00';
 end;
 with QrpVendas.FieldbyName('totVALOR') as TFloatField do
 begin
    EditFormat := '#,###,##0.00';
    DisplayFormat := '#,###,##0.00';
 end;
 with QrpVendas.FieldbyName('Preco') as TFloatField do
 begin
    EditFormat := '##,##0.00000';
    DisplayFormat := '##,##0.00000';
 end;

 DsPVendas.DataSet := QrPVendas;

 //if not(QrPVendas.RecordCount = 0) then
// begin

QrpVendas.First;}
if not adoPVendas.FieldByName('Prod').isNull then
begin
   sbEdita.Enabled := true;
   //sbExclui.Enabled := true;
end
else
begin
   sbEdita.Enabled := false;
   sbExclui.Enabled := false;
end;

{if not(QrpVendas.FieldbyNAme('SAFRA').asstring = '') then
begin
  DBGridPVenda.DataSource := DsPVendas;
  DBGridPVenda.Columns.Clear;
try

  DBGridPVenda.Columns.Add;
  DBGridPVenda.Columns[0].Title.caption := 'Data ';
  DBGridPVenda.Columns[0].Field := QrpVendas.FieldbyName('DATA');

  DBGridPVenda.Columns.Add;
  DBGridPVenda.Columns[1].Title.Caption := 'Safra';
  DBGridPVenda.Columns[1].Field := QrpVendas.FieldbyName('SAFRA');

  DBGridPVenda.Columns.Add;
  DBGridPVenda.Columns[2].Title.Caption := 'Ordem N.';
  DBGridPVenda.Columns[2].Field := QrpVendas.FieldbyName('CONT');

  DBGridPVenda.Columns.Add;
  DBGridPVenda.Columns[3].Title.Caption := 'Quant.';
  DBGridPVenda.Columns[3].Field := QrpVendas.FieldbyName('totQUANT');

  DBGridPVenda.Columns.Add;
  DBGridPVenda.Columns[4].Title.Caption := 'Valor';
  DBGridPVenda.Columns[4].Field := QrpVendas.FieldbyName('totVALOR');

  DBGridPVenda.Columns.Add;
  DBGridPVenda.Columns[5].Title.Caption := 'Preco';
  DBGridPVenda.Columns[5].Field := QrpVendas.FieldbyName('Preco');


  DBGridPVenda.ReadOnly := true;
except
  DBGridPVenda.Columns.Clear;
end;
 }

end;
  // end;

{// DsPVendas.DataSet := QrpVendas;
// DBGridPVenda.DataSource := DsPVendas;


//end; }



procedure TfrmSelOrdemParc.sbNovoClick(Sender: TObject);
var
tsafra : string;
tcont, tprod  : string;
tnum : integer;
str :string;
begin

tsafra := medSafra.Text;
if tsafra = '' then
begin
   ShowMessage('Informe Safra');
   Exit;
end;
tprod := '';
if (cbProduto.ItemIndex > - 1)  then
   tprod := NovoObj(cbProduto.Items.Objects[cbProduto.ItemIndex]).cod
else
 begin
   ShowMessage('Informe Produto');
   Exit;
 end;
str :=   'Select safra,prod,cont from PFECHA'+
    ' where SAFRA = '''+tsafra+''''+
    ' and PROD =  '''+tprod+''''+
    ' Group by prod,safra,cont';

adoPesqCont := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',adoPesqCont);
adoPesqCont.Last;
tcont := adoPesqCont.FieldByName('CONT').asString;
if tcont = '' then
   tcont := '0';

if strlen(pchar(tcont)) > 3 then delete(tcont,3,1);
tnum  := NumeroValido(tcont,3);
tcont := inttostr(tnum+1);
while strlen(PChar(tcont)) < 3 do tcont := ' '+tcont;

frmOrdemParc.tsafra := tsafra;
frmOrdemParc.tprod := tprod;
frmOrdemParc.tcont := tcont;

//frmOrdemParc.edPreco.OnChange := nil;
frmOrdemParc.edPreco.Text := '';
//frmOrdemParc.edPreco.OnExit := frmOrdemParc.edPrecoChange;

if frmOrdemParc.ShowModal = mrok then
begin
  adopVendas.DisableControls;

   str :=   'Select prod,data,Safra,cont, sum(quant) as totquant,sum(valor) as totvalor ,(sum(valor)/sum(quant)) as preco  from PFECHA '+
    ' where  ' +

    ' (DATA BETWEEN '+
     ' CTOD(''' + formatdatetime('mm/dd/yyyy', dtData1.DateTime) + ''') AND  '
    + 'CTOD(''' + formatdatetime('mm/dd/yyyy', dtData2.DateTime) +    ''') ) AND '+
   ' (PROD = '''+tprod+''') AND '+
   ' (SAFRA = '''+medSafra.Text+''') '+
   ' Group by prod,safra,cont,data';

 adoPVendas := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'', adoPVendas);
  adopVendas.EnableControls;
  adopVendas.First;
  if not adopVendas.FieldByName('Prod').isNull then
  begin
     sbEdita.Enabled := true;
    // sbExclui.Enabled := true;
  end
  else
  begin
     sbEdita.Enabled := false;
     sbExclui.Enabled := false;
  end;


end;



end;

procedure TfrmSelOrdemParc.sbEditaClick(Sender: TObject);
var
tsafra : string;
tcont, tprod  : string;
tnum : integer;
tpreco : string;
begin
with adoPVendas do
begin
 tsafra := FieldbyName('SAFRA').asString;
 tprod  := FieldbyName('PROD').asString;
 tcont  := FieldbyName('CONT').asString;
 tpreco :=  FieldbyName('Preco').asstring;
end;

frmOrdemParc.tsafra := tsafra;
frmOrdemParc.tprod := tprod;
frmOrdemParc.tcont := tcont;
//frmOrdemParc.edPreco.OnChange := nil;
frmOrdemParc.edPreco.Text := tpreco;
//frmOrdemParc.edPreco.OnChange := frmOrdemParc.edPrecoChange;
if frmOrdemParc.ShowModal = mrOk then
begin
  {QrPVendas.Close;

  QrPVendas.Open;
  QrpVendas.FieldbyName('DATA').EditMask := '99/99/9999;1; ';
    with QrpVendas.FieldbyName('totQUANT') as TFloatField do
    begin
      EditFormat := '#,###,##0.00';
      DisplayFormat := '#,###,##0.00';
    end;
    with QrpVendas.FieldbyName('totVALOR') as TFloatField do
    begin
       EditFormat := '#,###,##0.00';
       DisplayFormat := '#,###,##0.00';
    end;
    with QrpVendas.FieldbyName('Preco') as TFloatField do
    begin
       EditFormat := '##,##0.00000';
       DisplayFormat := '##,##0.00000';
    end;
   }
end;

end;






procedure TfrmSelOrdemParc.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
Action := CAFREE;
end;

procedure TfrmSelOrdemParc.FormDestroy(Sender: TObject);
begin
FrmOrdemParc.Destroy;
end;

procedure TfrmSelOrdemParc.dtData2Change(Sender: TObject);
var
aa,mm,dd : word;
begin
 //if editesafra.Text = '' then
 begin
    with Sender as TDateTimePicker do
    begin
       DecodeDate(DateTime,aa,mm,dd);
       if mm < 4 then
          aa := aa + 1;
       medSafra.Text := inttostr(aa);
    end;
 end;

end;

end.
