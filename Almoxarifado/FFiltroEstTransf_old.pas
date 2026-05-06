unit FFiltroEstTransf_old;

interface

uses

    Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ActnList, NumEdit, StdCtrls, Mask, ComCtrls, Buttons, ExtCtrls,
   Db,DBctrls, DBGrids, funcoes_obj, NtableAdo,System.JSON,
   funcoesfiltro, funcoes_check, ufuncoes, funcoes_hist,   fPadraoOk,
     funcoes_NovoSelecao, funcoes_estoque,ADODB,funcoes_uti,funcoes_server,DBXJSON;
                                                           //

type
  TFrmFiltroEstTransf_old = class(TForm)
    Panel1: TPanel;
    Label1: TLabel;
    spMonta: TSpeedButton;
    sbLimpaFiltro: TSpeedButton;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    MaskEdit1: TMaskEdit;
    MaskEdit2: TMaskEdit;
    MaskEdit3: TMaskEdit;
    CBValor: TComboBox;
    EDValor: TEditNum;
    cbPesqMaterial: TComboBox;
    DsSaida: TDataSource;
    DsEntrada: TDataSource;
    adoMovestEntrada: TADODataSet;
    adoMovestSaida: TADODataSet;
    adoMovestSaidaid: TIntegerField;
    adoMovestSaidadata: TDateField;
    adoMovestSaidacod: TStringField;
    adoMovestSaidatipo: TStringField;
    adoMovestSaidaquant: TBCDField;
    adoMovestSaidapunit: TBCDField;
    adoMovestSaidadeposito: TStringField;
    adoMovestSaidaforn: TStringField;
    adoMovestSaidasetor: TStringField;
    adoMovestSaidagleba: TStringField;
    adoMovestSaidaquadra: TStringField;
    adoMovestSaidavalor: TBCDField;
    adoMovestSaidadoc: TStringField;
    adoMovestSaidadatac: TDateField;
    adoMovestSaidatipo2: TStringField;
    adoMovestSaidacodser: TStringField;
    adoMovestSaidatipo_cat: TStringField;
    adoMovestSaidaprod: TStringField;
    adoMovestSaidanum_mod: TStringField;
    adoMovestSaidacentro: TStringField;
    adoMovestSaidaobs: TStringField;
    adoMovestSaidamov_id: TBCDField;
    adoMovestSaidaquant_pa: TBCDField;
    adoMovestSaidaquant_fr: TBCDField;
    adoMovestSaidavlr_pa: TBCDField;
    adoMovestSaidavlr_fr: TBCDField;
    adoMovestSaidamuda_int: TBooleanField;
    adoMovestSaidanumero: TBCDField;
    adoMovestEntradaid: TIntegerField;
    adoMovestEntradadata: TDateField;
    adoMovestEntradacod: TStringField;
    adoMovestEntradatipo: TStringField;
    adoMovestEntradaquant: TBCDField;
    adoMovestEntradapunit: TBCDField;
    adoMovestEntradadeposito: TStringField;
    adoMovestEntradaforn: TStringField;
    adoMovestEntradasetor: TStringField;
    adoMovestEntradagleba: TStringField;
    adoMovestEntradaquadra: TStringField;
    adoMovestEntradavalor: TBCDField;
    adoMovestEntradadoc: TStringField;
    adoMovestEntradadatac: TDateField;
    adoMovestEntradatipo2: TStringField;
    adoMovestEntradacodser: TStringField;
    adoMovestEntradatipo_cat: TStringField;
    adoMovestEntradaprod: TStringField;
    adoMovestEntradanum_mod: TStringField;
    adoMovestEntradacentro: TStringField;
    adoMovestEntradaobs: TStringField;
    adoMovestEntradamov_id: TBCDField;
    adoMovestEntradaquant_pa: TBCDField;
    adoMovestEntradaquant_fr: TBCDField;
    adoMovestEntradavlr_pa: TBCDField;
    adoMovestEntradavlr_fr: TBCDField;
    adoMovestEntradamuda_int: TBooleanField;
    adoMovestEntradanumero: TBCDField;
      procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure sbConsultaClick(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);
    procedure spMontaClick(Sender: TObject);
    procedure sbSaidaClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);

    procedure dtData2Enter(Sender: TObject);
    procedure sbRecalculaClick(Sender: TObject);
    procedure tblLocalSaiCODGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblLocalSaiNewRecord(DataSet: TDataSet);



  private



   procedure MonteGrids;


    procedure tblEstMOvBeforePost(DataSet: TDataSet);
    procedure tblEstMOvBeforeDelete(DataSet: TDataSet);
    procedure tblEstMOvAfterPost(DataSet: TDataSet);

    { Private declarations }




  public
    { Public declarations }
    oPesquisa : TPesquisa;
    oSaida , oEntrada : TAdoFiltroEspecial;
    ListaDepositoSdo:TStringList;
    procedure Filtrosaida(tdata1,tdata2:TDateTime);
    procedure FiltroEntrada(tdata1,tdata2:TDateTime);
   // procedure AtualizeEsteSaldo(tdeposito,tcod:string);



//    function RecalculeVlrBruto(tdata:TdateTime;tgleba:string):TRegAssoc;


  end;




  ffuncao_Filtro = function(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):boolean;

const

   //EstMOv
  Data_EstMOv = 0;
  Cod_EstMOv = 1;
  Deposito_EstMOv = 2;
  Quant_EstMOv = 3;





var
  FrmFiltroEstTransf_old: TFrmFiltroEstTransf_old;

implementation

uses U_dmadoFinan, FTransfEst_old; //DmTrabalho,

{$R *.DFM}

procedure TFrmFiltroEstTransf_old.FormCreate(Sender: TObject);
var
Ano,Mes,Dia : word;
i:integer;
objdeposito : TDepositoSdo;
guarde : TObjDoc;
begin



 dmadofinan.AtualQuery('CADEST');


 with dmadofinan.qrCadMat do
begin
 filtered := false;
 dmadofinan.qrCadMat.Sort := 'DESCR';
 First;
 while not eof do
 begin
   guarde := TObjDoc.Create;
   guarde.tDoc :=FieldbyName('COD').asString;
   cbPesqMaterial.Items.AddObject(FieldbyName('DESCR').asString,guarde);
   Next;
 end;
 dmadofinan.qrCadMat.Sort := '';
 First;
// active := false;
end;


 oSaida := TAdoFiltroEspecial.create(self);
 with oSaida do
 begin
 // oTable.Name := 'TabSai';
  oTable  := adomovestsaida;
  dsSaida.DataSet := oTable;
  oTable.BeforePost := tblEstMOvBeforePost;

  oTable.BeforeDelete := tblEstMOvBeforeDelete;
  oTable.AfterPost := tblEstMOvAfterPost;
  oTable.OnNewRecord := tblLocalSaiNewRecord;
 end;

 oEntrada := TAdoFiltroEspecial.create(self);
 with oEntrada do
 begin
  oTable := adomovestentrada;                            //.Name := 'AdoMovestEntrada';

  dsEntrada.DataSet := oTable;

  oTable.BeforePost := tblEstMOvBeforePost;

  oTable.BeforeDelete := tblEstMOvBeforeDelete;
  oTable.OnNewRecord := tblLocalSaiNewRecord;

 end;

 adoMovestEntradacod.OnGetText := tblLocalSaiCODGetText;
 adoMovestSaidacod.OnGetText := tblLocalSaiCODGetText;

  DecodeDate(Date,Ano,Mes,Dia);

  Dia := 1;
  dtData1.Date := EncodeDate(Ano,Mes,Dia);
  dtData2.Date := ultimoDiaMes(Date);
  oPesquisa := TPesquisa.Create(self);
  oPesquisa.Parent := self;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;
  oPesquisa.Top  := Panel1.top + Panel1.Height+1;
  oPesquisa.width  := Self.Width - 2;
  oPesquisa.Height  := self.Height - oPesquisa.Top - 2;

   ListaDepositosdo :=SaldosEstoqueDeposito(self);
   MonteGrids();
end;






procedure TFrmFiltroEstTransf_old.FormDestroy(Sender: TObject);
begin

 oPesquisa.Destroy;
// oCadEst.Destroy;
 oSaida.Destroy;
 oEntrada.Destroy;
end;


procedure TFrmFiltroEstTransf_old.tblEstMOvBeforePost(DataSet: TDataSet);
var
// ind : integer;
 //oquery : Tquery;
 //ovalor:variant;
 str : string;
 arrayjson:TJSONARRAY;
 tid,tnumero:integer;
begin
  if (dataSet.FieldbyName('COD').asString = '') or
     (dataSet.FieldbyName('DEPOSITO').asString = '') then
  begin
     showMessage('Dados Incompletos');
     abort;
  end;
  if not(MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
  begin
     DataSet.Cancel;
     Abort;
     exit;
  end;
    str :='';
  if DataSet.State in [dsInsert] then
  begin
     // tid:=1;
      tnumero := 1;
      str := 'Select MAX(NUMERO)  from MOVEST';
      arrayjson :=   GenericoPesquisaCampo(str,DmAdoFinan.PATH_ESCRITOR);
      if (arrayjson.Size > 0) then
      begin
         //tid := strtoint(arrayjson.Get(0).Value)+1;
          tnumero := strtoInt(arrayjson.Get(0).Value)+1;
      end;
      if tnumero <> 0 then
        with DataSet do  FieldByName('NUMERO').asInteger := tnumero;
   //   if tid <> 0 then
     //   with DataSet do  FieldByName('ID').asInteger := tid;

   //  str := ConstruaInclusao((dataSet as TCustomADODataSet),'MOVEST');
  end;
  GraveRegistro(DataSet,dmadofinan.PATH_ESCRITOR,'MOVEST');
  {else
  if DataSet.State in [dsEdit] then
  begin
     str := ConstruaAlteracao((dataSet as TCustomADODataSet),'MOVEST','ID');
  end;
   if str <>'' then
  begin
     if not GenericoAdoEdite(str,dmadofinan.PATH_ESCRITOR) then
        ShowMessage('Problemas na Edição da tabela:MOVEST')
  end;   }


end;

procedure TFrmFiltroEstTransf_old.tblEstMOvAfterPost(DataSet: TDataSet);
begin
ListaDepositoSdo :=   AtualizeEsteSaldo(self,dataSet.FieldbyName('DEPOSITO').asString,dataSet.FieldbyName('COD').asString,ListaDepositoSdo);
end;


procedure TFrmFiltroEstTransf_old.tblEstMOvBeforeDelete(DataSet: TDataSet);
var
i :integer;

objdeposito : TDepositoSdo;
str:string;
begin
  if not(MessageDlg('Confirma Exclusao?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
  begin
     DataSet.Cancel;
     Abort;
     exit;
  end;

  i :=  ListaDepositoSdo.IndexOf(dataSet.FieldbyName('DEPOSITO').asString+dataSet.FieldbyName('COD').asString);
  if (i <> -1) then
  begin
    objdeposito := TDepositoSdo(ListaDepositoSdo.Objects[i]);
    if (UpperCase(dataset.Name) = UpperCase('AdoMovestEntrada')) then
      objdeposito.Entrada := objdeposito.Entrada - dataSet.FieldbyName('QUANT').AsFloat
    else
     objdeposito.Saida := objdeposito.saida - dataSet.FieldbyName('QUANT').AsFloat;
     objdeposito.Saldo := objdeposito.Entrada - objdeposito.Saida;
     ListaDepositoSdo.Objects[i] := objdeposito;
  end;

  DeleteRegistro(DataSet,dmadofinan.PATH_ESCRITOR,'MOVEST');

end;


procedure TFrmFiltroEstTransf_old.FiltroSaida(tdata1,tdata2:TDateTime);
var
datastring : string;
i:integer;
begin

 with oSaida do
 begin
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;

 datastring := oPesquisa.Criterio['Geral'].dump;
 if (datastring <> '') then
     datastring := datastring + ' AND ';

 datastring := datastring +
  ' (DATA >= CTOD('''+Formatdatetime('mm/dd/yyyy',dtdata1.Date) +''') ) AND  '+
    '(DATA <= CTOD('''+Formatdatetime('mm/dd/yyyy',dtdata2.Date) +''') ) AND '+
    ' (TIPO2 = ''T'') AND (TIPO = ''S'') AND '+
     ' ((COD <> '') AND (DEPOSITO <> '') )';

 osaida.oTable := DevolveQuery('SELECT * FROM MOVEST WHERE '+datastring+' ORDER BY DATA ',
                      dmadofinan.PATH_ESCRITOR,'',osaida.oTable);



 with osaida.oTable do
 begin
   First;
   while not(Eof = true)  do
   begin
      FuncaoSoma(oSaida.Campos,osaida.oTable,false);
     next;
   end;
 end;
 with oSaida do
 begin
    oTable.EnableControls;
    oTable.First;
 end;



end;

procedure TFrmFiltroEstTransf_old.FiltroEntrada(tdata1,tdata2:TDateTime);
var
i: integer;
datastring : string;
begin

 with oEntrada do
 begin
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;

 datastring := oPesquisa.Criterio['Geral'].dump;
 if (datastring <> '') then
     datastring := datastring + ' AND ';

 datastring := datastring +
  '(DATA >= CTOD('''+Formatdatetime('mm/dd/yyyy',dtdata1.Date) +''') ) AND  '+
    '(DATA <= CTOD('''+Formatdatetime('mm/dd/yyyy',dtdata2.Date) +''') ) AND '+
    ' (TIPO2 = ''T'') AND (TIPO = ''E'') AND '+
     ' ((COD <> '') AND (DEPOSITO <> '') )';

 oentrada.oTable := DevolveQuery('SELECT * FROM MOVEST WHERE '+datastring+' ORDER BY DATA ',
                      dmadofinan.PATH_ESCRITOR,'',oentrada.oTable);


 with oentrada.oTable do
 begin
   First;
   while not(Eof = true)  do
   begin
      FuncaoSoma(oentrada.Campos,oentrada.oTable,false);
     next;
   end;
 end;
 with oentrada do
 begin
    oTable.EnableControls;
    oTable.First;
 end;

end;








procedure TFrmFiltroEstTransf_old.sbConsultaClick(Sender: TObject);



var
i, ind , num: integer;

tret : boolean;
tlit : string;

begin


 oSaida.oTable.DisableControls;
 oEntrada.oTable.DisableControls;

{ if oSaida.Otable.Active = true then   oSaida.Otable.Active := false;
 if oEntrada.Otable.Active = true then oEntrada.Otable.Active := false;

 MonteGrids;

 DsEntrada.DataSet.active := true;
 DsSaida.DataSet.active := true;
 }
 FiltroSaida(DtData1.Date,DtData2.Date);

 FiltroEntrada(DtData1.Date,DtData2.Date);




 oSaida.oTable.EnableControls;
 oEntrada.oTable.EnableControls;



if FrmTransfEst_old <> nil then
begin
   FrmTransfEst_old.recomece := true;

end;
_OpenWindow( TFrmTransfEst_old,FrmTransfEst_old);

end;



procedure TFrmFiltroEstTransf_old.MonteGrids;
var
campo : TField;
begin
  with oSaida do
  begin

    Campos.Clear;
    Campos.Add('Data');
    Campos.Cabecalho[Campos.Count-1] := 'Data';
     Campos.Tamanho[Campos.Count-1] := 14;

    Campos.Add('COD');
    Campos.Cabecalho[Campos.Count-1] := 'Material';
    Campos.Tamanho[Campos.Count-1] := 35;

     Campos.Add('DEPOSITO');
     Campos.Cabecalho[Campos.Count-1] := 'Deposito';
     Campos.Tamanho[Campos.Count-1] := 20;

     Campos.Add('QUANT');
     Campos.Cabecalho[Campos.Count-1] := 'Quantidade';
     Campos.Soma[Campos.Count-1] := true;
  end;

  with oEntrada do
  begin
     Campos.Clear;
    Campos.Add('Data');
    Campos.Cabecalho[Campos.Count-1] := 'Data';
    Campos.Tamanho[Campos.Count-1] := 14;

    Campos.Add('COD');
    Campos.Cabecalho[Campos.Count-1] := 'Material';
     Campos.Tamanho[Campos.Count-1] := 35;

     Campos.Add('DEPOSITO');
     Campos.Cabecalho[Campos.Count-1] := 'Deposito';
     Campos.Tamanho[Campos.Count-1] := 20;

     Campos.Add('QUANT');
     Campos.Cabecalho[Campos.Count-1] := 'Quantidade';
     Campos.Soma[Campos.Count-1] := true;

  end;

end;



function ExisteForm(lClass : TFormClass; var fm_Var):boolean;
var
i : integer;
begin
result := false;
  for i := 0 to Application.MainForm.MdiChildCount-1 do
     if (Application.MainForm.MdiChildren[i].ClassType = lClass) and
        (Assigned(TForm(fm_var))) and (TForm(fm_var).Name = Application.MainForm.MdiChildren[i].Name) Then
          result := true;

end;





procedure TFrmFiltroEstTransf_old.sbLimpaFiltroClick(Sender: TObject);
var
i,j : integer;

begin

if oPesquisa.Pagina['Geral'] = nil then exit;

with oPesquisa.Pagina['Geral'] do
begin
   for i := 0 to NumLinhas do
      for j := 0 to 2 do
         if (oEdite[i,j] <> nil) and  (oEdite[i,j] is TWinControl) then
         begin
             TWinCOntrol(oEdite[i,j]).parent := self;
             TWinCOntrol(oEdite[i,j]).visible := false;
         end;
end;


oPesquisa.LimpaPaginas;




end;

procedure TFrmFiltroEstTransf_old.spMontaClick(Sender: TObject);
var
linhas,numcol, i :integer;
ind, indcontrol, ind2 : integer;

begin

  if oPesquisa.Pagina['Geral'] <> nil then exit;


  oPesquisa.Linhas.Add('QUANT');
  oPesquisa.Linhas.Cabecalho[oPesquisa.Linhas.Count-1,0] := 'Valor:';
  oPesquisa.Linhas.Funcao[oPesquisa.Linhas.Count-1,0] := @AdoCompareValor; // está no funcoes_check
  oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count-1,0] :=  CBValor;
  oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count-1,1] := EdValor;

  oPesquisa.Linhas.Add('COD');
  oPesquisa.Linhas.Cabecalho[oPesquisa.Linhas.Count-1,0] := 'Material:';
  oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count-1,0] :=  MaskEdit1;

  oPesquisa.Linhas.Add('DEPOSITO');
  oPesquisa.Linhas.Cabecalho[oPesquisa.Linhas.Count-1,0] := 'Deposito:';
  oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count-1,0] :=  MaskEdit2;

  oPesquisa.Linhas.Add('COD');
  oPesquisa.Linhas.Cabecalho[oPesquisa.Linhas.Count-1,0] := 'NomeMaterial:';
  oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count-1,0] :=  cbPesqMaterial;
  oPesquisa.Linhas.Funcao[oPesquisa.Linhas.Count-1,0] := @CompareComboBox;




  oPesquisa.NovaPagina('Geral');
  oPesquisa.Pagina['Geral'].Caption := '&1) Lançamentos';

  oPesquisa.ActivePageIndex := 0;


  //DataSource1.Dataset.Active := true;




end;

procedure TFrmFiltroEstTransf_old.sbSaidaClick(Sender: TObject);
begin
Close;
end;

procedure TFrmFiltroEstTransf_old.FormClose(Sender: TObject;
  var Action: TCloseAction);

begin
 If ExisteForm(TFrmTransfEst_old,FrmTransfEst_old) then
 begin
   FrmTransfEst_old.show;
   abort;
 end
 else
 begin
    action := caFree;
  end;

end;











procedure TFrmFiltroEstTransf_old.dtData2Enter(Sender: TObject);
begin
  with Sender as TDateTimePicker do
  begin
    if FormatDateTime('yyyymm',dtData1.Date) <> FormatDateTime('yyyymm',Date) then
    begin
       Date := UltimodiaMes(dtData1.Date);
    end;
 end;
end;

procedure TFrmFiltroEstTransf_old.sbRecalculaClick(Sender: TObject);

begin

 sbConsulta.Click;
end;

procedure TFrmFiltroEstTransf_old.tblLocalSaiCODGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
begin
 text := EstoqueDesc((Sender as TStringField).value);
end;

procedure TFrmFiltroEstTransf_old.tblLocalSaiNewRecord(DataSet: TDataSet);
begin
  with DAtaSet do
  begin
   FieldbyName('TIPO2').asString := 'T';
   if uppercase(Name) = Uppercase('AdoMovestEntrada') then
       FieldbyName('TIPO').asString := 'E'
   else
    if Uppercase(Name) = upperCase('AdoMovestSaida') then
       FieldbyName('TIPO').asString := 'S';

   FIELDBYnAME('data').ASDATETime := Date;


  end;
end;




end.
