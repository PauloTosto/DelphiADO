unit FFiltroEstMov;

interface

uses

    Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ActnList, NumEdit, StdCtrls, Mask, ComCtrls, Buttons, ExtCtrls,
   Db, DBctrls, DBGrids,  funcoes_obj,System.JSON,
   funcoesfiltro, funcoes_check,  ufuncoes, funcoes_hist,   fPadraoOk,
     funcoes_NovoSelecao, variants , funcoes_estoque,  ntableAdo,
  ADODB, criteriaclass,OleDB, funcoes_uti,funcoes_server,MetodoExposto, DBXJSON;//dbfuncoes,funcoes,
type
  TFrmFiltroEstMov = class(TForm)
    Panel1: TPanel;
    Label1: TLabel;
    spMonta: TSpeedButton;
    sbLimpaFiltro: TSpeedButton;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    sbRecalcula: TSpeedButton;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    MaskEdit1: TMaskEdit;
    MaskEdit2: TMaskEdit;
    MaskEdit3: TMaskEdit;
    CBValor: TComboBox;
    EDValor: TEditNum;
    cbTransferencia: TComboBox;
    DsCadEst: TDataSource;
    DsMovEst: TDataSource;
    ADOQRMOVEST: TADODataSet;
    ADOQRMOVESTid: TIntegerField;
    ADOQRMOVESTdata: TDateField;
    ADOQRMOVESTcod: TStringField;
    ADOQRMOVESTtipo: TStringField;
    ADOQRMOVESTquant: TBCDField;
    ADOQRMOVESTpunit: TBCDField;
    ADOQRMOVESTdeposito: TStringField;
    ADOQRMOVESTforn: TStringField;
    ADOQRMOVESTsetor: TStringField;
    ADOQRMOVESTgleba: TStringField;
    ADOQRMOVESTquadra: TStringField;
    ADOQRMOVESTvalor: TBCDField;
    ADOQRMOVESTdoc: TStringField;
    ADOQRMOVESTdatac: TDateField;
    ADOQRMOVESTtipo2: TStringField;
    ADOQRMOVESTcodser: TStringField;
    ADOQRMOVESTtipo_cat: TStringField;
    ADOQRMOVESTprod: TStringField;
    ADOQRMOVESTnum_mod: TStringField;
    ADOQRMOVESTcentro: TStringField;
    ADOQRMOVESTobs: TStringField;
    ADOQRMOVESTmov_id: TBCDField;
    ADOQRMOVESTquant_pa: TBCDField;
    ADOQRMOVESTquant_fr: TBCDField;
    ADOQRMOVESTvlr_pa: TBCDField;
    ADOQRMOVESTvlr_fr: TBCDField;
    ADOQRMOVESTmuda_int: TBooleanField;
    ADOQRMOVESTnumero: TBCDField;
    TABPROV: TADODataSet;
    TABPROVsetor: TStringField;
    TABPROVdeposito: TStringField;
    AdoQrCadEst: TADODataSet;
    AdoQrCadEstcod: TStringField;
    AdoQrCadEstdesc: TStringField;
    AdoQrCadEstunid: TStringField;
      procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure sbConsultaClick(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);
    procedure spMontaClick(Sender: TObject);
    procedure sbSaidaClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);

    procedure tblServicoCodSerGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblModeloCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure dtData2Enter(Sender: TObject);
    procedure sbRecalculaClick(Sender: TObject);
    procedure tblLocalMovEstCODGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblLocalMovEstUNID_CODGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblLocalMovEstNewRecord(DataSet: TDataSet);
    procedure tblEstMOvBeforePost(DataSet: TDataSet);

  private
    procedure MonteGrids;

    procedure tblEstMOvAfterPost(DataSet: TDataSet);
    procedure tblEstMOvBeforeDelete(DataSet: TDataSet);
    { Private declarations }

  public
    { Public declarations }
    oPesquisa : TPesquisa;
    oCadEst  : TAdoFiltroEspecial;//, oEstMov
    ado_oestmov : TAdoFiltroEspecial;

    ListaEvento : TStrings;
   // ListaDepositoSdo:TStringList;
   // oDepositoSdo : TSaldosEstoqueDeposito;
    dataref : Tdate;
    AdoSaldoDeposito : TAdoDataSet;
  //  TabProv : TAdoDataSet;
    procedure FiltroMestre(tdata1,tdata2:TDateTime);
    procedure FiltroEstMov(DataSet : TDataSet);
//    function RecalculeVlrBruto(tdata:TdateTime;tgleba:string):TRegAssoc;
  end;

  ffuncao_AdoFiltro = function(Pagina_Pesq:TTabSheet1; linha : integer):TList;




const
 // CadEst
  cod_CadEst = 0;
  Nome_CadEst = 1;
  VAlor_CadEst = 2;
  BVAlor_CadEst = 3;

   //EstMOv
  Data_EstMOv = 0;
  quadra_EstMOv = 1;
  Modelo_EstMOv = 2;
  Servico_EstMOv = 3;
  Quant_EstMOv = 4;
  Origem_EstMOv = 5;
  Unid_Estmov = 6;


var
  FrmFiltroEstMov: TFrmFiltroEstMov;


implementation

uses  FMovEst,U_dmadofinan; //DmTrabalho, dmfinanc,


{$R *.DFM}

procedure TFrmFiltroEstMov.FormCreate(Sender: TObject);
var
Ano,Mes,Dia : word;
begin
 AdoSaldoDeposito := TAdoDataSet.Create(self);
  dataref := strtodate('01/01/2000');
  AdoqrCadest := DevolveQuery('SELECT cod,DESCRI,unid from cadest order by cod',dmadofinan.PATH_ESCRITOR,
                '',AdoqrCadest);


  oCadEst := TAdoFiltroEspecial.create(self);

  with oCadEst do
  begin
    oTable := tabprov;
    dsCadEst.DataSet := oTable;
   // oTable.Name := 'TABPROV';
  end;
  tabprov := DevolveQuery('SELECT setor, deposito from movest where id = 0',dmadofinan.PATH_ESCRITOR,
                '',tabprov);



ado_oestmov := TAdoFiltroEspecial.Create(self);

 with Ado_oEstMov do
 begin
    oTable := AdoQrMovest;
    dsMovEst.DataSet := oTable;
    //otable.Name := 'ADOQRMOVEST';
    oTable.BeforePost := tblEstMOvBeforePost;
    oTable.AfterPost := tblEstMOvAfterPost;
    oTable.BeforeDelete := tblEstMOvBeforeDelete;
    oTable.OnNewRecord := tblLocalMovEstNewRecord;
 end;

 MonteGrids;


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

  // ListaDepositosdo :=SaldosEstoqueDeposito(self);
end;

procedure TFrmFiltroEstMov.FormDestroy(Sender: TObject);
begin

 AdoSaldoDeposito.Destroy;
 IF OCADEST <> NIL THEN
    ocadEst.Destroy;
//ListaEvento.Destroy;
oPesquisa.Destroy;
 IF ado_oEstMov <> NIL THEN
    ado_oEstMov.Destroy;
end;


procedure TFrmFiltroEstMov.tblEstMOvBeforePost(DataSet: TDataSet);
var
//AdoCommand : TAdoCommand;
serverclass : TServerMethods1Client;
str:string;
tid,tnumero:integer;
arrayjson:TJSONARRAY;
oExclua : TStrings;
begin
  if ((dataSet as TCustomADODataSet).FieldbyName('NUM_MOD').asString = '') or
     ((dataSet as TCustomADODataSet).FieldbyName('GLEBA').asString = '')
     or ((dataSet as TCustomADODataSet).FieldbyName('CODSER').asString = '') or
     ((dataSet as TCustomADODataSet).FieldbyName('COD').asString = '')
      then
  begin
     showMessage('Dados Incompletos');
     abort;
  end;
   if ((dataSet as TCustomADODataSet).FieldbyName('QUANT').asFloat = 0) then
  begin
     showMessage('Preencha Valor');
     abort;
  end;
   if ((dataSet as TCustomADODataSet).FieldbyName('DATA').asDateTime < strtodate('01/01/2000')) then
  begin
     showMessage('Data ???');
     abort;
  end;
  if ((dataSet as TCustomADODataSet).FieldbyName('DATA').asDateTime > (date + 100)) then
  begin
     showMessage('Data ???');
     abort;
  end;
  if ((dataSet as TCustomADODataSet).FieldbyName('DATA').asDateTime = DAtaVAzia()) then
  begin
     showMessage('Data ???');
     abort;
  end;



  if not(MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
  begin
     DataSet.Cancel;
     Abort;
  end;
  (dataSet as TCustomADODataSet).FieldbyName('TIPO').asString := 'S';
  if (dataSet as TCustomADODataSet).FieldbyName('SETOR').asString = '' then
     (dataSet as TCustomADODataSet).FieldbyName('SETOR').asString  :=
       SetorAtual( (dataSet as TCustomADODataSet).FieldbyName('GLEBA').asString);

  // rotina na inclusão de quaisquer movest em fev/2008
  // rotinas atraves de commando (inclusao e alteração)

  str :='';
  if DataSet.State in [dsInsert] then
  begin
  end;
  oExclua := TStringList.Create;
  DataSet.fieldbyName('VALOR').AsFloat := ptRoundup(DataSet.fieldbyName('QUANT').AsFloat * DataSet.fieldbyName('PUNIT').AsFloat,2);
  DataSet.fieldbyName('QUANT_FR').AsFloat := DataSet.fieldbyName('QUANT').AsFloat;
  oExclua.Add('UNID_COD');
  GraveRegistro(DataSet,dmadofinan.PATH_ESCRITOR,'MOVEST',oExclua);

end;

procedure TFrmFiltroEstMov.tblEstMOvAfterPost(DataSet: TDataSet);
var
filtro,str:string;
adoEsteSaldo : TAdoDataSet;
begin
filtro := '(DEPOSITO = '+QuotedStr((dataSet as TCustomADODataSet).FieldbyName('DEPOSITO').asString)+ ') AND '+
           '(COD = '+QuotedStr((dataSet as TCustomADODataSet).FieldbyName('COD').asString)+ ') ';

adoEsteSaldo := TAdoDataSet.Create(self);
str := 'SELECT movest.deposito, movest.cod ,'+
    ' SUM(iif((tipo=''E''),movest.quant,movest.quant*-1)) AS totquant '+
   ' FROM movest where '+filtro + ' AND '+
    ' movest.DATA >= CTOD('+QuotedStr(FormatDateTime('mm/dd/yyyy',Dataref))+') ' +
     ' AND movest.DATA <= CTOD('+QuotedStr(FormatDateTime('mm/dd/yyyy',Date))+') ' +
 '  GROUP BY deposito, movest.cod  ';

 adoEsteSaldo := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',adoEsteSaldo);
 if adoEsteSaldo.RecordCount = 0 then exit;

 filtro := '(DEPOSITO = '+QuotedStr((dataSet as TCustomADODataSet).FieldbyName('DEPOSITO').asString)+ ') '+
           'AND (COD = '+QuotedStr((dataSet as TCustomADODataSet).FieldbyName('COD').asString)+ ') ';
 AdoSaldoDeposito.Filter := filtro;
 AdoSaldoDeposito.Filtered := true;
 if AdoSaldoDeposito.RecordCount > 0 then
 begin
    AdoSaldoDeposito.Edit;
    AdoSaldoDeposito.FieldByName('TOTQUANT').asFloat := AdoesteSaldo.FieldByName('TOTQUANT').asFloat;
    AdoSaldoDeposito.Post;
 end;
 AdoSaldoDeposito.Filtered := false;

 // ListaDepositoSdo :=   AtualizeEsteSaldo(self,(dataSet as TCustomADODataSet).FieldbyName('DEPOSITO').asString,(dataSet as TCustomADODataSet).FieldbyName('COD').asString,ListaDepositoSdo);
end;



procedure TFrmFiltroEstMov.tblEstMOvBeforeDelete(DataSet: TDataSet);
var
i:integer;
objdeposito : TDepositoSdo;
serverclass : TServerMethods1Client;
str:string;
filtro:string;
begin
  if not(MessageDlg('Confirma Exclusao?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
  begin
     DataSet.Cancel;
     Abort;
  end;
  filtro := '(DEPOSITO = '+QuotedStr((dataSet as TCustomADODataSet).FieldbyName('DEPOSITO').asString)+ ') AND '+
           '(COD = '+QuotedStr((dataSet as TCustomADODataSet).FieldbyName('COD').asString)+ ') ';
AdoSaldoDeposito.Filter := filtro;
 AdoSaldoDeposito.Filtered := true;
 if AdoSaldoDeposito.RecordCount > 0 then
 begin
    AdoSaldoDeposito.Edit;
    AdoSaldoDeposito.FieldByName('TOTQUANT').asFloat := AdoSaldoDeposito.FieldByName('TOTQUANT').asFloat + DAtaSet.FieldByName('QUANT').asFloat;
    AdoSaldoDeposito.Post;
 end;
 AdoSaldoDeposito.Filtered := false;


  if (VarToStr( (DataSet  as  TCustomADODataSet).FieldbyName('ID').Value)  = '') then          //.State in [dsInsert] then
  begin
      DataSet.Cancel;
      exit;
  end
  else
  begin
    DeleteRegistro(DataSet,dmadofinan.PATH_ESCRITOR,'MOVEST');
   end;



end;

procedure TFrmFiltroEstMov.FiltroMestre(tdata1,tdata2:TDateTime);
var

i, ind: integer;
tret : boolean;
datastring :string;
//oAdoQuery  :  TAdoDataSet;

begin

// ListaEvento.Clear;
 with oCadEst do
 begin

     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;

 with ado_oEstMov do
 begin
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;


 datastring := oPesquisa.Criterio['Geral'].dump;
 if (datastring <> '') then
     datastring := datastring + ' AND ';

 datastring := datastring + '(DATA >= CTOD('''+Formatdatetime('mm/dd/yyyy',dtdata1.Date) +''') ) AND (DATA <= CTOD('''+Formatdatetime('mm/dd/yyyy',dtdata2.Date) +''') ) '+
     'AND (TIPO = ''S'')  AND (GLEBA <> '''') ';

                                                //, GLEBA, VALOR, TIPO, DATA
tabprov := DevolveQuery('SElect SETOR,DEPOSITO  from movest where '+datastring+ ' group by setor,deposito order by setor,deposito ',
              dmadofinan.PATH_ESCRITOR,'',tabprov);
 with oCadEst do
 begin
    oTable.EnableControls;
   // if oTable.active = false then oTable.active := true;
   // oTable.First;
 end;
end;


procedure TFrmFiltroEstMov.FiltroEstMov(DataSet : TDataSet);
var
i:integer;
datastring : string;
begin

 with ado_oEstMov do
 begin
     oTable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;

 end;


 datastring := oPesquisa.Criterio['Movimento'].dump;
 if (datastring <> '') then
     datastring := datastring + ' AND ';


 datastring := datastring + '(DATA >= CTOD('''+Formatdatetime('mm/dd/yyyy',dtdata1.Date) +''') ) AND (DATA <= CTOD('''+Formatdatetime('mm/dd/yyyy',dtdata2.Date) +''') ) '+
     ' AND (TIPO = ''S'')  AND (GLEBA <> '''' ) AND '+
     ' (SETOR = '''+DataSet.FieldbyName('SETOR').asString+''') AND '+
     ' (DEPOSITO = '''+DataSet.FieldbyName('DEPOSITO').asString+''') ';


  AdoQrMovEst := DevolveQuery('SElect * from movest where '+datastring + ' order by data '
                               ,DmAdoFinan.PATH_ESCRITOR,'',AdoQrMovEst);
with  AdoQrMovEst do
begin
  //  active := true;
   first;
   while not(Eof = true)  do
   begin
      with ado_oEstMov do
      for i := 0 to Campos.Count - 1 do
      begin
         if Campos.Soma[i]  then
            Campos.Total[i]  := Campos.Total[i] + fieldbyName(ado_oEstMov.Campos.Strings[i]).asFloat;
      end;
      Next;
   end;
 end;

 with ado_oEstMov do
 begin
  oTable.EnableControls;
  oTable.First;
 end;

end;


procedure TFrmFiltroEstMov.sbConsultaClick(Sender: TObject);
var
str:string;
begin

str := 'SELECT movest.deposito, movest.cod ,cadest.DESCRI as descricao, cadest.unid,'+
    ' SUM(iif((tipo=''E''),movest.quant,movest.quant*-1)) AS totquant '+
   ' FROM movest,cadest  where (movest.cod = cadest.cod) and '+
    ' movest.DATA >= CTOD('+QuotedStr(FormatDateTime('mm/dd/yyyy',Dataref))+') ' +
     ' AND movest.DATA <= CTOD('+QuotedStr(FormatDateTime('mm/dd/yyyy',Date))+') ' +
 '  GROUP BY deposito, movest.cod,cadest.DESCRI,cadest.unid  ORDER BY deposito, movest.cod ';

 AdoSaldoDeposito := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',adoSaldoDeposito);



 if (dtData2.Date = null ) or (DtData2.Date < DtData1.Date) then
    dtData2.Date  := DtData1.Date;

 FiltroMestre(DtData1.Date,DtData2.Date);

 oCadEst.oTable.AfterScroll := FiltroEstMov;

   oCadEst.oTable.First;


 oCadEst.oTable.EnableControls;
 ado_oEstMov.oTable.EnableControls;
 // as alteracoes que fa'co na oTable nao se refletem na dsassovMOV?
 dsCadEst.DataSet.Active := true;
 dsMovEst.DataSet.EnableControls;
 dsCadEst.DataSet.EnableControls;


if frmMovEst <> nil then
   frmMovEst.recomece := true;


_OpenWindow( TFrmMovEst,FrmMovEst);




end;



procedure TFrmFiltroEstMov.MonteGrids;
var
campo : TField;
begin
  with oCadEst do
  begin
//    oTable.Active := true;

    Campos.Clear;
    Campos.Add('SETOR');
    Campos.Cabecalho[Campos.Count-1] := 'Setor';
     Campos.Tamanho[Campos.Count-1] := 12;


     Campos.Add('DEPOSITO');
     Campos.Cabecalho[Campos.Count-1] := 'Deposito';
     Campos.Tamanho[Campos.Count-1] := 12;

  end;

  with ado_oEstMov do
  begin


   campo := oTable.FindField('NUM_MOD');
    if campo <> nil then
    begin
       campo.ongettext :=  tblModeloCodGetText;
       //campo.DisplayWidth := 20;
    end;

    campo := oTable.FindField('CODSER');
    if campo <> nil then
    begin
       campo.ongettext := tblServicoCodSerGetText;
       //campo.Size := 30;
    end;


     campo := otable.FindField('QUADRA');
     if campo <> nil then
     begin

       campo.onSetText := nil;
     end;

     campo := otable.FindField('COD');
     if campo <> nil then
     begin

       campo.onGetText := tblLocalMovEstCODGetText;
      // campo.Size := 30;
     end;

     Campos.Clear;
     Campos.Add('DATA');
     Campos.Cabecalho[Campos.Count-1] := 'Data';
     Campos.Tamanho[Campos.Count-1] := 10;

     Campos.Add('GLEBA');
     Campos.Cabecalho[Campos.Count-1] := 'Gleba';
     Campos.Tamanho[Campos.Count-1] := 8;

      Campos.Add('QUADRA');
      Campos.Cabecalho[Campos.Count-1] := 'Quadra';
      Campos.Tamanho[Campos.Count-1] := 8;

     Campos.Add('NUM_MOD');
     Campos.Cabecalho[Campos.Count-1] := 'Modelo';
     Campos.Tamanho[Campos.Count-1] := 17;

     Campos.Add('CODSER');
     Campos.Cabecalho[Campos.Count-1] := 'Serviço';
      //Campos.Cabecalho[Campos.Count-1] := 'Serviço ';
      Campos.Tamanho[Campos.Count-1] := 30;



      Campos.Add('COD');
      Campos.Cabecalho[Campos.Count-1] := 'Insumo';
       Campos.Tamanho[Campos.Count-1] := 30;

      Campos.Add('UNID_COD');  //campo lookup
      Campos.Cabecalho[Campos.Count-1] := 'Unidade';
      Campos.Tamanho[Campos.Count-1] := 8;

     campo := otable.FindField('UNID_COD');
     if campo <> nil then
     begin

       campo.onGetText := tblLocalMovEstUNID_CODGetText;
      // campo.Size := 30;
     end;




      Campos.AddValores('QUANT','Quant.',12,false,0);
      Campos.AddValores('PUNIT','Custo/Un',12,false,0);
      Campos.AddValores('VALOR','Valor R$',12,false,0);
  end;
end;

procedure TFrmFiltroEstMov.tblServicoCodSerGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
begin
     text := ServicoDesc((Sender as TStringField).value);
end;

procedure TFrmFiltroEstMov.tblModeloCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
begin
     text := ModeloDesc((Sender as TStringField).value);
end;

procedure TFrmFiltroEstMov.tblLocalMovEstUNID_CODGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
begin
    text := EstoqueUnid(ado_oestmov.oTable.FieldByName('COD').asString);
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





procedure TFrmFiltroEstMov.sbLimpaFiltroClick(Sender: TObject);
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

procedure TFrmFiltroEstMov.spMontaClick(Sender: TObject);

begin

  if oPesquisa.Pagina['Geral'] <> nil then exit;


  oPesquisa.Linhas.Add('VALOR');
  oPesquisa.Linhas.Cabecalho[oPesquisa.Linhas.Count-1,0] := 'Valor:';
  oPesquisa.Linhas.Funcao[oPesquisa.Linhas.Count-1,0] := @AdoCompareValor; // está no dmFinanc
  oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count-1,0] :=  CBValor;
  oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count-1,1] := EdValor;

  oPesquisa.Linhas.Add('SETOR');
  oPesquisa.Linhas.Cabecalho[oPesquisa.Linhas.Count-1,0] := 'Peq.Empresa(Setor):';
  oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count-1,0] :=  MaskEdit1;

  oPesquisa.Linhas.Add('GLEBA');
  oPesquisa.Linhas.Cabecalho[oPesquisa.Linhas.Count-1,0] := 'Centro Resultado(C.R.):';
  oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count-1,0] :=  MaskEdit2;




  oPesquisa.NovaPagina('Geral');
  oPesquisa.Pagina['Geral'].Caption := '&1) Dados Cadastro';



  oPesquisa.Linhas.Add('COD');
  oPesquisa.Linhas.Cabecalho[oPesquisa.Linhas.Count-1,0] := 'Codigo Material:';
  oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count-1,0] :=  MaskEdit3;
  oPesquisa.NovaPagina('Movimento');
  oPesquisa.Pagina['Movimento'].Caption := '&1) Lançamentos';






  oPesquisa.ActivePageIndex := 0;

end;

procedure TFrmFiltroEstMov.sbSaidaClick(Sender: TObject);
begin
Close;
end;

procedure TFrmFiltroEstMov.FormClose(Sender: TObject;
  var Action: TCloseAction);

begin
 If ExisteForm(TFrmMovEst,FrmMovEst) then
 begin
   frmMovEst.show;
   abort;
 end
 else
 begin
    action := caFree;
    if (oCadest <> nil) and
        (oCadEst.Otable.Active = true) then   oCadEst.Otable.Active := false;
 end;

end;

procedure TFrmFiltroEstMov.dtData2Enter(Sender: TObject);
begin
  with Sender as TDateTimePicker do
  begin
    if FormatDateTime('yyyymm',dtData1.Date) <> FormatDateTime('yyyymm',Date) then
    begin
       Date := UltimodiaMes(dtData1.Date);
    end;
 end;
end;

procedure TFrmFiltroEstMov.sbRecalculaClick(Sender: TObject);
begin
 sbConsulta.Click;
end;


procedure TFrmFiltroEstMov.tblLocalMovEstCODGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);

begin
  text := EstoqueDesc((Sender as TStringField).value);
end;

procedure TFrmFiltroEstMov.tblLocalMovEstNewRecord(DataSet: TDataSet);
begin

  with DAtaSet as TCustomADODataSet do
  begin
  if (oCadEst.otable.FieldbyName('SETOR').asString = '') or  (oCadEst.otable.FieldbyName('DEPOSITO').asString = '') then
  begin

        showMessage('Dados Mestre Faltando');
        abort;
        exit;
     end;

   FieldbyName('DATA').asDateTime := Date;
   FieldbyName('SETOR').asString := oCadEst.otable.FieldbyName('SETOR').asString;
   FieldbyName('DEPOSITO').asString := oCadEst.otable.FieldbyName('DEPOSITO').asString;

   FieldbyName('TIPO').asString := 'S';

  end;
end;


end.




