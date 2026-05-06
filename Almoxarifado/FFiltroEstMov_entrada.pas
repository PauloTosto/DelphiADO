unit FFiltroEstMov_entrada;

interface

uses

    Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ActnList, NumEdit, StdCtrls, Mask, ComCtrls, Buttons, ExtCtrls,
   Db, DBctrls, DBGrids, NtableaDO, funcoes_obj,System.Json,
   funcoesfiltro, funcoes_check,  ufuncoes, funcoes_hist,   fPadraoOk,
     funcoes_NovoSelecao, variants,funcoes_server,adodb,funcoes_uti;


type
  TFrmFiltroEstMov_entrada = class(TForm)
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
    cbTransferencia: TComboBox;
    DsMovEst: TDataSource;
    adoMovest: TADODataSet;
    adoMovestid: TIntegerField;
    adoMovestdata: TDateField;
    adoMovestcod: TStringField;
    adoMovesttipo: TStringField;
    adoMovestquant: TBCDField;
    adoMovestpunit: TBCDField;
    adoMovestdeposito: TStringField;
    adoMovestforn: TStringField;
    adoMovestsetor: TStringField;
    adoMovestgleba: TStringField;
    adoMovestquadra: TStringField;
    adoMovestvalor: TBCDField;
    adoMovestdoc: TStringField;
    adoMovestdatac: TDateField;
    adoMovesttipo2: TStringField;
    adoMovestcodser: TStringField;
    adoMovesttipo_cat: TStringField;
    adoMovestprod: TStringField;
    adoMovestnum_mod: TStringField;
    adoMovestcentro: TStringField;
    adoMovestobs: TStringField;
    adoMovestmov_id: TBCDField;
    adoMovestquant_pa: TBCDField;
    adoMovestquant_fr: TBCDField;
    adoMovestvlr_pa: TBCDField;
    adoMovestvlr_fr: TBCDField;
    adoMovestmuda_int: TBooleanField;
    adoMovestnumero: TBCDField;
    AdoQrCadEst: TADODataSet;
    AdoQrCadEstcod: TStringField;
    AdoQrCadEstdesc: TStringField;
    AdoQrCadEstunid: TStringField;
    adoMovestUNID_COD: TStringField;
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
    procedure adoMovestfornGetText(Sender: TField; var Text: string;
      DisplayText: Boolean);

  private
      procedure MonteGrids;


    procedure tblEstMOvBeforePost(DataSet: TDataSet);


    procedure tblEstMOvBeforeDelete(DataSet: TDataSet);
    { Private declarations }




  public
    { Public declarations }
    oPesquisa : TPesquisa;
    oEstMov : TAdoFiltroEspecial;


 //   TabProv : TTable;
    procedure FiltroMestre(tdata1,tdata2:TDateTime);



//    function RecalculeVlrBruto(tdata:TdateTime;tgleba:string):TRegAssoc;


  end;
  ffuncao_Filtro = function(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):boolean;
  function fTesteCompra(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;


const

   //EstMOv

  DATA_Est = 0;
  Items_Est = 1;
  Quant_Est = 2;
  valor_Est = 3;
  Deposito_Est = 4;

  Setor_Est = 5;
  Gleba_Est = 6;
  Modelo_Est = 7;
  Servico_Est = 8;

  Doc_Est = 9;

// function fTesteCompra(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;


var
  FrmFiltroEstMov_entrada: TFrmFiltroEstMov_entrada;

implementation

uses u_dmadofinan, FMovEst_Entrada;

{$R *.DFM}

procedure TFrmFiltroEstMov_entrada.FormCreate(Sender: TObject);
var
Ano,Mes,Dia : word;

begin

   AdoqrCadest := DevolveQuery('SELECT cod,DESCRI,unid from cadest order by cod',dmadofinan.PATH_ESCRITOR,
                '',AdoqrCadest);


   adoMovest :=   DevolveQuery('select movest.*,Cadest.unid as UNID_COD  from movest,cadest where (movest.id = 0) and (cadest.COD = movest.COD) ',dmadofinan.PATH_ESCRITOR,
                '',adoMovest);

  oEstMov := TAdoFiltroEspecial.create(self);
 // dsMovEst.DataSet :=  dmtrab.tblEstMOv;


 with oEstMov do
 begin
  //oTable.Name := 'TabEstMOv';
  oTable := adoMovest;
  dsMovEst.DataSet := oTable;
  oTable.BeforePost := tblEstMOvBeforePost;
  oTable.BeforeDelete := tblEstMOvBeforeDelete;
 end;




// adoMovestcod.OnGetText := tblLocalMovEstCODGetText;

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

  MonteGrids;

end;

procedure TFrmFiltroEstMov_entrada.FormDestroy(Sender: TObject);
begin
 oPesquisa.Destroy;
 oEstMov.Destroy;
end;


procedure TFrmFiltroEstMov_entrada.tblEstMOvBeforePost(DataSet: TDataSet);

var
 ind : integer;
arrayjson :TJSONARRAY;
tid,tnumero:integer;
str:string;
oExclua : TStrings;
begin
  if DataSet.State in [dsInsert] then
  begin
     showMessage('Não é possivel INclusao');
     DataSet.Cancel;
     Abort;
  end;
  if not (MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
  begin
     DataSet.Cancel;
     Abort;
  end;
  dataset.FieldByName('DATAC').AsDatetime := dataset.fieldbyname('DATA').ASDATETIME;
    str :='';
  if DataSet.State in [dsInsert] then
  begin
     // tid:=1;
      tnumero := 1;
      str := 'Select MAX(NUMERO)  from MOVEST';
      arrayjson :=   GenericoPesquisaCampo(str,DmAdoFinan.PATH_ESCRITOR);
      if (arrayjson.Size > 0) then
      begin
          tnumero := strtoInt(arrayjson.Get(0).Value)+1;
      end;
      if tnumero <> 0 then
        with DataSet do  FieldByName('NUMERO').asInteger := tnumero;

  end;
  oExclua := TStringList.Create;

  oExclua.Add('UNID_COD');
  GraveRegistro(DataSet,dmadofinan.PATH_ESCRITOR,'MOVEST',oExclua);



end;



procedure TFrmFiltroEstMov_entrada.tblEstMOvBeforeDelete(DataSet: TDataSet);
begin
  showMessage('Não é possivel EXCLUIR por aqui!!');
  DataSet.Cancel;
  Abort;
end;


procedure TFrmFiltroEstMov_entrada.FiltroMestre(tdata1,tdata2:TDateTime);

var
i: integer;
datastring : string;
begin

 with oEstMov do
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
  ' (MOVEST.DATA >= CTOD('''+Formatdatetime('mm/dd/yyyy',dtdata1.Date) +''') ) AND  '+
    '(MOVEST.DATA <= CTOD('''+Formatdatetime('mm/dd/yyyy',dtdata2.Date) +''') ) AND '+
    ' (MOVEST.TIPO2 <> ''T'') AND (MOVEST.TIPO = ''E'') ';

 oestmov.oTable := DevolveQuery('SELECT MOVEST.*,cadest.unid as UNID_COD FROM MOVEST,CADEST WHERE (MOVEST.COD = CADEST.COD) AND '+datastring+' ORDER BY movest.DATA ',
                      dmadofinan.PATH_ESCRITOR,'',oestmov.oTable);

 with oestmov.oTable do
 begin
   First;
   while not(Eof = true)  do
   begin
      FuncaoSoma(oestmov.Campos,oestmov.oTable,false);
     next;
   end;
 end;
 with oestmov do
 begin
    oTable.EnableControls;
    oTable.First;
 end;




end;



procedure TFrmFiltroEstMov_entrada.sbConsultaClick(Sender: TObject);
var
i, ind , num: integer;

tret : boolean;
tlit : string;

begin

 oEstMov.oTable.DisableControls;



 if (dtData2.Date = null ) or (DtData2.Date < DtData1.Date) then
    dtData2.Date  := DtData1.Date;

 FiltroMestre(DtData1.Date,DtData2.Date);

 oEstMov.oTable.EnableControls;
 dsMovEst.DataSet.EnableControls;


if frmMovEst_eNTRADA <> nil then
   frmMovEst_ENTRADA.recomece := true;


_OpenWindow( TFrmMovEst_eNTRADA,FrmMovEst_ENTRADA);




end;



procedure TFrmFiltroEstMov_entrada.MonteGrids;
var
campo : TField;
begin

  with oEstMov do
  begin
     campo := otable.FindField('FORN');
     if campo <> nil then
     begin

       campo.onSetText := nil;
     end;

   //  if oTable.active = false then oTable.Active := true;

     Campos.Clear;
     Campos.Add('DATA');
     Campos.Cabecalho[Campos.Count-1] := 'Data';

      Campos.Add('COD');
      Campos.Cabecalho[Campos.Count-1] := 'Insumo';
       Campos.Tamanho[Campos.Count-1] := 30;

      Campos.Add('DEPOSITO');
      Campos.Cabecalho[Campos.Count-1] := 'Deposito';

      Campos.AddValores('QUANT','Quant.',12,false,0);

      Campos.AddValores('VALOR','Valor(R$)',12,true,0);

      Campos.Add('TIPO2');
      Campos.Cabecalho[Campos.Count-1] := 'Transf.?';


      Campos.Add('UNID_COD');  //campo lookup
      Campos.Cabecalho[Campos.Count-1] := 'Unidade';
      Campos.Tamanho[Campos.Count-1] := 12;

      Campos.Add('FORN');
      Campos.Cabecalho[Campos.Count-1] := 'Fornecedor';
      Campos.Tamanho[Campos.Count-1] := 40;

  end;




end;

procedure TFrmFiltroEstMov_entrada.tblServicoCodSerGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin

     text := ServicoDesc((Sender as TStringField).value)
end;

procedure TFrmFiltroEstMov_entrada.tblModeloCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin

     text := ModeloDesc((Sender as TStringField).value)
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





procedure TFrmFiltroEstMov_entrada.sbLimpaFiltroClick(Sender: TObject);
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

procedure TFrmFiltroEstMov_entrada.spMontaClick(Sender: TObject);
var
linhas,numcol, i :integer;
ind, indcontrol, ind2 : integer;

begin

  if oPesquisa.Pagina['Geral'] <> nil then exit;


  oPesquisa.Linhas.Add('VALOR');
  oPesquisa.Linhas.Cabecalho[oPesquisa.Linhas.Count-1,0] := 'Valor:';
  oPesquisa.Linhas.Funcao[oPesquisa.Linhas.Count-1,0] := @ADOCompareValor; // está no dmFinanc
  oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count-1,0] :=  CBValor;
  //oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count-1,1] := EdValor;

  oPesquisa.Linhas.Add('DEPOSITO');
  oPesquisa.Linhas.Cabecalho[oPesquisa.Linhas.Count-1,0] := 'Deposito:';
  oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count-1,0] :=  MaskEdit1;



  oPesquisa.NovaPagina('Geral');
  oPesquisa.Pagina['Geral'].Caption := '&1) Lançamentos';

  oPesquisa.ActivePageIndex := 0;


  //DataSource1.Dataset.Active := true;




end;

procedure TFrmFiltroEstMov_entrada.sbSaidaClick(Sender: TObject);
begin
Close;
end;

procedure TFrmFiltroEstMov_entrada.FormClose(Sender: TObject;
  var Action: TCloseAction);

begin
 If ExisteForm(TFrmMovEst_entrada,FrmMovEst_entrada) then
 begin
   frmMovEst_Entrada.show;
   abort;
 end
 else
 begin
    action := caFree;
 end;

end;


procedure TFrmFiltroEstMov_entrada.adoMovestfornGetText(Sender: TField;
  var Text: string; DisplayText: Boolean);
begin
 Text := Ache_Descricao((Sender as TStringField).value);
end;

procedure TFrmFiltroEstMov_entrada.dtData2Enter(Sender: TObject);
begin
  with Sender as TDateTimePicker do
  begin
    if FormatDateTime('yyyymm',dtData1.Date) <> FormatDateTime('yyyymm',Date) then
    begin
       Date := UltimodiaMes(dtData1.Date);
    end;
 end;
end;

procedure TFrmFiltroEstMov_entrada.sbRecalculaClick(Sender: TObject);

begin

 sbConsulta.Click;
end;


procedure TFrmFiltroEstMov_entrada.tblLocalMovEstCODGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
begin
 text := EstoqueDesc((Sender as TStringField).value);
end;

function fTesteCompra(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;
begin
end;
end.

