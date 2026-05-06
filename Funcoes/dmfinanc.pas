unit dmfinanc;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
    StdCtrls, ComCtrls, ExtCtrls,Db, dbTables,DBctrls, DBGrids, Ntable1, funcoes_obj,
  Buttons, Grids, funcoesfiltro, funcoes_check, NumEdit, dbfuncoes, funcoes_prev, funcoes, funcoes_aprop,
  variants;


type

  TdmFinan = class(TDataModule)
    dsAprop: TDataSource;
    dsMestre: TDataSource;
    dsPagar: TDataSource;
    DsCentros: TDataSource;
    dsModelo: TDataSource;
    DsEst: TDataSource;
    dsFinPg: TDataSource;
    DsFinRc: TDataSource;
    dsAssocMov: TDataSource;
    dsAssoc: TDataSource;
    oTblMov_Mestre: TTable;
    oTblMov_MestreDATA: TDateField;
    oTblMov_MestreVALOR: TFloatField;
    oTblMov_MestreDEBITO: TStringField;
    oTblMov_MestreCREDITO: TStringField;
    oTblMov_MestreTIPO: TStringField;
    oTblMov_MestreTP_FIN: TBooleanField;
    oTblMov_MestreDOC: TStringField;
    oTblMov_MestreHIST: TStringField;
    oTblMov_MestreTIPO_DOC: TStringField;
    oTblMov_MestreFORN: TStringField;
    oTblMov_MestreVENC: TDateField;
    oTblMov_MestreDOC_FISC: TStringField;
    oTblMov_MestreDOC_DUPL: TStringField;
    oTblMov_MestreNHIST: TStringField;
    oTblMov_MestreSERIENF: TStringField;
    oTblMov_MestreEMISSOR: TStringField;
    oTblMov_MestreBASECALC: TFloatField;
    oTblMov_MestreISENTO: TFloatField;
    oTblMov_MestreOUTROS: TFloatField;
    oTblMov_MestreDATA_EMI: TDateField;
    oTblMov_MestreICMS: TFloatField;
    oTblMov_MestreLIVRO: TStringField;
    oTblMov_MestreCODIGOF: TStringField;
    oTblMov_MestreOBS: TStringField;
    oTblMov_MestreMOV_ID: TFloatField;
    otblMov_Det1: TTable;
    otblMov_Det1DATA: TDateField;
    otblMov_Det1VALOR: TFloatField;
    otblMov_Det1DEBITO: TStringField;
    otblMov_Det1CREDITO: TStringField;
    otblMov_Det1TIPO: TStringField;
    otblMov_Det1TP_FIN: TBooleanField;
    otblMov_Det1DOC: TStringField;
    otblMov_Det1HIST: TStringField;
    otblMov_Det1TIPO_DOC: TStringField;
    otblMov_Det1FORN: TStringField;
    otblMov_Det1VENC: TDateField;
    otblMov_Det1DOC_FISC: TStringField;
    otblMov_Det1DOC_DUPL: TStringField;
    otblMov_Det1NHIST: TStringField;
    otblMov_Det1SERIENF: TStringField;
    otblMov_Det1EMISSOR: TStringField;
    otblMov_Det1BASECALC: TFloatField;
    otblMov_Det1ISENTO: TFloatField;
    otblMov_Det1OUTROS: TFloatField;
    otblMov_Det1DATA_EMI: TDateField;
    otblMov_Det1ICMS: TFloatField;
    otblMov_Det1LIVRO: TStringField;
    otblMov_Det1CODIGOF: TStringField;
    otblMov_Det1OBS: TStringField;
    otblMov_Det1MOV_ID: TFloatField;
    otblMov_Det2: TTable;
    otblMov_Det2DATA: TDateField;
    otblMov_Det2VALOR: TFloatField;
    otblMov_Det2DEBITO: TStringField;
    otblMov_Det2CREDITO: TStringField;
    otblMov_Det2TIPO: TStringField;
    otblMov_Det2TP_FIN: TBooleanField;
    otblMov_Det2DOC: TStringField;
    otblMov_Det2HIST: TStringField;
    otblMov_Det2TIPO_DOC: TStringField;
    otblMov_Det2FORN: TStringField;
    otblMov_Det2VENC: TDateField;
    otblMov_Det2DOC_FISC: TStringField;
    otblMov_Det2DOC_DUPL: TStringField;
    otblMov_Det2NHIST: TStringField;
    otblMov_Det2SERIENF: TStringField;
    otblMov_Det2EMISSOR: TStringField;
    otblMov_Det2BASECALC: TFloatField;
    otblMov_Det2ISENTO: TFloatField;
    otblMov_Det2OUTROS: TFloatField;
    otblMov_Det2DATA_EMI: TDateField;
    otblMov_Det2ICMS: TFloatField;
    otblMov_Det2LIVRO: TStringField;
    otblMov_Det2CODIGOF: TStringField;
    otblMov_Det2OBS: TStringField;
    otblMov_Det2MOV_ID: TFloatField;
    oTblMov_Pg: TTable;
    otblMov_RC: TTable;
    tblPesqMovFin: TTable;
    tblPesqMovFinDATA: TDateField;
    tblPesqMovFinVALOR: TFloatField;
    tblPesqMovFinDEBITO: TStringField;
    tblPesqMovFinCREDITO: TStringField;
    tblPesqMovFinTIPO: TStringField;
    tblPesqMovFinTP_FIN: TBooleanField;
    tblPesqMovFinDOC: TStringField;
    tblPesqMovFinHIST: TStringField;
    tblPesqMovFinTIPO_DOC: TStringField;
    tblPesqMovFinFORN: TStringField;
    tblPesqMovFinVENC: TDateField;
    tblPesqMovFinDOC_FISC: TStringField;
    tblPesqMovFinDOC_DUPL: TStringField;
    tblPesqMovFinNHIST: TStringField;
    tblPesqMovFinSERIENF: TStringField;
    tblPesqMovFinEMISSOR: TStringField;
    tblPesqMovFinBASECALC: TFloatField;
    tblPesqMovFinISENTO: TFloatField;
    tblPesqMovFinOUTROS: TFloatField;
    tblPesqMovFinDATA_EMI: TDateField;
    tblPesqMovFinICMS: TFloatField;
    tblPesqMovFinLIVRO: TStringField;
    tblPesqMovFinCODIGOF: TStringField;
    tblPesqMovFinOBS: TStringField;
    tblPesqMovFinMOV_ID: TFloatField;
    tblLocalMovFin: TTable;
    tblLocalMovFinDATA: TDateField;
    tblLocalMovFinVALOR: TFloatField;
    tblLocalMovFinDEBITO: TStringField;
    tblLocalMovFinCREDITO: TStringField;
    tblLocalMovFinTIPO: TStringField;
    tblLocalMovFinTP_FIN: TBooleanField;
    tblLocalMovFinDOC: TStringField;
    tblLocalMovFinHIST: TStringField;
    tblLocalMovFinTIPO_DOC: TStringField;
    tblLocalMovFinFORN: TStringField;
    tblLocalMovFinVENC: TDateField;
    tblLocalMovFinDOC_FISC: TStringField;
    tblLocalMovFinDOC_DUPL: TStringField;
    tblLocalMovFinNHIST: TStringField;
    tblLocalMovFinSERIENF: TStringField;
    tblLocalMovFinEMISSOR: TStringField;
    tblLocalMovFinBASECALC: TFloatField;
    tblLocalMovFinISENTO: TFloatField;
    tblLocalMovFinOUTROS: TFloatField;
    tblLocalMovFinDATA_EMI: TDateField;
    tblLocalMovFinICMS: TFloatField;
    tblLocalMovFinLIVRO: TStringField;
    tblLocalMovFinCODIGOF: TStringField;
    tblLocalMovFinOBS: TStringField;
    tblLocalMovFinMOV_ID: TFloatField;
    tblMov_Fin: TTable;
    tblMov_Aprop: TTable;
    tblMov_Pgrc: TTable;
    tblCentroDBCR: TTable;
    dsCredito: TDataSource;
    DsDebito: TDataSource;
    otblCentros_DB: TTable;
    otblCentros_CR: TTable;
    otblCentros_CRDATA: TDateField;
    otblCentros_CRDOC: TStringField;
    otblCentros_CRSETOR: TStringField;
    otblCentros_CRGLEBA: TStringField;
    otblCentros_CRNUM_MOD: TStringField;
    otblCentros_CRCODSER: TStringField;
    otblCentros_CRPERC: TFloatField;
    otblCentros_CRVALOR: TFloatField;
    otblCentros_CRTIPOMOV: TStringField;
    otblCentros_CRQUANT: TFloatField;
    otblCentros_CRCODMAT: TStringField;
    otblCentros_CRQUADRA: TStringField;
    otblCentros_CRDBCR: TStringField;
    otblCentros_DBDATA: TDateField;
    otblCentros_DBDOC: TStringField;
    otblCentros_DBSETOR: TStringField;
    otblCentros_DBGLEBA: TStringField;
    otblCentros_DBNUM_MOD: TStringField;
    otblCentros_DBCODSER: TStringField;
    otblCentros_DBPERC: TFloatField;
    otblCentros_DBVALOR: TFloatField;
    otblCentros_DBTIPOMOV: TStringField;
    otblCentros_DBQUANT: TFloatField;
    otblCentros_DBCODMAT: TStringField;
    otblCentros_DBMOV_ID: TFloatField;
    otblCentros_DBQUADRA: TStringField;
    otblCentros_DBDBCR: TStringField;
    tblLOCALVendas: TTable;
    dsVendas: TDataSource;
    tblLOCALVendasDATA: TDateField;
    tblLOCALVendasSAFRA: TStringField;
    tblLOCALVendasPROD: TStringField;
    tblLOCALVendasCONT: TStringField;
    tblLOCALVendasQUANT: TFloatField;
    tblLOCALVendasVALOR: TFloatField;
    tblLOCALVendasDOC: TStringField;
    tblLOCALVendasPRECO: TFloatField;
    tblLOCALVendasFIRMA: TStringField;
    tblLOCALVendasOUTRO_ID: TFloatField;
    tblLOCALVendasMOV_ID: TFloatField;
    tblLOCALVendasunidVenda: TStringField;
    tblMov_ApropDATA: TDateField;
    tblMov_ApropVALOR: TFloatField;
    tblMov_ApropDEBITO: TStringField;
    tblMov_ApropCREDITO: TStringField;
    tblMov_ApropTIPO: TStringField;
    tblMov_ApropTP_FIN: TBooleanField;
    tblMov_ApropDOC: TStringField;
    tblMov_ApropHIST: TStringField;
    tblMov_ApropTIPO_DOC: TStringField;
    tblMov_ApropFORN: TStringField;
    tblMov_ApropVENC: TDateField;
    tblMov_ApropDOC_DUPL: TStringField;
    tblMov_ApropNHIST: TStringField;
    tblMov_ApropDOC_FISC: TStringField;
    tblMov_ApropEMISSOR: TStringField;
    tblMov_ApropDATA_EMI: TDateField;
    tblMov_ApropOBS: TStringField;
    tblMov_ApropMOV_ID: TFloatField;
    tblMov_ApropOUTRO_ID: TFloatField;
    tblMov_ApropSERIENF: TStringField;
    tblMov_ApropBASECALC: TFloatField;
    tblMov_ApropISENTO: TFloatField;
    tblMov_ApropOUTROS: TFloatField;
    tblMov_ApropICMS: TFloatField;
    tblMov_ApropLIVRO: TStringField;
    tblMov_ApropCODIGOF: TStringField;
    tblMov_PgrcDATA: TDateField;
    tblMov_PgrcVALOR: TFloatField;
    tblMov_PgrcDEBITO: TStringField;
    tblMov_PgrcCREDITO: TStringField;
    tblMov_PgrcTIPO: TStringField;
    tblMov_PgrcTP_FIN: TBooleanField;
    tblMov_PgrcDOC: TStringField;
    tblMov_PgrcHIST: TStringField;
    tblMov_PgrcTIPO_DOC: TStringField;
    tblMov_PgrcFORN: TStringField;
    tblMov_PgrcVENC: TDateField;
    tblMov_PgrcDOC_DUPL: TStringField;
    tblMov_PgrcNHIST: TStringField;
    tblMov_PgrcDOC_FISC: TStringField;
    tblMov_PgrcEMISSOR: TStringField;
    tblMov_PgrcDATA_EMI: TDateField;
    tblMov_PgrcOBS: TStringField;
    tblMov_PgrcMOV_ID: TFloatField;
    tblMov_PgrcOUTRO_ID: TFloatField;
    tblMov_PgrcSERIENF: TStringField;
    tblMov_PgrcBASECALC: TFloatField;
    tblMov_PgrcISENTO: TFloatField;
    tblMov_PgrcOUTROS: TFloatField;
    tblMov_PgrcICMS: TFloatField;
    tblMov_PgrcLIVRO: TStringField;
    tblMov_PgrcCODIGOF: TStringField;
    tblMov_FinDATA: TDateField;
    tblMov_FinVALOR: TFloatField;
    tblMov_FinDEBITO: TStringField;
    tblMov_FinCREDITO: TStringField;
    tblMov_FinTIPO: TStringField;
    tblMov_FinTP_FIN: TBooleanField;
    tblMov_FinTP_OK: TBooleanField;
    tblMov_FinDOC: TStringField;
    tblMov_FinHIST: TStringField;
    tblMov_FinTIPO_DOC: TStringField;
    tblMov_FinFORN: TStringField;
    tblMov_FinVENC: TDateField;
    tblMov_FinDOC_DUPL: TStringField;
    tblMov_FinNHIST: TStringField;
    tblMov_FinDOC_FISC: TStringField;
    tblMov_FinEMISSOR: TStringField;
    tblMov_FinDATA_EMI: TDateField;
    tblMov_FinOBS: TStringField;
    tblMov_FinMOV_ID: TFloatField;
    tblMov_FinOUTRO_ID: TFloatField;
    tblMov_FinSERIENF: TStringField;
    tblMov_FinBASECALC: TFloatField;
    tblMov_FinISENTO: TFloatField;
    tblMov_FinOUTROS: TFloatField;
    tblMov_FinICMS: TFloatField;
    tblMov_FinLIVRO: TStringField;
    tblMov_FinCODIGOF: TStringField;
    otblMov_Det1TP_OK: TBooleanField;
    otblMov_Det1OUTRO_ID: TFloatField;
    otblMov_Det2OUTRO_ID: TFloatField;
    oTblMov_MestreOUTRO_ID: TFloatField;
    otblCentros_CRHISTORICO: TStringField;
    otblCentros_DBHISTORICO: TStringField;
    otblCentros_CRMOV_ID: TFloatField;
    otbl_CtaCentro: TTable;
    otbl_CtaCentroDATA: TDateField;
    otbl_CtaCentroDOC: TStringField;
    otbl_CtaCentroSETOR: TStringField;
    otbl_CtaCentroGLEBA: TStringField;
    otbl_CtaCentroNUM_MOD: TStringField;
    otbl_CtaCentroCODSER: TStringField;
    otbl_CtaCentroPERC: TFloatField;
    otbl_CtaCentroVALOR: TFloatField;
    otbl_CtaCentroTIPOMOV: TStringField;
    otbl_CtaCentroQUANT: TFloatField;
    otbl_CtaCentroCODMAT: TStringField;
    otbl_CtaCentroMOV_ID: TFloatField;
    otbl_CtaCentroQUADRA: TStringField;
    otbl_CtaCentroDBCR: TStringField;
    otbl_CtaCentroHISTORICO: TStringField;
    otblCentros_CRICODSER: TFloatField;
    otblCentros_DBICODSER: TFloatField;
    otbl_CtaCentroICODSER: TFloatField;
    tblLOCALVendasPROD_TP: TFloatField;
    tblLOCALVendasCERTIF: TFloatField;
    procedure DataModuleCreate(Sender: TObject);
    procedure DataModuleDestroy(Sender: TObject);
    procedure tblMovFinBeforePost(DataSet: TDataSet);
    procedure tblMovFinAfterPost(DataSet: TDataSet);

    procedure tblMovFinAfterCancel(DataSet: TDataSet);
    procedure tblMovFinBeforeCancel(DataSet: TDataSet);
    procedure tblMovFinBeforeDelete(DataSet: TDataSet);

    procedure tblCtaCentroBeforePost(DataSet: TDataSet);
    procedure tblCtaCentroBeforeDelete(DataSet: TDataSet);

    procedure tblMestreMovFinOnNewRecord(DataSet: TDataSet);
    procedure tblDet2MovFinOnNewRecord(DataSet: TDataSet);
    procedure tblDet1MovFinOnNewRecord(DataSet: TDataSet);
    procedure tblDetCentroOnNewRecord(DataSet: TDataSet);
    procedure tblDetEstOnNewRecord(DataSet: TDataSet);


    procedure tblCentroDBCRBeforeDelete(DataSet: TDataSet);
    procedure tblCentroDBCRBeforePost(DataSet: TDataSet);

    procedure tblVendasBeforePost(DataSet: TDataSet);
    procedure tblVendasonNewRecord(DataSet: TDataSet);


  private

    function Trig_EXC_PgRC(DataSet:TDataSet):boolean;
    function Pre_Inc_Mestre(DataSet:TDataSet):boolean;
    function Pre_Inc_Det1(DataSet:TDataSet):boolean;
    function Pre_Inc_Det2(DataSet:TDataSet):boolean;
    function Pre_Inc_Finan(DataSet:TDataSet):boolean;




    function GraveAux(tmestre,tdetalhe,ttipo1,ttipo2:integer;tdata:TDateTime):boolean;
    function Peg_MovEst(tmestre:integer):boolean;
    function Peg_CtaCentro(tmestre:integer):boolean;


    { Private declarations }
  public
   oMestre, oDetalhe1,ODetalhe2, oDetalheCentro, oDetalheEst : TFiltro;
   oReceber, oPagar : TFiltro;
   oCredito, oDebito : TFiltro;
   oVendas : TFiltro;
   TipoConta : Integer;
   oPesquisa, oPesqFin, oPesqDbCr : TPesquisa;
   NovaVersao : Boolean;
   DesligueConfirma : Boolean;
   procedure FiltrosDetalhes(DataSet : TDataSet);
   procedure FiltroMestre(tdata1,tdata2:TDateTime);

   procedure FiltroFinan(tdata1,tdata2:TDateTime);
   procedure FiltroDbCR(tdata1,tdata2:TDateTime);

   procedure DiversosFiltros(DataSet : TDataSet);

   procedure VerifiqueEdicao(DataSet:TDataSet); // beforeScrool do meSTRE

  procedure FiltroCentros(DataSet : TDataSet); //

  function DesfazVinculo(tmestre,tdetalhe,ttipo1,ttipo2:integer;tdata:TDateTime):boolean;

  function DesfazVinculoPGRC(DataSet:TDataSet):boolean;
  function DesfazVinculoCentros(DataSet:TDataSet):boolean;

  function Trig_INC_PgRC(DataSet:TDataSet):boolean;

  function ReconstruirAuxFin:boolean;
  Function NovasTabelas:Boolean;




    { Public declarations }
  end;

TobjDet = class(Tobject)
  mov_id : integer;
  data : TDateTime;
  tipo_2 : integer;
  valor  : double;
  conta : string;
end;

TObjVet = class(TObject)
 tipo_1 : integer;
 mdata : TDateTime;
 valor  : double;
 conta : string;
 Mestre : Integer ;
 Detalhe : TStrings;
end;

TObjMestre = class(Tobject)
  mstVelho : integer;
  mstNovo : integer;
  bMark : TBookMark;
end;




 ffuncao_Filtro = function(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):boolean;

 function Ache_Desc2(tcampo:string):string;
 function Ache_Descricao(tcampo:string):string;
 function Ache_Emissor(tcampo:string):string;
//   function ContaDeBanco(tcampo:string):string;


  function CompareValor(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;
  function CompareTipoMov(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;
  function CompareModelo(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;
//  function ExameTransf(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean; filtrofinan
  function fTesteCondicao(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;
  function fPassa_Contab(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;
  function fPassa_Aprop(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;

   function SempreVerdade(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;

function fTesteNome(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;

  function TesteCondicao(tsubvalor,tcampo:string;oTable:TTable):Boolean;
  function TesteFinCondicao(tsubvalor,tcampo:string;oTable:TTable):Boolean;

  function TesteIgualdade(tsubvalor,tcampo:string;oTable:TTable):Boolean;overload;
  function TesteIgualdade(tsubvalor,tcampo:string;oTable:TQuery):Boolean;overload;
  function TesteIgualdade(tsubvalor,tcampo:string;oTable:TDataSet):Boolean;overload;



  function Peg_Detalhe(tmov_id:integer;oTable:TTable):LongInt;


  procedure FuncaoSoma(var Campos:TStringCampos; oTable : TTable; geral : boolean );
  procedure FuncaoSub(var Campos:TStringCampos; oTable : TTable; geral : boolean);
  procedure IndFuncaoSoma(var Campos:TStringCampos; nome_field: string; valor : double;sinal:boolean;geral : boolean);

 function NomeDoBanco(tcampo:string):string;
 function EstaVinculado(DataSet:TDataSet):Boolean;

  function ReaproprieAuxFin : boolean;

  function PegMestre_Detalhe(tdetalhe,ttipo:integer):Integer;
  Function VerifiqueMov_ID(tmestre,ttipo:integer):boolean;
  function TesteNome(tsubvalor,tcampo:string;oTable:TTable):Boolean;


 // procedure removeindex(nometabela:string);


  const
    TP_APAGAR = 1;
    TP_APROP  = 2;

var
  dmFinan: TdmFinan;

implementation
uses dmtrabalho, fFiltroPgrc;

{$R *.DFM}

procedure TdmFinan.DataModuleCreate(Sender: TObject);
var
 campo : TField;
begin
// Rotinas do PAgar e Receber
  DesligueConfirma := false;

  oMestre   := TFiltro.Create(self);
  oDetalhe1 := TFiltro.Create(self);
  oDetalhe2 := TFiltro.Create(self);
  oDetalheCentro := TFiltro.Create(self);
  oDetalheEst  := TFiltro.Create(self);
  oVendas  := TFiltro.Create(self);

  // Financeiro
  oReceber := TFiltro.create(self);
  oPagar := TFiltro.create(self);

    // Debitos e Creditos do CtaCentro
  oCredito := TFiltro.create(self);
  oDebito := TFiltro.create(self);



  TipoConta := -1;



  dsPagar.DataSet := oTblMov_Det1;
  dsAprop.DataSet := oTblMov_Det2;
  dsMestre.DataSet := oTblMov_Mestre;

  dsCentros.DataSet := otbl_CTaCentro;
  dsEst.DataSet := dmtrab.tblMovEst;
  dsVendas.DataSet := tblLocalVendas;

  dsFinPG.DataSet :=  oTblMov_PG;
  dsFinRC.DataSet :=  oTblMov_RC;


  dsDebito.DataSet := otblCentroS_DB;
  dsCredito.DataSet := otblCentroS_CR;


 with oMestre do
 begin
  oTable.Name := 'TabMestre';
  oTable.Aclone(TTable1(dsMestre.DataSet));
  dsMestre.DataSet.Active := False;
  normal := false;
  ListRecord.Clear;
  dsMestre.DataSet := oTable;
  oTable.BeforePost := tblMovFinBeforePost;
  oTable.AfterPost := tblMovFinAfterPost;
  oTable.BeforeDelete := tblMovFinBeforeDelete;
  oTable.BeforeCancel := tblMovFinBeforeCancel;
  oTable.AfterCancel := tblMovFinAfterCancel;
  oTable.OnNewRecord :=  tblMestreMovFinOnNewRecord;

 end;



 with oDetalhe1 do
 begin
   oTable.Name := 'TabDet1';
   oTable.Aclone(TTable1(dsPagar.DataSet));
   dsPagar.DataSet.Active := False;
   dsPagar.DataSet := oTable;
   ListRecord.Clear;
   normal := false;
   oTable.BeforePost := tblMovFinBeforePost;
   oTable.AfterPost := tblMovFinAfterPost;
   oTable.BeforeDelete := tblMovFinBeforeDelete;
   oTable.BeforeCancel := tblMovFinBeforeCancel;
   oTable.AfterCancel := tblMovFinAfterCancel;
   oTable.OnNewRecord :=  tblDet1MovFinOnNewRecord;
 end;



  with oDetalhe2 do
  begin
     oTable.Name := 'TabDet2';
    oTable.Aclone(TTable1(dsAprop.DataSet));
    dsAprop.DataSet.Active := false;
    dsAprop.DataSet := otable;
    ListRecord.Clear;
    normal := false;
    oTable.BeforePost := tblMovFinBeforePost;
    oTable.AfterPost := tblMovFinAfterPost;
    oTable.BeforeDelete := tblMovFinBeforeDelete;
    oTable.BeforeCancel := tblMovFinBeforeCancel;
    oTable.AfterCancel := tblMovFinAfterCancel;
    oTable.OnNewRecord :=  tblDet2MovFinOnNewRecord;
  end;

  with oDetalheCentro do
  begin
     oTable.Name := 'TabCentro';
    oTable.Aclone(TTable1(dsCentros.DataSet));
    dsCentros.DataSet.Active := false;
    dsCentros.DataSet := otable;
    ListRecord.Clear;
    normal := false;
    oTable.BeforeCancel := tblMovFinBeforeCancel;
    oTable.AfterCancel := tblMovFinAfterCancel;
    oTable.BeforePost := tblCtaCentroBeforePost;
    oTable.BeforeDelete := tblCtaCentroBeforeDelete;
    oTable.OnNewRecord :=  tblDetCentroOnNewRecord;


  end;

  with oDetalheEst do
  begin
     oTable.Name := 'TabEst';
    oTable.Aclone(TTable1(dsEst.DataSet));
    dsEst.DataSet.Active := false;
    dsEst.DataSet := otable;
    ListRecord.Clear;
    normal := false;
    oTable.BeforeCancel := tblMovFinBeforeCancel;
    oTable.AfterCancel := tblMovFinAfterCancel;
    oTable.BeforePost := tblCtaCentroBeforePost;
   oTable.BeforeDelete := tblCtaCentroBeforeDelete;
   oTable.OnNewRecord :=  tblDetEstOnNewRecord;
  end;

  with oVendas do
  begin
    oTable.Name := 'TabVendas';
    oTable.Aclone(TTable1(dsVendas.DataSet));
    dsVendas.DataSet.Active := false;
    dsVendas.DataSet := otable;
    ListRecord.Clear;
    normal := false;
    oTable.BeforeCancel := tblMovFinBeforeCancel;
    oTable.AfterCancel := tblMovFinAfterCancel;
    oTable.BeforePost :=   tblVendasBeforePost;
    oTable.BeforeDelete := tblCtaCentroBeforeDelete;
    oTable.OnNewRecord :=  tblVendasOnNewRecord;
  end;


// Rotinas Do Financeiro //


  with oReceber do
  begin
    oTable.Name := 'TabReceber';
    oTable.Aclone(TTable1(dsFinRc.DataSet));
    dsFinRc.DataSet.Active := false;
    dsFinRc.DataSet := otable;
    ListRecord.Clear;
    normal := false;
    oTable.BeforeCancel := tblMovFinBeforeCancel;
    oTable.AfterCancel := tblMovFinAfterCancel;

    oTable.BeforePost := tblMovFinBeforePost;
    oTable.BeforeDelete := tblMovFinBeforeDelete;

    oTable.OnNewRecord :=  tblMestreMovFinOnNewRecord;
  end;
  with oPagar do
  begin
    oTable.Name := 'TabPagar';
    oTable.Aclone(TTable1(dsFinPg.DataSet));
    dsFinPG.DataSet.Active := false;
    dsFinPG.DataSet := otable;
    ListRecord.Clear;
    normal := false;
    oTable.BeforeCancel := tblMovFinBeforeCancel;
    oTable.AfterCancel := tblMovFinAfterCancel;
    oTable.BeforePost := tblMovFinBeforePost;
    oTable.BeforeDelete := tblMovFinBeforeDelete;

    oTable.OnNewRecord :=  tblMestreMovFinOnNewRecord;
  end;


  with oDebito do
  begin
    oTable.Name := 'TabDB';
    oTable.Aclone(TTable1(dsDebito.DataSet));
    dsDebito.DataSet.Active := false;
    dsDebito.DataSet := otable;
    ListRecord.Clear;
    normal := false;
    oTable.BeforeCancel := tblMovFinBeforeCancel;
    oTable.AfterCancel := tblMovFinAfterCancel;

    oTable.BeforePost := tblCentroDBCRBeforePost;
    oTable.BeforeDelete := tblCentroDBCRBeforeDelete;

    oTable.OnNewRecord :=  tblMestreMovFinOnNewRecord;
  end;

  with oCredito do
  begin
    oTable.Name := 'TabCR';
    oTable.Aclone(TTable1(dsCredito.DataSet));
    dsCredito.DataSet.Active := false;
    dsCredito.DataSet := otable;
    ListRecord.Clear;
    normal := false;
    oTable.BeforeCancel := tblMovFinBeforeCancel;
    oTable.AfterCancel := tblMovFinAfterCancel;

    oTable.BeforePost := tblCentroDBCRBeforePost;
    oTable.BeforeDelete := tblCentroDBCRBeforeDelete;

    oTable.OnNewRecord :=  tblMestreMovFinOnNewRecord;
  end;



end;

procedure TdmFinan.DataModuleDestroy(Sender: TObject);
begin
 oMestre.Destroy;
 ODEtalhe1.Destroy;
 ODEtalhe2.Destroy;
 oDetalheCentro.Destroy;
 oDetalheEst.Destroy;
 oVendas.Destroy;
 oPAgar.Destroy;
 oReceber.Destroy;
end;

procedure TDmFinan.VerifiqueEdicao(DataSet:TDataSet);
begin
 if (oDetalhe1.oTable.State in [dsInsert,dsEdit]) or (oDetalhe2.oTable.State in [dsInsert,dsEdit])
    or (oDetalheCentro.oTable.State in [dsInsert,dsEdit])     or (oDetalheEst.oTable.State in [dsInsert,dsEdit]) then
 begin
    if (oDetalhe1.oTable.State in [dsInsert,dsEdit]) then
    begin
       oDetalhe1.oTable.Post;
       exit;
    end;
    if (oDetalhe2.oTable.State in [dsInsert,dsEdit]) then
    begin
       oDetalhe2.oTable.Post;
       exit;
    end;
    Abort;
 end;
end;

Function VerifiqueMov_ID(tmestre,ttipo:integer):boolean;
begin
 result := false;
 if tmestre = 0 then exit;
 with dmTrab.tblAUXFIN do
 begin
   indexname := 'IAUXF1';
   IndexDefs.Update;
   if not active then  active := true;
   setkey;
   fieldbyName('MESTRE').asInteger := tmestre;
   gotonearest;
   while not eof and (fieldbyName('MESTRE').asInteger = tmestre)do
   begin
      if (FieldbyName('TIPO').asinteger = ttipo) then
      begin
         result := true;
         break
      end;
      next;
   end;

 end;

end;


{$ifndef Versao2}



procedure TDmFinan.FiltroMestre(tdata1,tdata2:TDateTime);

var
tmestre : integer;

i,j : integer;
tret, tret1, tret2 : boolean;
bMark :TBookMark;
begin
// Pegue os Dados Do Filtro e Classifique para a PEsquisa
 //CamposFiltro.Add(OrdemCampos.Strings[ind2]+'='+Cells[1,(ind2+1)]);
 with oMestre do
 begin
     ListRecord.Clear;
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;

 // Prepara para somar valores totais dos detalhes
 with oDetalhe1 do
 begin
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.TotalGeral[i] := 0;
 end;

 with oDetalhe2 do
 begin
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.TotalGeral[i] := 0;
 end;

 with oDetalheCentro do
 begin
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.TotalGeral[i] := 0;
 end;

 with oDetalheEst do
 begin
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.TotalGeral[i] := 0;
 end;


// preciso começar percorrendo a tabela MOVFIN para identificar os MOV_ID na tabela auxxiliar
// para ajudar a pesquisa verifica a partir da data
//
 if (tdata2 = null ) or (tData2 < tData1) then
    tdata2  := tData1;

 with tblLocalMovFin do
 begin
    if active = true then active := false;
    active := true;
    indexname := 'IMOV1';  // pela data
    IndexDefs.Update;
    SetKey;
    fieldbyname('DATA').asDateTime := tData1;
    GotoNearest;
    while not(Eof = true)  and
      (FieldbyName('DATA').AsDateTime >= tData1) and
       (FieldbyName('DATA').AsDateTime <= tdata2)
     do
     begin
       if copy(fieldbyName('DOC_DUPL').asString,1,2) = 'RC' then
       begin
          next;
          continue;
       end;

     // condições específicas do filtro
       tret := true;
       if oPesquisa.Pagina['Mestre'] <> nil then
          with oPesquisa.Pagina['Mestre']   do
          begin
            for i := 0 to NumLinhas - 1 do
            begin
               if checked[i] and (variavel[i,0] <> '') then
               begin
                   if funcao[i] <> nil then
                      tret := ffuncao_filtro(Funcao[i])(oPesquisa.Pagina['Mestre'],i,tblLocalMovFin)
                   else
                      tret := TesteCondicao(variavel[i,0],Campo[i],tblLocalMovFin);
               end;
               if tret = false then break;
            end;
          end;


       if tret = false then
       begin
          Next;
          Continue;
       end;
       if VerifiqueMov_ID(FieldbyName('MOV_ID').asinteger,TIPOCONTA) = false then
       begin
          next;
          continue;
       end;
       tret1 := false;
       if oPesquisa.Pagina['Detalhe1'] <> nil then
          with oPesquisa.Pagina['Detalhe1']   do
          begin
            for i := 0 to NumLinhas - 1 do
            begin
               if checked[i] and (variavel[i,0] <> '') then
               begin
                  tret1 := true;
                  break;
               end;
            end;
          end;
       tret2 := false;
       if (oPesquisa.Pagina['Detalhe2'] <> nil ) then
       begin
          with oPesquisa.Pagina['Detalhe2']   do
          begin
            for i := 0 to NumLinhas - 1 do
            begin
               if checked[i] and (variavel[i,0] <> '') then
               begin
                  tret2 := true;
                  break;
               end;
            end;
          end;
       end;

       BMark := GetBookMark;
       DiversosFiltros(tblLocalMovFin);

       GotoBookMark(BMark);
       FreeBookMark(BMark);
       tret := false;
       if (tret1 or tret2) then
       begin
          if tret1 and (oDetalhe1.ListRecord.Count <> 0) then  tret := true;
          if tret2  and (oDetalhe2.ListRecord.Count <> 0) then tret := true;
       end
       else
          tret := true;




      if tret = true then
         begin
          with oDetalhe1 do
          begin
             for i := 0 to Campos.Count - 1 do
                 if Campos.Soma[i] = true then
                    Campos.TotalGeral[i] :=
                        Campos.TotalGeral[i] + Campos.Total[i];
          end;
          with oDetalhe2 do
          begin
             for i := 0 to Campos.Count - 1 do
                 if Campos.Soma[i] = true then
                    Campos.TotalGeral[i] :=
                      Campos.TotalGeral[i] + Campos.Total[i];
          end;
          with oDetalheCentro do
          begin
             for i := 0 to Campos.Count - 1 do
                 if Campos.Soma[i] = true then
                    Campos.TotalGeral[i] :=
                      Campos.TotalGeral[i] + Campos.Total[i];
          end;


          oMestre.ListRecord.Add(pointer(recno));
          FuncaoSoma(oMestre.Campos,tblLocalMovFin,false);
       end;

       next;
     end;
 end;

 OMestre.oTable.EnableControls;

 if oMestre.oTable.active = false then
    oMestre.oTable.active := true;
 with oMestre do
 begin
   if ListRecord.Count > 0 then
   begin
      PointRecord := 0;
      oTable.CursorPosChanged;
      oTable.Refresh;
      oTable.First;



   end
   else
   begin
      PointRecord := -1;
      oTable.CursorPosChanged;
      oTable.Refresh;
   end;
 end;

end;
procedure TDmFinan.FiltrosDetalhes(DataSet : TDataSet);
var
tmestre : integer;
treg : Longint;
i : integer;
tret : Boolean;
begin



 with oDetalhe1 do
 begin
     ListRecord.Clear;
    // otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;

 end;
 with oDetalhe2 do
 begin
     ListRecord.Clear;
   //  otable.DisableControls;
      for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;

 with DataSet as TTable do tmestre := FieldbyName('MOV_ID').asInteger;
 if tmestre <> 0 then
 With dmTrab.tblAUXFIN do
 begin

   if not active then  active := true;
   indexname := 'IAUXF1';
   IndexDefs.Update;

   setkey;
   fieldbyName('MESTRE').asInteger := tmestre;
   gotonearest;
   while not eof and (fieldbyName('MESTRE').asInteger = tmestre)do
   begin
      if (fieldbyName('DETALHE').isnull) or (fieldbyName('DETALHE').asInteger = 0) then
      begin
         next;
         continue;
      end;
      if (FieldbyName('TIPO').asinteger = TipoConta) and
         ((FieldbyName('TIPO2').asinteger = TP_APAGAR) or (FieldbyName('TIPO2').asinteger = TP_APROP))     then
             // Compra
      begin
         if FieldbyName('TIPO2').asinteger = TP_APAGAR then
         begin
            treg := Peg_Detalhe(FieldbyName('DETALHE').asInteger,tblLocalMovFin);
            if treg <> 0 then
            begin
               tret := true;
               if oPesquisa.Pagina['Detalhe1'] <> nil then
               with oPesquisa.Pagina['Detalhe1']   do
               begin
                 for i := 0 to NumLinhas - 1 do
                 begin
                   if checked[i] and (variavel[i,0] <> '') then
                   begin
                   
                      tret := TesteFinCondicao(variavel[i,0],Campo[i],
                              tblLocalMovFin);
                      if tret = false then break;
                   end;
                 end;
               end;
               if tret = true then
               begin
                  FuncaoSoma(oDetalhe1.Campos,tblLocalMovFin,false);
                  oDetalhe1.ListRecord.Add(Pointer(treg));
               end;
            end;
         end
         else
         begin
             treg := Peg_Detalhe(FieldbyName('DETALHE').asInteger,tblLocalMovFin);
             if treg <> 0 then
             begin
               tret := true;
               if oPesquisa.Pagina['Detalhe2'] <> nil then
               with oPesquisa.Pagina['Detalhe2']   do
               begin
                 for i := 0 to NumLinhas - 1 do
                 begin
                   if checked[i] and (variavel[i,0] <> '') then
                   begin
                      tret := TesteCondicao(variavel[i,0],Campo[i],
                              tblLocalMovFin);
                      if tret = false then break;
                   end;
                 end;
               end;
               if tret = true then
               begin
                 FuncaoSoma(oDetalhe2.Campos,tblLocalMovFin,false);
                 oDetalhe2.ListRecord.Add(Pointer(treg));
                // FiltroCentros(tblLocalMovFin);

               end;
            end;
         end;
      end;
      next;
   end;

 end;



 with oDetalhe1 do
 begin
   normal := false;
   if ListRecord.Count > 0 then
   begin
      PointRecord := 0;
      oTable.CursorPosChanged;
      oTable.Refresh;
      oTable.First;
    //  oTable.Refresh;
   end
   else
   begin
      PointRecord := -1;
      oTable.CursorPosChanged;
      oTable.Refresh;
   end;
 end;

 with oDetalhe2 do
 begin
   normal := false;
   if ListRecord.Count > 0 then
   begin
      PointRecord := 0;
      oTable.CursorPosChanged;
      oTable.Refresh;
      oTable.First;
      //oTable.Refresh;

   end
   else
   begin
      PointRecord := -1;
      oTable.CursorPosChanged;
      oTable.Refresh;
   end;


 end;

 // coloque os totais
 if not (oDetalhe1.oTable.ControlsDisabled ) then  oDetalhe1.ColocaTotal;
 if not (oDetalhe2.oTable.ControlsDisabled ) then  oDetalhe2.ColocaTotal;




end;





{$else }

procedure TDmFinan.FiltroMestre(tdata1,tdata2:TDateTime);


var
tmestre : integer;

i,j : integer;
tret, tret1, tret2, tret3 : boolean;
bMark :TBookMark;
tblLocalMov_PgRc : TTable;

begin

// Pegue os Dados Do Filtro e Classifique para a PEsquisa
 //CamposFiltro.Add(OrdemCampos.Strings[ind2]+'='+Cells[1,(ind2+1)]);

 tblLocalMov_PgRc := tblMov_PGRC;
 with oMestre do
 begin
     ListRecord.Clear;
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;

 // Prepara para somar valores totais dos detalhes
 with oDetalhe1 do
 begin
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.TotalGeral[i] := 0;
 end;

 with oDetalhe2 do
 begin
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.TotalGeral[i] := 0;
 end;

 with oDetalheCentro do
 begin
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.TotalGeral[i] := 0;
 end;

 with oDetalheEst do
 begin
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.TotalGeral[i] := 0;
 end;

       tret1 := false;
       if oPesquisa.Pagina['Detalhe1'] <> nil then
          with oPesquisa.Pagina['Detalhe1']   do
          begin
            for i := 0 to NumLinhas - 1 do
            begin
               if checked[i] and (variavel[i,0] <> '') then
               begin
                  tret1 := true;
                  break;
               end;
            end;
          end;
       tret2 := false;
       if (oPesquisa.Pagina['Detalhe2'] <> nil ) then
       begin
          with oPesquisa.Pagina['Detalhe2']   do
          begin
            for i := 0 to NumLinhas - 1 do
            begin
               if checked[i] and (variavel[i,0] <> '') then
               begin
                  tret2 := true;
                  break;
               end;
            end;
          end;
       end;
       tret3 := false;
       if (oPesquisa.Pagina['DetalheCentro'] <> nil ) then
       begin
          with oPesquisa.Pagina['DetalheCentro']   do
          begin
            for i := 0 to NumLinhas - 1 do
            begin
               if checked[i] and (variavel[i,0] <> '') then
               begin
                  tret3 := true;
                  break;
               end;
            end;
          end;
       end;





// preciso começar percorrendo a tabela MOVFIN para identificar os MOV_ID na tabela auxxiliar
// para ajudar a pesquisa verifica a partir da data
//
 if (tdata2 = null ) or (tData2 < tData1) then
    tdata2  := tData1;

 with tblLocalMov_PgRc do
 begin

    if active = true then active := false;
    active := true;
    indexname := 'IPGRC1';  // pela data
    IndexDefs.Update;
    SetKey;
    fieldbyname('DATA').asDateTime := tData1;
    GotoNearest;
    while not(Eof = true)  and
      (FieldbyName('DATA').AsDateTime >= tData1) and
       (FieldbyName('DATA').AsDateTime <= tdata2)
     do
     begin

       if (TipoConta = 1) then
       begin
         if (fieldbyName('TIPO').asString = 'R') then
         begin
            next;
            continue;
         end
       end
       else
      if (TipoConta = 2) then
      begin
         if (fieldbyName('TIPO').asString = 'P') then
         begin
            next;
            continue;
         end;
      end;
      { if copy(fieldbyName('DOC_DUPL').asString,1,2) = 'RC' then
       begin
          next;
          continue;
       end;}

     // condições específicas do filtro
       tret := true;
       if oPesquisa.Pagina['Mestre'] <> nil then
          with oPesquisa.Pagina['Mestre']   do
          begin
            for i := 0 to NumLinhas - 1 do
            begin
               if checked[i] and (variavel[i,0] <> '') then
               begin
                   if funcao[i] <> nil then
                      tret := ffuncao_filtro(Funcao[i])(oPesquisa.Pagina['Mestre'],i,tblLocalMov_PgRc)
                   else
                      tret := TesteCondicao(variavel[i,0],Campo[i],tblLocalMov_PgRc);
               end;
               if tret = false then break;
            end;
          end;


       if tret = false then
       begin
          Next;
          Continue;
       end;
       {if VerifiqueMov_ID(FieldbyName('MOV_ID').asinteger,TIPOCONTA) = false then
       begin
          next;
          continue;
       end;}
       {tret1 := false;
       if oPesquisa.Pagina['Detalhe1'] <> nil then
          with oPesquisa.Pagina['Detalhe1']   do
          begin
            for i := 0 to NumLinhas - 1 do
            begin
               if checked[i] and (variavel[i,0] <> '') then
               begin
                  tret1 := true;
                  break;
               end;
            end;
          end;
       tret2 := false;
       if (oPesquisa.Pagina['Detalhe2'] <> nil ) then
       begin
          with oPesquisa.Pagina['Detalhe2']   do
          begin
            for i := 0 to NumLinhas - 1 do
            begin
               if checked[i] and (variavel[i,0] <> '') then
               begin
                  tret2 := true;
                  break;
               end;
            end;
          end;
       end;}
     // versao Nova
       BMark := GetBookMark;
       DiversosFiltros(tblLocalMov_PgRc);

       GotoBookMark(BMark);
       FreeBookMark(BMark);
       tret := false;
       if (tret1 or tret2 or tret3) then
       begin
          if tret1 and (oDetalhe1.ListRecord.Count <> 0) then  tret := true;
          if tret2  and (oDetalhe2.ListRecord.Count <> 0) then tret := true;
          if tret3  and (oDetalheCentro.ListRecord.Count <> 0) then tret := true;
       end
       else
          tret := true;




      if tret = true then
      begin
          with oDetalhe1 do
          begin
             for i := 0 to Campos.Count - 1 do
                 if Campos.Soma[i] = true then
                    Campos.TotalGeral[i] :=
                        Campos.TotalGeral[i] + Campos.Total[i];
          end;
          with oDetalhe2 do
          begin
             for i := 0 to Campos.Count - 1 do
                 if Campos.Soma[i] = true then
                    Campos.TotalGeral[i] :=
                      Campos.TotalGeral[i] + Campos.Total[i];
          end;
          with oDetalheCentro do
          begin
             for i := 0 to Campos.Count - 1 do
                 if Campos.Soma[i] = true then
                    Campos.TotalGeral[i] :=
                      Campos.TotalGeral[i] + Campos.Total[i];
          end;


          oMestre.ListRecord.Add(pointer(recno));
          FuncaoSoma(oMestre.Campos,tblLocalMov_PgRc,false);
       end;

       next;
     end;
 end;

 OMestre.oTable.EnableControls;

 if oMestre.oTable.active = false then
    oMestre.oTable.active := true;
 with oMestre do
 begin
   if ListRecord.Count > 0 then
   begin
      PointRecord := 0;
      oTable.CursorPosChanged;
      oTable.Refresh;
      oTable.First;



   end
   else
   begin
      PointRecord := -1;
      oTable.CursorPosChanged;
      oTable.Refresh;
   end;
 end;

end;

procedure TDmFinan.FiltrosDetalhes(DataSet : TDataSet);
var
tmestre : integer;
treg : Longint;
i : integer;
tret, tret1,tret2 : Boolean;


begin

  tret1 := false;
  if oPesquisa.Pagina['Detalhe1'] <> nil then
  with oPesquisa.Pagina['Detalhe1']   do
  begin
      for i := 0 to NumLinhas - 1 do
      begin
         if checked[i] and (variavel[i,0] <> '') then
         begin
            tret1 := true;
            break;
         end;
      end;
  end;
  tret2 := false;
  if (oPesquisa.Pagina['Detalhe2'] <> nil ) then
  begin
      with oPesquisa.Pagina['Detalhe2']   do
      begin
         for i := 0 to NumLinhas - 1 do
         begin
           if checked[i] and (variavel[i,0] <> '') then
           begin
              tret2 := true;
              break;
           end;
         end;
      end;
  end;





 with oDetalhe1 do
 begin
     ListRecord.Clear;
    // otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;

 end;
 with oDetalhe2 do
 begin
     ListRecord.Clear;
   //  otable.DisableControls;
      for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;

 with DataSet as TTable do tmestre := FieldbyName('MOV_ID').asInteger;
 if tmestre <> 0 then
 begin
   With tblMov_Fin do
   begin
    // if active = true then active := false;
     active := true;

     indexname := 'IFIN6';
     IndexDefs.Update;

     setkey;
     fieldbyName('OUTRO_ID').asInteger := tmestre;
     gotokey;
     if not tret1 then
     begin
        while not eof and (fieldbyName('OUTRO_ID').asInteger = tmestre)do
        begin
          FuncaoSoma(oDetalhe1.Campos,tblMov_Fin,false);
          oDetalhe1.ListRecord.Add(Pointer(recno));
          next;
        end;
     end
     else
     begin
        tret := false;
        while not eof and (fieldbyName('OUTRO_ID').asInteger = tmestre) and (not tret) do
        begin
            with oPesquisa.Pagina['Detalhe1']   do
            begin
              tret := true;
              for i := 0 to NumLinhas - 1 do
              begin
                 if checked[i] and (variavel[i,0] <> '') then
                 begin
                    if funcao[i] <> nil then
                     tret := tret and ffuncao_filtro(Funcao[i])(oPesquisa.Pagina['Detalhe1'],i,tblMov_Fin)
                    else
                      tret := tret and TesteFinCondicao(variavel[i,0],Campo[i],
                              tblMov_Fin);

                 end;
              end;
              if tret = true then Continue;
            end;
            next;
        end;
        if tret = true then
        begin
           setkey;
           fieldbyName('OUTRO_ID').asInteger := tmestre;
           gotokey;
           while not eof and (fieldbyName('OUTRO_ID').asInteger = tmestre)do
           begin
             FuncaoSoma(oDetalhe1.Campos,tblMov_Fin,false);
             oDetalhe1.ListRecord.Add(Pointer(recno));
             next;
           end;
        end;
     end;
   end;
   With tblMov_Aprop do
   begin
    // if active = true then active := false;
     active := true;
     indexname := 'IAPRO6';
     IndexDefs.Update;

     setkey;
     fieldbyName('OUTRO_ID').asInteger := tmestre;
     gotoKey;
     if not tret2 then
     begin
        while not eof and (fieldbyName('OUTRO_ID').asInteger = tmestre)do
        begin
          FuncaoSoma(oDetalhe2.Campos,tblMov_Aprop,false);
          oDetalhe2.ListRecord.Add(Pointer(recno));
          next;
        end;
     end
     else
     begin                                      // basta um dos lançamentos ser verdadeiro
        tret := false;
        while not eof and (fieldbyName('OUTRO_ID').asInteger = tmestre) and (not tret) do
        begin
            with oPesquisa.Pagina['Detalhe2']   do
            begin
               tret := true;
               for i := 0 to NumLinhas - 1 do
               begin
                  if checked[i] and (variavel[i,0] <> '') then
                  begin
                     tret := tret and TesteCondicao(variavel[i,0],Campo[i],
                              tblMov_Aprop);
                  end;
               end;
               if tret = true then continue;
            end;
            next;
        end;
        if tret = true then
        begin
           setkey;
           fieldbyName('OUTRO_ID').asInteger := tmestre;
           gotokey;
           while not eof and (fieldbyName('OUTRO_ID').asInteger = tmestre)do
           begin
             FuncaoSoma(oDetalhe2.Campos,tblMov_Aprop,false);
             oDetalhe2.ListRecord.Add(Pointer(recno));
             next;
           end;
        end;
     end;
   end;
 end;



 with oDetalhe1 do
 begin
   normal := false;
   if ListRecord.Count > 0 then
   begin
      PointRecord := 0;
      oTable.CursorPosChanged;
      oTable.Refresh;
      oTable.First;
    //  oTable.Refresh;
   end
   else
   begin
      PointRecord := -1;
      oTable.CursorPosChanged;
      oTable.Refresh;
   end;
 end;

 with oDetalhe2 do
 begin
   normal := false;
   if ListRecord.Count > 0 then
   begin
      PointRecord := 0;
      oTable.CursorPosChanged;
      oTable.Refresh;
      oTable.First;
      //oTable.Refresh;

   end
   else
   begin
      PointRecord := -1;
      oTable.CursorPosChanged;
      oTable.Refresh;
   end;


 end;

 // coloque os totais
 if not (oDetalhe1.oTable.ControlsDisabled ) then  oDetalhe1.ColocaTotal;
 if not (oDetalhe2.oTable.ControlsDisabled ) then  oDetalhe2.ColocaTotal;




end;



{$endif}






procedure TDmFinan.DiversosFiltros(DataSet : TDataSet);
begin
FiltroCentros(DataSet);
FiltrosDetalhes(DataSet);
end;




procedure TDmFinan.FiltroCentros(DataSet : TDataSet);
var
tmestre : integer;
i : integer;
tret1, tret : Boolean;
begin

 with oDetalheCentro do
 begin
     ListRecord.Clear;
    // otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;

 end;

 with oDetalheEst do
 begin
     ListRecord.Clear;
    // otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;

 end;

 with oVendas do
 begin
     ListRecord.Clear;
    // otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;

 end;


 tret1 := false;
  if oPesquisa.Pagina['DetalheCentro'] <> nil then
  with oPesquisa.Pagina['DetalheCentro']   do
  begin
      for i := 0 to NumLinhas - 1 do
      begin
         if checked[i] and (variavel[i,0] <> '') then
         begin
            tret1 := true;
            break;
         end;
      end;
  end;




 with DataSet as TTable do tmestre := FieldbyName('MOV_ID').asInteger;

 if tmestre <> 0 then
 With dmTrab.tblCTACentro do
 begin
   //if active = true then active := false;
   active := true;
   indexname := 'ICTAC4';
   IndexDefs.Update;

   setkey;
   fieldbyName('MOV_ID').asInteger := tmestre;
   gotonearest;
   if not tret1 then
     begin
        while not eof and (fieldbyName('MOV_ID').asInteger = tmestre)do
        begin
          FuncaoSoma(oDetalheCentro.Campos,dmtrab.tblctaCentro,false);
          oDetalheCentro.ListRecord.Add(Pointer(RECNO));
          next;
        end;
     end
     else
     begin
        tret := false;
        while not eof and (fieldbyName('MOV_ID').asInteger = tmestre) and (not tret) do
        begin
          with oPesquisa.Pagina['DetalheCentro']   do
          begin
            tret := true;
            for i := 0 to NumLinhas - 1 do
            begin
               if checked[i] and (variavel[i,0] <> '') then
                   if funcao[i] <> nil then
                      tret := tret and ffuncao_filtro(Funcao[i])(oPesquisa.Pagina['DetalheCentro'],i,dmtrab.tblctaCentro)
                   else
                      tret := tret and TesteCondicao(variavel[i,0],Campo[i],
                         dmtrab.tblctaCentro);

            end;
            if tret = true then continue;
          end;
          next;
        end;
        if tret = true then
        begin
           setkey;
           fieldbyName('MOV_ID').asInteger := tmestre;
           gotokey;
           while not eof and (fieldbyName('MOV_ID').asInteger = tmestre)do
           begin
             FuncaoSoma(oDetalheCentro.Campos,dmtrab.tblctaCentro,false);
             oDetalheCentro.ListRecord.Add(Pointer(RECNO));
             next;
           end;
        end;
     end;

{   while not eof and (fieldbyName('MOV_ID').asInteger = tmestre)do
   begin
       FuncaoSoma(oDetalheCentro.Campos,dmtrab.tblctaCentro,false);
       oDetalheCentro.ListRecord.Add(Pointer(RECNO));
       next;
   end;
  {
  tret := true;
       if oPesquisa.Pagina['Geral'] <> nil then
          with oPesquisa.Pagina['Geral']   do
          begin
            for i := 0 to NumLinhas - 1 do
            begin
               if checked[i] and (variavel[i,0] <> '') then
                   if funcao[i] <> nil then
                      tret := ffuncao_filtro(Funcao[i])(oPesquisa.Pagina['Geral'],i,tblCentroDBCR)
                   else
                      tret := TesteCondicao(variavel[i,0],Campo[i],
                         tblCentroDBCR);
               if tret = false then break;
            end;
          end;
       if tret = false then
       begin
          Next;
          Continue;
       end;

   }

 end;



 if tmestre <> 0 then
 if (TipoConta = 1) then  // compras
 begin
   With dmTrab.tblMovEst do
   begin
     if active = true then active := false;
     active := true;
     indexname := 'IMES6';
     IndexDefs.Update;

     setkey;
     fieldbyName('MOV_ID').asInteger := tmestre;
     gotonearest;
     while not eof and (fieldbyName('MOV_ID').asInteger = tmestre)do
     begin
       FuncaoSoma(oDetalheEst.Campos,dmtrab.tblMovEst,false);
       oDetalheEst.ListRecord.Add(Pointer(RECNO));
       next;
     end;
   end;
 end
 else
 begin
   With dmTrab.tblVendas do
   begin
     if active = true then active := false;
     active := true;
     indexname := 'IVEN4';
     IndexDefs.Update;

     setkey;
     fieldbyName('MOV_ID').asInteger := tmestre;
     gotonearest;
     while not eof and (fieldbyName('MOV_ID').asInteger = tmestre)do
     begin
       FuncaoSoma(oVendas.Campos,dmtrab.tblVendas,false);
       oVendas.ListRecord.Add(Pointer(RECNO));
       next;
     end;
   end;
 end;





 with oDetalheCentro do
 begin
   normal := false;
   if ListRecord.Count > 0 then
   begin
      PointRecord := 0;
      oTable.CursorPosChanged;
      oTable.Refresh;
      oTable.First;
    //  oTable.Refresh;
   end
   else
   begin
      PointRecord := -1;
      oTable.CursorPosChanged;
      oTable.Refresh;
   end;
 end;

 if TipoConta = 1 then
 with oDetalheEst do
 begin
   normal := false;
   if ListRecord.Count > 0 then
   begin
      PointRecord := 0;
      oTable.CursorPosChanged;
      oTable.Refresh;
      oTable.First;
    //  oTable.Refresh;
   end
   else
   begin
      PointRecord := -1;
      oTable.CursorPosChanged;
      oTable.Refresh;
   end;
 end;

 if TipoConta = 2 then
 with oVendas do
 begin
   normal := false;
   if ListRecord.Count > 0 then
   begin
      PointRecord := 0;
      oTable.CursorPosChanged;
      oTable.Refresh;
      oTable.First;
    //  oTable.Refresh;
   end
   else
   begin
      PointRecord := -1;
      oTable.CursorPosChanged;
      oTable.Refresh;
   end;
 end;
  // coloque os totais
 with oDetalheCentro do
    if not (oTable.ControlsDisabled ) then ColocaTotal;
 if TipoConta = 1 then
 with oDetalheEst do
    if not (oTable.ControlsDisabled ) then ColocaTotal;
 if TipoConta = 2 then
   with oVendas do
    if not (oTable.ControlsDisabled ) then ColocaTotal;


end;

{$ifndef Versao2}


procedure TDmFinan.FiltroFinan(tdata1,tdata2:TDateTime);

var
tmestre : integer;

i,j : integer;
tret, tret1, tret2 : boolean;
bMark :TBookMark;

begin

 with oReceber do
 begin
     ListRecord.Clear;
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;

 with oPagar do
 begin
     ListRecord.Clear;
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;


// preciso começar percorrendo a tabela MOVFIN para identificar os MOV_ID na tabela auxxiliar
// para ajudar a pesquisa verifica a partir da data
//
 if (tdata2 = null ) or (tData2 < tData1) then
    tdata2  := tData1;

 with tbllocalMovFin do
 begin
    if active = false then active := true;
    indexname := 'IMOV1';  // pela data
    IndexDefs.Update;
    SetKey;
    fieldbyname('DATA').asDateTime := tData1;
    GotoNearest;
    while not(Eof = true)  and
      (FieldbyName('DATA').AsDateTime >= tData1) and
       (FieldbyName('DATA').AsDateTime <= tdata2)
     do
     begin
       if (fieldbyName('TP_FIN').asBoolean = false) then
       begin
          next;
          continue;
       end;
       tret := true;
       if oPesqFin.Pagina['Geral'] <> nil then
          with oPesqFin.Pagina['Geral']   do
          begin
            for i := 0 to NumLinhas - 1 do
            begin
               if checked[i] and (variavel[i,0] <> '') then
                   if funcao[i] <> nil then
                      tret := ffuncao_filtro(Funcao[i])(oPesqFin.Pagina['Geral'],i,tblLocalMovFin)
                   else
                      tret := TesteCondicao(variavel[i,0],Campo[i],
                         tblLocalMovFin);
               if tret = false then break;
            end;
          end;
       if tret = false then
       begin
          Next;
          Continue;
       end;
       if (fieldbyName('TIPO').asString = 'R') then
       begin
           oReceber.ListRecord.Add(pointer(recno));
           FuncaoSoma(oReceber.Campos,tblLocalMovFin,false);
       end
       else
       if (fieldbyName('TIPO').asString = 'P') then
       begin
           oPagar.ListRecord.Add(pointer(recno));
           FuncaoSoma(oPagar.Campos,tblLocalMovFin,false);
       end;
       next;
     end;
 end;



 with oReceber do
 begin
   oTable.EnableControls;
   if  oTable.active = false then   oTable.active := true;
   if ListRecord.Count > 0 then
   begin
      PointRecord := 0;
      oTable.CursorPosChanged;
      oTable.Refresh;
      oTable.First;
   end
   else
   begin
      PointRecord := -1;
      oTable.CursorPosChanged;
      oTable.Refresh;
   end;
 end;
 with oPagar do
 begin
   oTable.EnableControls;
   if  oTable.active = false then   oTable.active := true;
   if ListRecord.Count > 0 then
   begin
      PointRecord := 0;
      oTable.CursorPosChanged;
      oTable.Refresh;
      oTable.First;
   end
   else
   begin
      PointRecord := -1;
      oTable.CursorPosChanged;
      oTable.Refresh;
   end;
 end;


end;

{$else}
procedure TDmFinan.FiltroFinan(tdata1,tdata2:TDateTime);

var
tmestre : integer;

i,j : integer;
tret, tret1, tret2 : boolean;
bMark :TBookMark;

begin

 with oReceber do
 begin
     ListRecord.Clear;
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;

 with oPagar do
 begin
     ListRecord.Clear;
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;


// preciso começar percorrendo a tabela MOVFIN para identificar os MOV_ID na tabela auxxiliar
// para ajudar a pesquisa verifica a partir da data
//
 if (tdata2 = null ) or (tData2 < tData1) then
    tdata2  := tData1;

 with tblMov_Fin do
 begin
    if active = false then active := true;
    indexname := 'IFIN1';  // pela data
    IndexDefs.Update;
    SetKey;
    fieldbyname('DATA').asDateTime := tData1;
    GotoNearest;
    while not(Eof = true)  and
      (FieldbyName('DATA').AsDateTime >= tData1) and
       (FieldbyName('DATA').AsDateTime <= tdata2)
     do
     begin
       if (fieldbyName('TP_FIN').asBoolean = false) then
       begin
          next;
          continue;
       end;
       tret := true;
       if oPesqFin.Pagina['Geral'] <> nil then
          with oPesqFin.Pagina['Geral']   do
          begin
            for i := 0 to NumLinhas - 1 do
            begin
               if checked[i] and (variavel[i,0] <> '') then
                   if funcao[i] <> nil then
                      tret := ffuncao_filtro(Funcao[i])(oPesqFin.Pagina['Geral'],i,tblMov_Fin)
                   else
                      tret := TesteCondicao(variavel[i,0],Campo[i],
                         tblMov_Fin);
               if tret = false then break;
            end;
          end;
       if tret = false then
       begin
          Next;
          Continue;
       end;
       if (fieldbyName('TIPO').asString = 'R') then
       begin
           oReceber.ListRecord.Add(pointer(recno));
           FuncaoSoma(oReceber.Campos,tblMov_Fin,false);
       end
       else
       if (fieldbyName('TIPO').asString = 'P') then
       begin
           oPagar.ListRecord.Add(pointer(recno));
           FuncaoSoma(oPagar.Campos,tblMov_Fin,false);
       end;
       next;
     end;
 end;



 with oReceber do
 begin
   oTable.EnableControls;
   if  oTable.active = false then   oTable.active := true;
   if ListRecord.Count > 0 then
   begin
      PointRecord := 0;
      oTable.CursorPosChanged;
      oTable.Refresh;
      oTable.First;
   end
   else
   begin
      PointRecord := -1;
      oTable.CursorPosChanged;
      oTable.Refresh;
   end;
 end;
 with oPagar do
 begin
   oTable.EnableControls;
   if  oTable.active = false then   oTable.active := true;
   if ListRecord.Count > 0 then
   begin
      PointRecord := 0;
      oTable.CursorPosChanged;
      oTable.Refresh;
      oTable.First;
   end
   else
   begin
      PointRecord := -1;
      oTable.CursorPosChanged;
      oTable.Refresh;
   end;
 end;


end;

{$endif}


                          // gerencial
procedure TDmFinan.FiltroDBCR(tdata1,tdata2:TDateTime);

var
tmestre : integer;

i,j : integer;
tret, tret1, tret2 : boolean;
bMark :TBookMark;

begin

 with oCredito do
 begin
     ListRecord.Clear;
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;

 with oDebito do
 begin
     ListRecord.Clear;
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;


// preciso começar percorrendo a tabela MOVFIN para identificar os MOV_ID na tabela auxxiliar
// para ajudar a pesquisa verifica a partir da data
//
 if (tdata2 = null ) or (tData2 < tData1) then
    tdata2  := tData1;

 with tblCentroDBCR do
 begin
    if active = false then active := true;
    indexname := 'ICTAC2';  // pela data
    IndexDefs.Update;
    SetKey;
    fieldbyname('DATA').asDateTime := tData1;
    GotoNearest;
    while not(Eof = true)  and
      (FieldbyName('DATA').AsDateTime >= tData1) and
       (FieldbyName('DATA').AsDateTime <= tdata2)
     do
     begin
       tret := true;
       if oPesqDBCR.Pagina['Geral'] <> nil then
          with oPesqDBCR.Pagina['Geral']   do
          begin
            for i := 0 to NumLinhas - 1 do
            begin
               if checked[i] and (variavel[i,0] <> '') then
                   if funcao[i] <> nil then
                      tret := ffuncao_filtro(Funcao[i])(oPesqDBCR.Pagina['Geral'],i,tblCentroDBCR)
                   else
                      tret := Testeigualdade(variavel[i,0],Campo[i],
                         tblCentroDBCR);
               if tret = false then break;
            end;
          end;
       if tret = false then
       begin
          Next;
          Continue;
       end;
       if (fieldbyName('DBCR').asString = 'C') then
       begin
           oCredito.ListRecord.Add(pointer(recno));
           FuncaoSoma(oCredito.Campos,tblCentroDBCR,false);
       end
       else
       if (fieldbyName('DBCR').asString = 'D') then
       begin
           oDebito.ListRecord.Add(pointer(recno));
           FuncaoSoma(oDebito.Campos,tblCentroDBCR,false);
       end;
       next;
     end;
 end;



 with oCredito do
 begin
   oTable.EnableControls;
   if  oTable.active = false then   oTable.active := true;
   if ListRecord.Count > 0 then
   begin
      PointRecord := 0;
      oTable.CursorPosChanged;
      oTable.Refresh;
      oTable.First;
   end
   else
   begin
      PointRecord := -1;
      oTable.CursorPosChanged;
      oTable.Refresh;
   end;
 end;
 with oDebito do
 begin
   oTable.EnableControls;
   if  oTable.active = false then   oTable.active := true;
   if ListRecord.Count > 0 then
   begin
      PointRecord := 0;
      oTable.CursorPosChanged;
      oTable.Refresh;
      oTable.First;
   end
   else
   begin
      PointRecord := -1;
      oTable.CursorPosChanged;
      oTable.Refresh;
   end;
 end;


end;



procedure TDmFinan.tblCtaCentroBeforePost(DataSet: TDataSet);
var
oquery : tquery;
begin
  if (not DesligueConfirma) then
  begin
    with DataSet do
    begin
        if Name = 'TabEst' then
        begin
           if FieldbyName('CODSER').IsNull or
           FieldbyName('NUM_MOD').IsNull or FieldbyName('SETOR').IsNull or
           FieldbyName('GLEBA').IsNull then
           begin
              ShowMessage('Preencha. Campos Incompletos');
              Abort;
           end;
        end
        else   if Name = 'TabCentro' then
        begin
          if FieldbyName('CODSER').IsNull or
           FieldbyName('NUM_MOD').IsNull or FieldbyName('SETOR').IsNull or
           FieldbyName('GLEBA').IsNull or FieldbyName('ICODSER').IsNull then
           begin
              ShowMessage('Preencha. Campos Incompletos');
              Abort;
           end;
        end;
    end;
    if MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
    begin
       DataSet.Cancel;
       Abort;
    end;
  end;
  if (oMestre.oTable.Eof and oMestre.oTable.Bof) then
  begin
     Abort;
  end;
  if DataSet.State in [dsInsert,dsEdit] then
  with DataSet as TTable1 do
  begin

     if fieldbyName('VALOR').isnull then
     begin
       ShowMessage('Valor Nao Pode Ser Nulo');
       DataSet.Cancel;
       Abort;
     end;
     BeforePostGereMax_Id(DataSet);
     if FieldbyName('DOC').asString = '' then
        FieldbyName('DOC').asString := oMestre.oTable.FieldbyName('DOC_FISC').asString;
     if DataSet.state in [dsInsert] then  FieldbyName('MOV_ID').asInteger := oMestre.oTable.FieldbyName('MOV_ID').asInteger;
     if Name = 'TabCentro' then
     begin
         if FieldbyName('DATA').isnull then
            FieldbyName('DATA').asDateTime := oMestre.oTable.FieldbyName('DATA').asDateTime;
          if tipoconta = 2 then
             FieldbyName('DBCR').asString := 'C'
          else
             FieldbyName('DBCR').asString := 'D';
     end
     else if Name = 'TabEst' then
     begin
          FieldbyName('FORN').asString := oMestre.oTable.FieldbyName('EMISSOR').asString;
        // irá depender de um decisão se permite ou não que a data de entrada seja diferente da n.f.
          FieldbyName('DATA').asDateTime := FieldbyName('DATAC').asDateTime;
          if DataSet.state in [dsInsert] then
          begin
           FieldbyName('TIPO').asString := 'E';
           try
            oquery := Tquery.Create(self);
            with oquery do
            begin
               DatabaseName := 'DBESTOQUE';
               with sql do
               begin
                clear;
                Add('select max(numero) as numero from movest');
              end;
              active := true;
              if not eof then
                dataset.FieldByName('Numero').AsInteger := fieldbyname('numero').AsInteger + 1;
              active :=false;
              destroy;
            end;
            except
              showmessage('Erro ao incluir Numero');
            end;
          end;
     end;
  end;
end;

procedure TDmFinan.tblVendasBeforePost(DataSet: TDataSet);
function UltimoContrato(tsafra,tprod:string):string;
var
pesqTable : TQuery;
begin
   result := '';
   pesqTable := TQuery.Create(self);
   pesqTable.DatabaseName := oVendas.oTable.DataBaseName;
   with PesqTable do
   begin
     params.clear;
     Params.CreateParam(ftString,'PSAFRA',ptunKnown);
     Params.CreateParam(ftString,'PPROD',ptunKnown);
     Sql.Clear;
     Sql.Add('Select SAFRA,PROD,CONT from Vendas');
     Sql.Add('where ( SAFRA =  :PSAFRA) and');
      Sql.Add('( PROD =  :PPROD) ');
     Sql.Add('order by SAFRA,PROD,CONT');

     ParambyName('PSAFRA').AsString := tsafra;
     ParambyName('PPROD').AsString := tprod;
     Active := true;
   end;
   if pesqTable.Eof   then
       result := complete('1',3)
   else
   begin
     pesqTable.Last;
      result :=
      complete(trim(inttostr((PesqTable.fieldbyName('CONT').asInteger + 1))),3);
   end;
   PesqTable.active := false;
   PesqTable.Destroy;
end;

begin
  if MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     DataSet.Cancel;
     Abort;
  end;
  if (oMestre.oTable.Eof and oMestre.oTable.Bof) then
  begin
     Abort;
  end;
  if DataSet.State in [dsInsert,dsEdit] then
  with DataSet as TTable1 do
  begin
     if fieldbyName('VALOR').isnull then
     begin
       ShowMessage('Valor Nao Pode Ser Nulo');
       DataSet.Cancel;
       Abort;
     end;
     if fieldbyName('QUANT').isnull then
     begin
       ShowMessage('Quantidade Nao Pode Ser Nulo');
       DataSet.Cancel;
       Abort;
     end;
     FieldbyName('DOC').asString := oMestre.oTable.FieldbyName('DOC_FISC').asString;
     FieldbyName('DATA').asDAteTime := oMestre.oTable.FieldbyName('DATA').asDAteTime;
    // FieldbyName('FIRMA').asString := oMestre.oTable.FieldbyName('EMISSOR').asString;
     if DataSet.state in [dsInsert] then  FieldbyName('MOV_ID').asInteger := oMestre.oTable.FieldbyName('MOV_ID').asInteger;
     if FieldbyName('CONT').isNull then
        FieldbyName('CONT').asstring := UltimoContrato(fieldbyName('SAFRA').asString,fieldbyName('PROD').asString);
     if FieldbyName('CONT').isNull then
     begin
       ShowMessage('Ordem não Numerada.Cancelado');
       DataSet.Cancel;
       Abort;
     end;
     FieldbyName('PRECO').asFloat := ptRound((FieldbyName('VALOR').asFloat/FieldbyName('QUANT').asFloat),4);
      BeforePostGereMax_Id(DataSet);
  end;

end;


procedure TDmFinan.tblVendasonNewRecord(DataSet: TDataSet);
function GeraChavePrimaria(DataSet : TDataSet):integer;
var
PesqTable : TTable;
begin
  result := 0;
  with DataSet as TTable do
  begin
   pesqTable := TTable.Create(self);
   pesqTable.Name := 'tblPesqVV';
   pesqTable.DatabaseName := DataBaseName;
   pesqTable.TableName := TableName;
   pesqTable.IndexFiles.Assign(IndexFiles);
   if uppercase(TableName) = 'VENDAS.DBF' then  pesqTable.IndexName := 'IVEN5'
   else
   begin
     ShowMessage(tableName + 'Nao reconhecido');
     PesqTable.Destroy;
     exit;
   end;
  end;
 try
  with PesqTable do
  begin
    Active := true;
    Last;
    if (not bof) then
        result := FieldByName('OUTRO_ID').asInteger;
    if result <> 0 then
      INC(result,1);
     active := false;
  end;
  finally
    PesqTable.Destroy;
  end;

end;

var
tultimo : integer;

begin
 tultimo := 0;
 try
   tultimo := GeraChavePrimaria(DataSet);
  if tultimo <> 0 then
     with DataSet do  FieldByName('OUTRO_ID').asInteger := tultimo
 except
   abort;
 end;
 DataSet.FieldbyName('SAFRA').asstring := FormatDateTime('yyyy',oMestre.oTable.fieldbyName('DATA').asDateTime);
 DataSet.FieldbyName('FIRMA').asString := oMestre.oTable.FieldbyName('EMISSOR').asString;
 with DataSet do begin
     if (Fields.FindField('ID') <> nil) then
        FieldbyName('ID').AsInteger := GereMax_Id(DataSet) + 1
    else
    if (Fields.Count = 0) then
       FieldbyName('ID').AsInteger := GereMax_Id(DataSet) + 1;

 end;

end;




procedure TDmFinan.tblCtaCentroBeforeDelete(DataSet: TDataSet);
begin
  if (not DesligueConfirma) then
  begin
  if MessageDlg('Confirma Exclusão?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     //DataSet.Cancel;
     Abort;
  end;
  end;
  if (DataSet as TTable1).Name = 'TabCentro' then
  begin
      FuncaoSub(oDetalheCentro.Campos,DataSet as TTable1,false);
      oDetalheCentro.ColocaTotal;
  end;
  if (DataSet as TTable1).Name = 'TabEst' then
  begin
      FuncaoSub(oDetalheEst.Campos,DataSet as TTable1,false);
      oDetalheEst.ColocaTotal;
  end;
  if uppercase((DataSet as TTable1).Name) = 'TABVENDAS' then
  begin
      FuncaoSub(oVendas.Campos,DataSet as TTable1,false);
      oVendas.ColocaTotal;
  end;

end;

procedure TdmFinan.tblCentroDBCRBeforePost(DataSet: TDataSet);
begin
if MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     DataSet.Cancel;
     Abort;
  end;
  if DataSet.State in [dsInsert] then
  begin
    BeforePostGereMax_Id(DataSet);
    if uppercase((DataSet as TTable1).Name) = 'TABDB' then
       DataSet.FieldbyName('DBCR').asString := 'D'
    else
      Dataset.FieldbyName('DBCR').asString := 'C';
  end;

end;

procedure TdmFinan.tblCentroDBCRBeforeDelete(DataSet: TDataSet);
begin
  if MessageDlg('Confirma Exclusão?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     //DataSet.Cancel;
     Abort;
  end;
  if uppercase((DataSet as TTable1).Name) = 'TABDB' then
  begin
      FuncaoSub(oDebito.Campos,DataSet as TTable1,false);
      oDebito.ColocaTotal;
  end;
   if uppercase((DataSet as TTable1).Name) = 'TABCR' then
  begin
      FuncaoSub(oCredito.Campos,DataSet as TTable1,false);
      oCredito.ColocaTotal;
  end;
end;





procedure TDmFinan.tblMovFinBeforePost(DataSet: TDataSet);
begin
  if (not DesligueConfirma) then
    if MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
    begin
       DataSet.Cancel;
       Abort;
    end;
  if not Trig_INC_PgRC(DataSet) then abort;
  if (DataSet as TTable1).Name = 'TabMestre' then
      if not Pre_Inc_Mestre(DataSet) then abort;
  if (DataSet as TTable1).Name = 'TabDet1' then
      if not Pre_Inc_Det1(DataSet) then abort;
  if (DataSet as TTable1).Name = 'TabDet2' then
      if not Pre_Inc_Det2(DataSet) then abort;

  if ((DataSet as TTable1).Name = 'TabReceber') or
      ((DataSet as TTable1).Name = 'TabPagar') then
         if not Pre_Inc_Finan(DataSet) then abort;

  BeforePostGereMax_Id(DataSet);
end;

procedure TDmFinan.tblMovFinAfterPost(DataSet: TDataSet);
begin
with DataSet as TTable do
begin
  SalveAlteracoes(DAtaSet);

end;
end;


procedure TDmFinan.tblMovFinBeforeDelete(DataSet: TDataSet);
begin
  if  (not DesligueConfirma) then
     if MessageDlg('Confirma Exclusão?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
     begin
        Abort;
     end;

  if (DataSet as TTable1).Name = 'TabMestre' then
  begin
     if not Trig_Exc_PgRC(DataSet) then abort;
     FuncaoSub(oMestre.Campos,DataSet as TTable1,false);
     oMestre.ColocaTotal;
     exit;
  end;
  if ( DataSet as TTable1).Name = 'TabDet1' then
  begin
     FuncaoSub(oDetalhe1.Campos,DataSet as TTable1,true);
      oDetalhe1.ColocaTotal;
      exit;
  end;
  if (DataSet as TTable1).Name = 'TabDet2' then
  begin
    FuncaoSub(oDetalhe2.Campos,DataSet as TTable1,true);
    oDetalhe2.ColocaTotal;
    exit;
  end;
  if (DataSet as TTable1).Name = 'TabReceber' then
  begin
    FuncaoSub(oReceber.Campos,DataSet as TTable1,true);
    oReceber.ColocaTotal;
    //ColocaSaldo;
    exit;
  end;
  if (DataSet as TTable1).Name = 'TabPagar' then
  begin
    FuncaoSub(oPagar.Campos,DataSet as TTable1,true);
    oPagar.ColocaTotal;
   // ColocaSaldo;
    exit;
  end;


 // inherited;
end;

procedure TDmFinan.tblMovFinAfterCancel(DataSet: TDataSet);
begin

 if (DataSet as TTable1).Name = 'TabMestre' then begin FuncaoSoma(oMestre.Campos,DataSet as TTable1,false); exit; end;

 if ( DataSet as TTable1).Name = 'TabDet1' then begin  FuncaoSoma(oDetalhe1.Campos,DataSet as TTable1,true); exit; end;
 if (DataSet as TTable1).Name = 'TabDet2' then  begin  FuncaoSoma(oDetalhe2.Campos,DataSet as TTable1,true);exit; end;
 if (DataSet as TTable1).Name = 'TabCentro' then begin   FuncaoSoma(oDetalheCentro.Campos,DataSet as TTable1,true); exit; end;
 if (DataSet as TTable1).Name = 'TabEst' then  begin  FuncaoSoma(oDetalheEst.Campos,DataSet as TTable1,true);exit; end;
 if (DataSet as TTable1).Name = 'TabReceber' then  begin  FuncaoSoma(oREceber.Campos,DataSet as TTable1,true);exit; end;
 if (DataSet as TTable1).Name = 'TabPagar' then  begin  FuncaoSoma(oPagar.Campos,DataSet as TTable1,true);exit; end;
 if (DataSet as TTable1).Name = 'TabDB' then  begin  FuncaoSoma(oDebito.Campos,DataSet as TTable1,true);exit; end;
 if (DataSet as TTable1).Name = 'TabCR' then  begin  FuncaoSoma(oCredito.Campos,DataSet as TTable1,true);exit; end;
 if uppercase((DataSet as TTable1).Name) = 'TABVENDAS' then
    begin  FuncaoSoma(oVendas.Campos,DataSet as TTable1,true);exit; end;


end;

procedure TDmFinan.tblMovFinBeforeCancel(DataSet: TDataSet);
begin
 if DataSet.state in [dsInsert] then
    (DataSet as TTable).AfterCancel := nil
 else
    (DataSet as TTable).AfterCancel := tblMovFinAfterCancel;
 if (DataSet as TTable1).Name = 'TabMestre' then  FuncaoSub(oMestre.Campos,DataSet as TTable1,false);
 if ( DataSet as TTable1).Name = 'TabDet1' then   FuncaoSub(oDetalhe1.Campos,DataSet as TTable1,true);
 if (DataSet as TTable1).Name = 'TabDet2' then    FuncaoSub(oDetalhe2.Campos,DataSet as TTable1,true);
 if (DataSet as TTable1).Name = 'TabCentro' then  FuncaoSub(oDetalheCentro.Campos,DataSet as TTable1,true);
 if (DataSet as TTable1).Name = 'TabEst' then  FuncaoSub(oDetalheEst.Campos,DataSet as TTable1,true);
 if (DataSet as TTable1).Name = 'TabReceber' then  FuncaoSub(oReceber.Campos,DataSet as TTable1,true);
 if (DataSet as TTable1).Name = 'TabPagar' then  FuncaoSub(oPagar.Campos,DataSet as TTable1,true);
 if (DataSet as TTable1).Name = 'TabDB' then  FuncaoSub(oDebito.Campos,DataSet as TTable1,true);
 if (DataSet as TTable1).Name = 'TabCR' then  FuncaoSub(oCredito.Campos,DataSet as TTable1,true);
 if uppercase((DataSet as TTable1).Name) = 'TABVENDAS' then
    begin  FuncaoSub(oVendas.Campos,DataSet as TTable1,true);exit; end;

end;






// funcões trigers
// geral
function TDmFinan.Trig_INC_PgRC(DataSet:TDataSet):boolean;

function GeraChavePrimaria(DataSet : TDataSet):integer;
var
PesqTable : TTable;
begin
  result := 0;
  with DataSet as TTable do
  begin
   pesqTable := TTable.Create(self);
   pesqTable.Name := 'tblPesq';
   pesqTable.DatabaseName := DataBaseName;
   pesqTable.TableName := TableName;
   pesqTable.IndexFiles.Assign(IndexFiles);
   if TableName = 'MOV_PGRC.DBF' then  pesqTable.IndexName := 'IPGRC7'
   else
    if TableName = 'MOV_FIN.DBF' then  pesqTable.IndexName := 'IFIN7'
    else
     if TableName = 'MOV_APRO.DBF' then  pesqTable.IndexName := 'IAPRO7'
     else
       if TableName = 'MOVFIN.DBF' then  pesqTable.IndexName := 'IMOV7'
     else
     begin
       ShowMessage(tableName + 'Nao reconhecido');
       PesqTable.Destroy;
       exit;
     end;
  end;
 try
  with PesqTable do
  begin
    Active := true;
     Last;
     if (not bof) then
         result := FieldByName('MOV_ID').asInteger;


    if result <> 0 then
       INC(result,1)
     else
       result := 1;
     active := false;
  end;
  finally
    PesqTable.Destroy;
  end;

end;

var

tultimo : integer;
begin
result := true;
tultimo := 0;
if DataSet.State in [dsInsert] then
begin
   try
     tultimo := GeraChavePrimaria(DataSet);
     if tultimo <> 0 then
        with DataSet do  FieldByName('MOV_ID').asInteger := tultimo
     else
        result := false;
    except
      result := false;
    end;
end;

end;


function TDmFinan.Trig_EXC_PgRC(DataSet:TDataSet):boolean;
var
BMark : TBookMark;
tindexName : string;
tativo : boolean;
tmestre : integer;
begin

tmestre := DataSet.FieldbyName('MOV_ID').asInteger;
if tmestre = 0 then exit;
result := true;

{$ifdef Versao2}
with tblmov_FIN do
begin
  tativo := Active;
  if tativo then
  begin
     BMark := GetBookmark;
     tindexname := IndexName;
  end
  else
    Active := true;
  IndexName := 'IFIN6';
  IndexDefs.Update;
  SetKey;
  FieldbyName('OUTRO_ID').asInteger := tmestre;
  if (gotokey = true) then  result := false;
  if tativo then
  begin
    IndexName := tindexName;
    IndexDefs.Update;
    GotoBookmark(BMark);
  end
  else
    active := false;
  if result = false then
  begin
    if (copy(DataSet.FieldbyName('DOC_FISC').asString,1,10) = 'SIST_RURAL') or
       (copy(DataSet.FieldbyName('DOC_FISC').asString,1,9) = 'SIST_RESC') then
    begin
        DesligueConfirma := true;
        with oDetalhe1.oTable do
        begin
         First;
         while (FieldbyName('OUTRO_ID').asInteger = tmestre) and (not eof)  do
         begin
           if (not fieldbyName('CREDITO').isnull) and
             ( (copy(fieldbyName('CREDITO').asString,1,2) <> '00')) then
           begin
               edit;
               FieldbyName('OUTRO_ID').asInteger := 0;
               post;
               next;
               continue;
            end;
            delete;
         end;
        end;
        DesligueConfirma := false;
        result := true;
    end
    else
    begin
       {if tativo then
       begin
         IndexName := tindexName;
         IndexDefs.Update;
         GotoBookmark(BMark);
       end
       else
         active := false;}
       showMessage('Não Delete! Esse Registro é Mestre no Financeiro');
       exit;
    end;
  end;
  {if tativo then
  begin
     IndexName := tindexName;
     IndexDefs.Update;
     GotoBookmark(BMark);
  end
  else
     active := false;}
end;
with tblmov_APROP do
begin
  tativo := Active;
  if tativo then
  begin
     BMark := GetBookmark;
     tindexname := IndexName;
  end
  else
    Active := true;
  IndexName := 'IAPRO6';
  IndexDefs.Update;
  SetKey;
  FieldbyName('OUTRO_ID').asInteger := tmestre;
  if (gotokey = true) then  result := false;
  if tativo then
  begin
    IndexName := tindexName;
    IndexDefs.Update;
    GotoBookmark(BMark);
  end
  else
    active := false;
  if result = false then
  begin
    showMessage('Não Delete! Esse Registro é Mestre no Apropriacoes Contabeis');
    exit;
  end;
end;


{$endif}



with dmTrab.tblCTACentro do
begin
  tativo := Active;
  if tativo then
  begin
     BMark := GetBookmark;
     tindexname := IndexName;
  end
  else
    Active := true;
  IndexName := 'ICTAC4';
  IndexDefs.Update;
  SetKey;
  FieldbyName('MOV_ID').asInteger := tmestre;
  if (gotokey = true) then  result := false;
  if tativo then
  begin
    IndexName := tindexName;
    IndexDefs.Update;
    GotoBookmark(BMark);
  end
  else
    active := false;
  if result = false then
  begin
    if (copy(DataSet.FieldbyName('DOC_FISC').asString,1,10) = 'SIST_RURAL') or
       (copy(DataSet.FieldbyName('DOC_FISC').asString,1,9) = 'SIST_RESC') then
    begin
        DesligueConfirma := true;
        with oDetalheCentro.oTable do
        begin
          First;
          while (FieldbyName('MOV_ID').asInteger = tmestre) and (not eof)  do
          begin
            delete;
          end;
        end;
        DesligueConfirma := false;
        result := true;
    end
    else
    begin
       {if tativo then
       begin
         IndexName := tindexName;
         IndexDefs.Update;
         GotoBookmark(BMark);
       end
       else
         active := false;}
       showMessage('Não Delete! Esse Registro é Mestre em Centros de Resultados');
       exit;
    end;
  end;
  {if tativo then
  begin
     IndexName := tindexName;
     IndexDefs.Update;
     GotoBookmark(BMark);
  end
  else
     active := false;}
end;
with dmTrab.tblMovEst do
begin
  tativo := Active;
  if tativo then
  begin
     BMark := GetBookmark;
     tindexname := IndexName;
  end
  else
     Active := true;

  IndexName := 'IMES6';
  IndexDefs.Update;
  SetKey;
  FieldbyName('MOV_ID').asInteger := tmestre;
  if (gotokey = true) then  result := false;
  if tativo then
  begin
    IndexName := tindexName;
    IndexDefs.Update;
    GotoBookmark(BMark);
  end
  else
    active := false;
  if result = false then
  begin
    showMessage('Não Delete! Esse Registro é Mestre em Compras (  Estoque )');
    exit;
  end;
end;

{$ifndef Versao2}

with dmTrab.tblAUXFIn do
begin
    if not active then active := true;
    IndexName := 'IAUXF1';
    IndexDefs.Update;
    SetKey;
    FieldbyName('MESTRE').asInteger := tmestre;
    GotoNearest;
    while not eof and (FieldbyName('MESTRE').asInteger = tmestre) do
    begin
       delete;
    end;
    IndexName := 'IAUXF2';
    IndexDefs.Update;
    SetKey;
    FieldbyName('DETALHE').asInteger := tmestre;
    GotoNearest;
    while not eof and (FieldbyName('DETALHE').asInteger = tmestre) do
    begin
       delete;
    end;
end;
{$endif}

end;

function TDmFinan.Pre_Inc_Mestre(DataSet:TDataSet):boolean;
var
temissor :string;
bMark : TBookMark;
//pos : Integer;
begin
result := true;
if not DataSet.Modified then exit;
if not (DataSet.State in [dsEdit,dsInsert]) then exit;
if TipoConta = 1 then
   temissor := Ache_Emissor(DataSet.FieldbyName('CREDITO').asString)
else
   temissor := Ache_Emissor(DataSet.FieldbyName('DEBITO').asString);

DataSet.FieldbyName('EMISSOR').asString := temissor;

//FuncaoSub(oMestre.Campos,DataSet as TTable1);

if (DataSet.State in [dsInsert]) then
begin
{$ifndef Versao2}
  GraveAux(DataSet.FieldbyName('MOV_ID').asInteger,
       0,TipoCOnta,0,DataSet.FieldbyName('DATA').asDateTime);
{$else}
if TipoConta = 1 then
   DataSet.FieldByName('TIPO').asString := 'P'
else if TipoConta = 2 then
   DataSet.FieldByName('TIPO').asString := 'R';
{$endif}

  exit;
end;


if not (oDetalhe1.oTable.Eof) then
begin
   with oDetalhe1.oTable do
   begin
      bMark := GetBookmark;
      BeforePost := nil;
     // AfterPost  := nil;
      disablecontrols;
      first;
      while not eof do
      begin
         Edit;
         if TipoConta = 1 then
            fieldbyName('DEBITO').asString:= DataSet.FieldbyName('CREDITO').asString
         else
            fieldbyName('CREDITO').asString:= DataSet.FieldbyName('DEBITO').asString;
         fieldbyName('DOC_FISC').asString:= DataSet.FieldbyName('DOC_FISC').asString;
         fieldbyName('DATA_EMI').asDateTime := DataSet.FieldbyName('DATA_EMI').asDateTime;
         if fieldbyName('EMISSOR').asString <> DataSet.FieldbyName('EMISSOR').asString then
            fieldbyName('FORN').asString := Ache_Descricao(DataSet.FieldbyName('EMISSOR').asString);
         fieldbyName('EMISSOR').asString:= DataSet.FieldbyName('EMISSOR').asString;

         Post;
         next;
      end;
      GotoBookMark(bMark);
      FreeBookMark(bMark);
      enablecontrols;
      BeforePost := tblMovFinBeforePost;
   //   AfterPost := tblMovFinAfterPost;
   end;

end;
if not (oDetalhe2.oTable.Eof) then
begin
   with oDetalhe2.oTable do
   begin
      bMark := GetBookmark;
      BeforePost := nil;
    //  AfterPOst := nil;
      disablecontrols;
      First;
      while not eof do
      begin
         Edit;
         fieldbyName('DOC_FISC').asString:= DataSet.FieldbyName('DOC_FISC').asString;
         fieldbyName('DATA_EMI').asDateTime := DataSet.FieldbyName('DATA_EMI').asDateTime;
         fieldbyName('EMISSOR').asString:= DataSet.FieldbyName('EMISSOR').asString;
         POst;
         next;
      end;
      GotoBookMark(bMark);
      FreeBookMark(bMark);
      enablecontrols;
      BeforePost := tblMovFinBeforePost;
    //  AfterPost := tblMovFinAfterPost;
   end;

end;

if (TipoConta = 2) then
if not (oVendas.oTable.Eof) then
begin
   with oVendas.oTable do
   begin
      bMark := GetBookmark;
      BeforePost := nil;
    //  AfterPOst := nil;
      disablecontrols;
      First;
      while not eof do
      begin
         Edit;
         fieldbyName('DOC').asString:= DataSet.FieldbyName('DOC_FISC').asString;
         fieldbyName('DATA').asDateTime := DataSet.FieldbyName('DATA_EMI').asDateTime;
         fieldbyName('FIRMA').asString:= DataSet.FieldbyName('EMISSOR').asString;
         POst;
         next;
      end;
      GotoBookMark(bMark);
      FreeBookMark(bMark);
      enablecontrols;
      BeforePost := tblVendasBeforePost;

   end;

end;






end;



function TDmFinan.Pre_Inc_Det1(DataSet:TDataSet):boolean;
var
tmestre : integer;
begin
result := true;
// irá funcionar como no pós
with DataSet do
begin
  FieldbyName('TP_FIN').asBoolean := true;
  if TipoConta = 1 then
  begin
       FieldbyName('TIPO').asString := 'P';
       if FieldbyName('HIST').asString = '' then
           FieldbyName('HIST').asString := 'PAGAMENTO';
       FieldbyName('DEBITO').asString := oMestre.oTable.FieldbyName('CREDITO').asString;
  end
  else
  begin
       FieldbyName('TIPO').asString := 'R';
       if FieldbyName('HIST').asString = '' then
          FieldbyName('HIST').asString := 'RECEBIMENTO';
       FieldbyName('CREDITO').asString := oMestre.oTable.FieldbyName('DEBITO').asString;
  end;
  fieldbyName('DOC_FISC').asString:= oMestre.oTable.FieldbyName('DOC_FISC').asString;
  fieldbyName('DATA_EMI').asDateTime := oMestre.oTable.FieldbyName('DATA_EMI').asDateTime;
  fieldbyName('EMISSOR').asString:= oMestre.oTable.FieldbyName('EMISSOR').asString;
  fieldbyName('VENC').asDateTime := FieldbyName('DATA').asDateTime;
  tmestre := oMestre.oTable.FieldbyName('MOV_ID').asInteger;

{$ifdef Versao2}
  fieldbyName('OUTRO_ID').asInteger := tmestre;
{$else}
  GraveAux(oMestre.oTable.FieldbyName('MOV_ID').asInteger,
       FieldbyName('MOV_ID').asInteger,TipoConta,TP_APAGAR,FieldbyName('DATA').asDateTime);
{$endif}

end;


end;

function TDmFinan.Pre_Inc_Det2(DataSet:TDataSet):boolean;
var
tmestre : integer;
begin
result := true;
with DataSet do
begin
   FieldbyName('TP_FIN').asBoolean := false;
   fieldbyName('DATA_EMI').asDateTime := oMestre.oTable.FieldbyName('DATA_EMI').asDateTime;
   fieldbyName('DOC_FISC').asString := oMestre.oTable.FieldbyName('DOC_FISC').asString;
   fieldbyName('EMISSOR').asString:= oMestre.oTable.FieldbyName('EMISSOR').asString;
   tmestre := oMestre.oTable.FieldbyName('MOV_ID').asInteger;

{$ifdef Versao2}
  fieldbyName('OUTRO_ID').asInteger := tmestre;
{$else}

  GraveAux(oMestre.oTable.FieldbyName('MOV_ID').asInteger,
       FieldbyName('MOV_ID').asInteger,TipoConta,TP_APROP,FieldbyName('DATA').asDateTime);

{$endif}

end;
//FuncaoSub(oDetalhe2.Campos,DataSet as TTable1 );
end;

function TDmFinan.Pre_Inc_Finan(DataSet:TDataSet):boolean;
var
tmestre : integer;
begin
result := true;
// irá funcionar como no pós
with DataSet do
begin
  if DataSet.State in [dsInsert] then
  begin
     FieldbyName('TP_FIN').asBoolean := true;
     if (DataSet as TTable1).Name = 'TabPagar'then
     begin
       FieldbyName('TIPO').asString := 'P';
     end
     else
     if (DataSet as TTable1).Name = 'TabReceber' then
     begin
       FieldbyName('TIPO').asString := 'R';
     end;
  end;
end;
end;








function TDmFinan.GraveAux(tmestre,tdetalhe,ttipo1,ttipo2:integer;tdata:TDateTime):boolean;
var
tret : boolean;
begin
result := true;
with dmTRab.tblAuxFin do
begin
   if not active then  active := true;
   indexname := 'IAUXF1';
   IndexDefs.Update;
   setkey;
   fieldbyName('MESTRE').asInteger := tmestre;
   gotonearest;
   tret := false;
   while (not eof) and ( not tret) and (fieldbyName('MESTRE').asInteger = tmestre) do
   begin
      if (fieldbyName('DETALHE').asInteger = tdetalhe) and (fieldbyName('TIPO').asInteger = ttipo1)
         and (fieldbyName('TIPO2').asInteger = ttipo2) then
      begin
         tret := true;
         continue;
      end;
      next;
   end;
   if tret then exit;
   Insert;
   fieldbyName('MESTRE').asInteger := tmestre;
   fieldbyName('DETALHE').asInteger := tdetalhe;
   fieldbyName('TIPO').asInteger := ttipo1;
   fieldbyName('TIPO2').asInteger := ttipo2;
   fieldbyName('MDATA').asDateTime := tdata;
   post;
end;

end;

function TDmFinan.DesfazVinculoPGRC(DataSet:TDataSet):boolean;
var
tret : boolean;
begin
 with DataSet as TTable do
 begin
    if (oMestre.oTable.FieldByName('MOV_ID').asInteger = FieldbyName('OUTRO_ID').asInteger) then
    begin
       BeforePost := nil;
        edit;
        FieldbyName('OUTRO_ID').asInteger := 0;
        post;
        BeforePost := tblMovFinBeforePost;
    end
 end;
end;

function TDmFinan.DesfazVinculoCentros(DataSet:TDataSet):boolean;
var
tret : boolean;
tBeforePost : TDATASETNotifYEvent;
begin
 with DataSet as TTable do
 begin
    if (oMestre.oTable.FieldByName('MOV_ID').asInteger = FieldbyName('MOV_ID').asInteger) then
    begin
       tbeforePOst := BeforePost;
       BeforePost := nil;
       edit;
       FieldbyName('MOV_ID').asInteger := 0;
       post;
       BeforePost := tBeforePost;
    end
 end;
end;





function TDmFinan.DesfazVinculo(tmestre,tdetalhe,ttipo1,ttipo2:integer;tdata:TDateTime):boolean;
var
tret : boolean;
begin
result := true;
with dmTRab.tblAuxFin do
begin
   if not active then  active := true;
   indexname := 'IAUXF1';
   IndexDefs.Update;
   setkey;
   fieldbyName('MESTRE').asInteger := tmestre;
   gotonearest;
   tret := false;
   while (not eof) and ( not tret) and (fieldbyName('MESTRE').asInteger = tmestre) do
   begin
      if (fieldbyName('DETALHE').asInteger = tdetalhe) and (fieldbyName('TIPO').asInteger = ttipo1)
         and (fieldbyName('TIPO2').asInteger = ttipo2) then
      begin
         tret := true;
         continue;
      end;
      next;
   end;
   if tret then
   begin
     delete;
   end;
end;

end;










procedure TDmFinan.tblMestreMovFinOnNewRecord(DataSet: TDataSet);
begin
 with DataSet as TTable1 do
 begin
     fieldbyName('DATA').asDAteTime := Date();
     if (Fields.FindField('ID') <> nil) then
        FieldbyName('ID').AsInteger := GereMax_Id(DataSet) + 1
     else
    if (Fields.Count = 0) then
       FieldbyName('ID').AsInteger := GereMax_Id(DataSet) + 1;
 end;
end;

procedure TDmFinan.tblDet2MovFinOnNewRecord(DataSet: TDataSet);
begin
 with DataSet as TTable1 do
 begin
     fieldbyName('DATA').asDAteTime := oMestre.oTable.fieldbyName('DATA').asDAteTime;
     if (Fields.FindField('ID') <> nil) then
        FieldbyName('ID').AsInteger := GereMax_Id(DataSet) + 1
        else
    if (Fields.Count = 0) then
       FieldbyName('ID').AsInteger := GereMax_Id(DataSet) + 1;
 end;
end;

procedure TDmFinan.tblDet1MovFinOnNewRecord(DataSet: TDataSet);
begin
 with DataSet as TTable1 do
 begin
     if tipoConta = 1 then
     begin
       fieldbyName('FORN').asString := Ache_Descricao(oMestre.oTable.fieldbyName('EMISSOR').asString);
       fieldbyName('CREDITO').asString := '00';
     end
     else
     begin
       fieldbyName('DEBITO').asString := '00';
     end;
     if (Fields.FindField('ID') <> nil) then
        FieldbyName('ID').AsInteger := GereMax_Id(DataSet) + 1
        else
    if (Fields.Count = 0) then
       FieldbyName('ID').AsInteger := GereMax_Id(DataSet) + 1;

 end;
end;



procedure TDmFinan.tblDetCentroOnNewRecord(DataSet: TDataSet);
begin
 with DataSet as TTable1 do
 begin
     fieldbyName('DATA').asDAteTime := oMestre.oTable.fieldbyName('DATA').asDAteTime;
     if (Fields.FindField('ID') <> nil) then
        FieldbyName('ID').AsInteger := GereMax_Id(DataSet) + 1
        else
    if (Fields.Count = 0) then
       FieldbyName('ID').AsInteger := GereMax_Id(DataSet) + 1;

 end;
end;


procedure TDmFinan.tblDetEstOnNewRecord(DataSet: TDataSet);
begin
with DataSet as TTable1 do
begin
     fieldbyName('DATAC').asDAteTime := oMestre.oTable.fieldbyName('DATA').asDAteTime;
     if (Fields.FindField('ID') <> nil) then
        FieldbyName('ID').AsInteger := GereMax_Id(DataSet) + 1
    else
    if (Fields.Count = 0) then
       FieldbyName('ID').AsInteger := GereMax_Id(DataSet) + 1;

end;
end;





function Ache_Emissor(tcampo:string):string;
var
BMark : TBookMark;
tindexName : string;
tativo : boolean;
begin
result := '';
  if trim(tcampo) = '' then exit;
  try
     with dmtrab.tblPLacon do
     begin
       tativo := Active;
       if Active = false then Active := true;
       BMark := GetBookmark;
       tindexname := IndexName;
       IndexName := 'IPLA2';
       IndexDefs.Update;
       setkey;
       fieldbyName('DESC2').asString := tcampo;
       if gotokey then
          result := fieldbyName('NUMCONTA').asString;
       if tativo then
       begin
         IndexName := tindexName;
         IndexDefs.Update;
         GotoBookmark(BMark);
         FreeBookmark(BMark);
       end
       else
         active := false;
     end;
  except
     on  EDBEngineError do EDBEngineError.CreateFmt('Erro db',[]);
  end;

end;

function Ache_Desc2(tcampo:string):string;
var
BMark : TBookMark;
tindexName : string;
tativo : boolean;
begin
result := '';
  try
     with dmtrab.tblPLacon do
     begin
       tativo := Active;
       if Active = false then Active := true;
       BMark := GetBookmark;
       tindexname := IndexName;
       IndexName := 'IPLA1';
       IndexDefs.Update;
       setkey;
       fieldbyName('NUMCONTA').asString := tcampo;
       if gotokey and (not eof) then
          result := fieldbyName('DESC2').asString;
       if tativo then
       begin
         IndexName := tindexName;
         IndexDefs.Update;
         GotoBookmark(BMark);
         FreeBookmark(BMark);
       end
       else
         active := false;
     end;
  except
     on  EDBEngineError do EDBEngineError.CreateFmt('Erro db',[]);
  end;

end;
function Ache_Descricao(tcampo:string):string;
var
BMark : TBookMark;
tindexName : string;
tativo : boolean;
begin
result := '';
  try
     with dmtrab.tblPLacon do
     begin
       tativo := Active;
       if Active = false then Active := true;
       BMark := GetBookmark;
       tindexname := IndexName;
       IndexName := 'IPLA1';
       IndexDefs.Update;
       setkey;
       fieldbyName('NUMCONTA').asString := tcampo;
       if gotokey then
          result := fieldbyName('DESCRICAO').asString;
       if tativo then
       begin
         IndexName := tindexName;
         IndexDefs.Update;
         GotoBookmark(BMark);
         FreeBookmark(BMark);
       end
       else
         active := false;
     end;
  except
     on  EDBEngineError do EDBEngineError.CreateFmt('Erro db',[]);
  end;

end;

function NomeDoBanco(tcampo:string):string;
var
BMark : TBookMark;
tindexName : string;
tativo : boolean;
begin
result := '';
  try
     with dmtrab.tblBancos do
     begin
       tativo := Active;
       if Active = false then Active := true;
       BMark := GetBookmark;
       tindexname := IndexName;
       IndexName := 'IBan1';
       IndexDefs.Update;
       setkey;
       fieldbyName('NBanco').asString := tcampo;
       if gotokey then
          result := fieldbyName('NOME_BANCO').asString;
       if tativo then
       begin
         IndexName := tindexName;
         IndexDefs.Update;
         GotoBookmark(BMark);
         FreeBookmark(BMark);
       end
       else
         active := false;
     end;
  except
     on  EDBEngineError do EDBEngineError.CreateFmt('Erro db',[]);
  end;

end;

{function ContaDeBanco(tcampo:string):string;
var
BMark : TBookMark;
tindexName : string;
tativo : boolean;
begin

result := '';
if tcampo = '' then exit;
  try
     with dmtrab.tblBancos do
     begin
       tativo := Active;
       if Active = false then Active := true;
       BMark := GetBookmark;
       tindexname := IndexName;
       IndexName := 'IBan2';
       IndexDefs.Update;
       setkey;
       fieldbyName('COntab').asString := tcampo;
       if gotokey then
          result := fieldbyName('DESC2').asString;
       if tativo then
       begin
         IndexName := tindexName;
         IndexDefs.Update;
         GotoBookmark(BMark);
         FreeBookmark(BMark);
       end
       else
         active := false;
     end;
  except
     on  EDBEngineError do EDBEngineError.CreateFmt('Erro db',[]);
  end;

end;}






 {    dmTrab.tblBancos.Active := true;
   dmTrab.tblBancos.IndexName := 'IBan1';
   dmTrab.tblBancos.SetKey;
   dmTrab.tblBancos.FieldByName('NBANCO').Asstring := frmCheque.ContaFinanceira;
   if dmTrab.tblBancos.GotoKey then
      lbBanco.Caption := dmTrab.tblBancos.FieldByName('NOME_BANCO').Asstring;
   dmTrab.tblBancos.Active := false;}



function fTesteCondicao(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;
begin
result := true;
with Pagina_Pesq do
begin
  if variavel[linha,0] = '' then exit;
  result :=  TesteCondicao(variavel[linha,0],campo[linha],DAtaSet as TTable);
end;
end;
function SempreVerdade(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;
begin
result := true;
end;

function TesteCondicao(tsubvalor,tcampo:string;oTable:TTable):Boolean;
var
 Campos,vetSub : TStrings;
 ind ,i: integer;
 tcompare : string;
begin
 if tcampo = 'CTAFIN' then
 begin
    result := TesteFinCondicao(tsubvalor,'DEBITO/CREDITO',oTable);
    exit;
 end;
 result := false;
 Campos := TStringList.Create;
 vetSub := TStringList.Create;

 ind := pos('/',tcampo);
 while (ind <> 0) do
 begin
    Campos.add(copy(tcampo,1,(ind-1)) );
    delete(tcampo,1,ind);
    ind := pos('/',tcampo);
 end;
 if tcampo <> '' then
    Campos.add(tcampo);

 ind := pos('/',tsubvalor);
 while (ind <> 0) do
 begin
    VetSub.add(copy(tsubvalor,1,(ind-1)) );
    delete(tsubvalor,1,ind);
    ind := pos('/',tsubvalor);
 end;
 if tsubvalor <> '' then
    VetSub.add(tsubvalor);

 for i := 0 to  (Campos.Count - 1) do
 begin
   for ind := 0 to (vetSub.Count - 1) do
   begin
      if copy(VetSub[ind],1,3) = '(-)' then
      begin
        tcompare := VetSub[ind];
        delete(tcompare,1,3);
        if pos(tcompare,otable.FieldbyName(Campos[i]).asString) <> 0 then
        begin
           result := false;
           vetSub.Free;
           Campos.Free;
           exit;
        end
        else
        begin
          result := true;
          //break;
        end;
      end
      else
      if pos(VetSub[ind],otable.FieldbyName(Campos[i]).asString) <> 0 then
      begin
         result := true;
         break;
      end;
   end;
   if result = true then break;
 end;
vetSub.Free;
Campos.Free;
end;

function TesteFinCondicao(tsubvalor,tcampo:string;oTable:TTable):Boolean;
var
 Campos,vetSub : TStrings;
 ind ,i: integer;
begin
 result := false;
 Campos := TStringList.Create;
 vetSub := TStringList.Create;

 ind := pos('/',tcampo);
 while (ind <> 0) do
 begin
    Campos.add(copy(tcampo,1,(ind-1)) );
    delete(tcampo,1,ind);
    ind := pos('/',tcampo);
 end;
 if tcampo <> '' then
    Campos.add(tcampo);

 ind := pos('/',tsubvalor);
 while (ind <> 0) do
 begin
    VetSub.add(copy(tsubvalor,1,(ind-1)) );
    delete(tsubvalor,1,ind);
    ind := pos('/',tsubvalor);
 end;
 if tsubvalor <> '' then
    VetSub.add(tsubvalor);

 for i := 0 to  (Campos.Count - 1) do
 begin
   for ind := 0 to (vetSub.Count - 1) do
   begin
     if (VetSub[ind] =  copy(otable.FieldbyName(Campos[i]).asString,1,2)) then
     begin
        result := true;
        break;
     end;

   end;
   if result = true then break;
 end;
vetSub.Free;
Campos.Free;
end;

function TesteIgualdade(tsubvalor,tcampo:string;oTable:TTable):Boolean;
var
 Campos,vetSub : TStrings;
 ind ,i: integer;
begin
 result := false;
 Campos := TStringList.Create;
 vetSub := TStringList.Create;

 ind := pos('/',tcampo);
 while (ind <> 0) do
 begin
    Campos.add(copy(tcampo,1,(ind-1)) );
    delete(tcampo,1,ind);
    ind := pos('/',tcampo);
 end;
 if tcampo <> '' then
    Campos.add(tcampo);

 ind := pos('/',tsubvalor);
 while (ind <> 0) do
 begin
    VetSub.add(copy(tsubvalor,1,(ind-1)) );
    delete(tsubvalor,1,ind);
    ind := pos('/',tsubvalor);
 end;
 if tsubvalor <> '' then
    VetSub.add(tsubvalor);

    { TODO :
Para evitar que a pesquisa quando é igualdade deixe de ser feita porque os espacos em branco a esquerda nao sao suficiente seria interessante
ajustar automaticamente ao tamanho do campo }

 for i := 0 to  (Campos.Count - 1) do
 begin
   for ind := 0 to (vetSub.Count - 1) do
   begin
      if (VetSub[ind] = otable.FieldbyName(Campos[i]).asString)  then
      begin
         result := true;
         break;
      end;
   end;
   if result = true then break;
 end;
vetSub.Free;
Campos.Free;
end;

function TesteIgualdade(tsubvalor,tcampo:string;oTable:TQuery):Boolean;
var
 Campos,vetSub : TStrings;
 ind ,i: integer;
begin
 result := false;
 Campos := TStringList.Create;
 vetSub := TStringList.Create;

 ind := pos('/',tcampo);
 while (ind <> 0) do
 begin
    Campos.add(copy(tcampo,1,(ind-1)) );
    delete(tcampo,1,ind);
    ind := pos('/',tcampo);
 end;
 if tcampo <> '' then
    Campos.add(tcampo);

 ind := pos('/',tsubvalor);
 while (ind <> 0) do
 begin
    VetSub.add(copy(tsubvalor,1,(ind-1)) );
    delete(tsubvalor,1,ind);
    ind := pos('/',tsubvalor);
 end;
 if tsubvalor <> '' then
    VetSub.add(tsubvalor);

    { TODO :
Para evitar que a pesquisa quando é igualdade deixe de ser feita porque os espacos em branco a esquerda nao sao suficiente seria interessante
ajustar automaticamente ao tamanho do campo }

 for i := 0 to  (Campos.Count - 1) do
 begin
   for ind := 0 to (vetSub.Count - 1) do
   begin
      if (VetSub[ind] = otable.FieldbyName(Campos[i]).asString)  then
      begin
         result := true;
         break;
      end;
   end;
   if result = true then break;
 end;
vetSub.Free;
Campos.Free;
end;

function TesteIgualdade(tsubvalor,tcampo:string;oTable:TDataSet):Boolean;
var
 Campos,vetSub : TStrings;
 ind ,i: integer;
begin
 result := false;
 Campos := TStringList.Create;
 vetSub := TStringList.Create;

 ind := pos('/',tcampo);
 while (ind <> 0) do
 begin
    Campos.add(copy(tcampo,1,(ind-1)) );
    delete(tcampo,1,ind);
    ind := pos('/',tcampo);
 end;
 if tcampo <> '' then
    Campos.add(tcampo);

 ind := pos('/',tsubvalor);
 while (ind <> 0) do
 begin
    VetSub.add(copy(tsubvalor,1,(ind-1)) );
    delete(tsubvalor,1,ind);
    ind := pos('/',tsubvalor);
 end;
 if tsubvalor <> '' then
    VetSub.add(tsubvalor);

    { TODO :
Para evitar que a pesquisa quando é igualdade deixe de ser feita porque os espacos em branco a esquerda nao sao suficiente seria interessante
ajustar automaticamente ao tamanho do campo }

 for i := 0 to  (Campos.Count - 1) do
 begin
   for ind := 0 to (vetSub.Count - 1) do
   begin
      if (VetSub[ind] = otable.FieldbyName(Campos[i]).asString)  then
      begin
         result := true;
         break;
      end;
   end;
   if result = true then break;
 end;
vetSub.Free;
Campos.Free;
end;





function fPassa_Contab(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;

function NumerosValido( tconta : string):boolean;
const
  numeros : array[0..9] of char = ('0','1','2','3','4','5','6','7','8','9');
var
 i, j : integer;
begin
  result := false;
  for i := 0 to length(tconta) - 1  do
  begin
     result := false;
     for j := 0 to High(Numeros) do
     if (numeros[j] = pchar(tconta)[i]) then
     begin
        result := true;
         break;
     end;
  end;

end;





function EBanco(tconta:string;PesquiseContab : Boolean):Boolean;
var
BMark : TBookMark;
tindexName : string;
tativo : boolean;
i, tnumconta : integer;
begin

result := false;
  if length(trim(tconta)) <> 2 then exit;

  if not NumerosValido(trim(tconta)) then exit;


  try
     tnumconta := strtoint(trim(tconta));
  except
     exit;
  end;
  try
     with dmtrab.tblBancos do
     begin
       tativo := Active;
       if Active = false then Active := true;
       BMark := GetBookmark;
       tindexname := IndexName;
       IndexName := 'IBan1';
       IndexDefs.Update;
       setkey;
       fieldbyName('NBanco').asinteger := tnumconta;
       if gotokey then
       begin
          if PesquiseContab then
          begin
             if fieldbyName('CONTAB').isNull then
                result := false
             else
                result := true;
          end
           else
             result := true;
       end;
       if tativo then
       begin
         IndexName := tindexName;
         IndexDefs.Update;
         GotoBookmark(BMark);
         FreeBookmark(BMark);
       end
       else
         active := false;
     end;
  except
     on  EDBEngineError do EDBEngineError.CreateFmt('Erro db',[]);
  end;

end;

function EPlano(tconta:string):Boolean;
var
temissor : string;
begin
 result := false;
 temissor := Ache_emissor(tconta);
 if temissor = '' then exit;
 if copy(temissor,6,3) <> '000' then
    result := true;
end;

var
 classificado : boolean;
begin

result := false;
classificado := false;
with Pagina_Pesq do
begin
  if (variavel[linha,0] = '') or (variavel[linha,0] = '*') then exit;
  if Dataset.FieldbyName('TP_FIN').asBoolean = true then
  begin
     if (EBanco(Dataset.FieldbyName('CREDITO').asString,true) or (Dataset.FieldbyName('CREDITO').asString = '00'))
         and (EPlano(DataSet.FieldbyName('DEBITO').asString))  then
         classificado := true
    else
        if (EBanco(Dataset.FieldbyName('DEBITO').asString,true) or (Dataset.FieldbyName('DEBITO').asString = '00'))
           and (EPlano(DataSet.FieldbyName('CREDITO').asString))  then
         classificado := true;
  end
  else
  begin
      if (EPlano(Dataset.FieldbyName('CREDITO').asString) or Dataset.FieldbyName('CREDITO').isNull)
         and (EPlano(DataSet.FieldbyName('DEBITO').asString))  then
         classificado := true;
      if (EPlano(Dataset.FieldbyName('DEBITO').asString) or Dataset.FieldbyName('DEBITO').isNull)
         and (EPlano(DataSet.FieldbyName('CREDITO').asString))  then
         classificado := true;
  end;

   if classificado and (copy(variavel[linha,0],1,1) = 'S') then  result := true;

   if not classificado and (copy(variavel[linha,0],1,1) = 'N') then  result := true;




end;
end;

function fTesteNome(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;
begin
result := true;
with Pagina_Pesq do
begin
  if variavel[linha,0] = '' then exit;
  result :=  TesteNome(variavel[linha,0],campo[linha],DAtaSet as TTable);
end;
end;


function TesteNome(tsubvalor,tcampo:string;oTable:TTable):Boolean;
var
 Campos,vetSub : TStrings;
 ind ,i: integer;
begin
 result := false;
 Campos := TStringList.Create;
 vetSub := TStringList.Create;

 ind := pos('/',tcampo);
 while (ind <> 0) do
 begin
    Campos.add(copy(tcampo,1,(ind-1)) );
    delete(tcampo,1,ind);
    ind := pos('/',tcampo);
 end;
 if tcampo <> '' then
    Campos.add(tcampo);

 ind := pos('/',tsubvalor);
 while (ind <> 0) do
 begin
    VetSub.add(copy(tsubvalor,1,(ind-1)) );
    delete(tsubvalor,1,ind);
    ind := pos('/',tsubvalor);
 end;
 if tsubvalor <> '' then
    VetSub.add(tsubvalor);

 for i := 0 to  (Campos.Count - 1) do
 begin
   for ind := 0 to (vetSub.Count - 1) do
   begin
      if VetSub[ind] = copy(otable.FieldbyName(Campos[i]).asString,1,Length(VetSub[ind])) then
      begin
         result := true;
         break;
      end;
   end;
   if result = true then break;
 end;
vetSub.Free;
Campos.Free;
end;







function fPassa_Aprop(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;

var
 classificado : boolean;
begin
result := false;
with Pagina_Pesq do
begin
  if (variavel[linha,0] = '') or (copy(variavel[linha,0],1,1) = '*') then exit;
  if (copy(variavel[linha,0],1,1) = 'N') then
  begin
     if (Dataset.FieldbyName('OUTRO_ID').asInteger = 0) then
     begin
        result := true;
        exit;
     end;
  end;
  if (Dataset.FieldbyName('OUTRO_ID').asInteger = 0) then exit;

  result := dmfinan.Peg_CtaCentro(Dataset.FieldbyName('OUTRO_ID').asInteger);
  if result then
  begin
    if (copy(variavel[linha,0],1,1) = 'N') then
        result := false;
    exit;
  end;
  result := dmFinan.Peg_MovEst(Dataset.FieldbyName('OUTRO_ID').asInteger);
  if result then
  begin
    if (copy(variavel[linha,0],1,1) = 'N') then
        result := false;
  end;

end;

end;

{
FUNCTION Passa_Contab(S_Oficial)
   LOCAL ind_bco, tdesc2
   LOCAL   ret := .F.
   /* Verifica se Registro Lido tem Expressao Contabil */
   IF S_Oficial == "*"
      RETURN(.T.)
   ENDIF
      /* Verifica se Registro eh do tipo financeiro */
   IF (ASCAN(contas_fin[1],RTRIM(CREDITO) ) # 0) .OR. (RTRIM(CREDITO) == vazio[1])
      /* Eh um tipo financeiro de Credito */
      IF (S_Oficial <> "T") .AND. (S_Oficial <> "Z")
         IF ASCAN(Fin_Oficial[1],RTRIM(CREDITO)) # 0
            IF !EMPTY(DEBITO)
               ret := Verifique_Plano(DEBITO)
            ENDIF
         ENDIF
      ELSE
         IF !EMPTY(DEBITO)
            IF (S_Oficial == "Z") .AND.  SUBS(DEBITO,1,1) == "*"
                ret := Verifique_Plano(SUBS(DEBITO,2)+" ")
            ELSE
                ret := Verifique_Plano(DEBITO)
            ENDIF
         ENDIF
      ENDIF
   ELSEIF (ASCAN(contas_fin[1],RTRIM(DEBITO) ) # 0) .OR. (RTRIM(DEBITO) == vazio[1])
      /* Eh um tipo financeiro de Debito */
      IF S_Oficial <> "T"  .AND. (S_Oficial <> "Z")
         IF ASCAN(Fin_Oficial[1],RTRIM(DEBITO)) # 0
            IF !EMPTY(CREDITO)
               ret := Verifique_Plano(CREDITO)
            ENDIF
         ENDIF
      ELSE
         IF !EMPTY(CREDITO)
            IF (S_Oficial == "Z") .AND.  SUBS(CREDITO,1,1) == "*"
                ret := Verifique_Plano(SUBS(CREDITO,2)+" ")
            ELSE
               ret := Verifique_Plano(CREDITO)
            ENDIF
         ENDIF
         S_Oficial := "N"
      ENDIF
   ELSE

       /* Eh um tipo de vauche   */
       IF EMPTY(CREDITO)
          IF (S_Oficial == "Z") .AND.  SUBS(DEBITO,1,1) == "*"
              ret := Verifique_Plano(SUBS(DEBITO,2)+" ")
          ELSE
             ret := Verifique_Plano(DEBITO)
          ENDIF
       ELSEIF EMPTY(DEBITO)
          IF (S_Oficial == "Z") .AND.  SUBS(CREDITO,1,1) == "*"
              ret := Verifique_Plano(SUBS(CREDITO,2)+" ")
          ELSE
             ret := Verifique_Plano(CREDITO)
          ENDIF
       ELSE
          IF (S_Oficial == "Z")
              IF SUBS(CREDITO,1,1) == "*"
                 ret := Verifique_Plano(SUBS(CREDITO,2)+" ")
              ELSE
                 ret := Verifique_Plano(CREDITO)
              ENDIF
              IF ret
                 IF SUBS(DEBITO,1,1) == "*"
                    ret := Verifique_Plano(SUBS(DEBITO,2)+" ")
                 ELSE
                    ret := Verifique_Plano(DEBITO)
                 ENDIF
              ENDIF
          ELSE
             ret := Verifique_Plano(CREDITO) .AND. Verifique_Plano(DEBITO)
          ENDIF
       ENDIF
   ENDIF
   IF (S_Oficial == "T") .OR. (S_Oficial == "Z")
      S_Oficial := "N"
   ENDIF
   IF S_Oficial = "N"
      ret := !ret
   ENDIF

RETURN(ret)

 }



function Peg_Detalhe(tmov_id:integer;oTable:TTable):LongInt;
begin
result := 0;
with otable do
begin
  if not active then active := true;
  indexname := 'Imov7';
  IndexDefs.Update;
  setkey;
  fieldbyname('MOV_ID').asInteger := tmov_id;
  if gotokey then
     result := recno;
end;

end;



procedure FuncaoSoma(var Campos:TStringCampos; oTable : TTable; geral : boolean);
var
i : integer;
begin
  for i := 0 to Campos.Count - 1 do
  begin
     if Campos.Soma[i] then
     begin
        Campos.Total[i]      := Campos.Total[i] + oTable.FieldbyName(Campos.Strings[i]).asFloat;
        if geral then    Campos.TotalGeral[i] := Campos.TotalGeral[i] + oTable.FieldbyName(Campos.Strings[i]).asFloat;
     end;
  end;
end;


procedure FuncaoSub(var Campos:TStringCampos; oTable : TTable; geral : boolean);
var
i : integer;
begin
  for i := 0 to Campos.Count - 1 do
  begin
     if Campos.Soma[i] then
     begin
        Campos.Total[i] := Campos.Total[i] - oTable.FieldbyName(Campos.Strings[i]).asFloat;
        if geral then Campos.TotalGeral[i] := Campos.TotalGeral[i] - oTable.FieldbyName(Campos.Strings[i]).asFloat;
     end;
  end;
end;


procedure IndFuncaoSoma(var Campos:TStringCampos; nome_field: string; valor : double;sinal:boolean;geral:boolean );
var
i : integer;
begin
  i := Campos.Indexof(nome_field);
  if (i <> -1) and  Campos.Soma[i] then
     if sinal then
     begin
        Campos.Total[i] := Campos.Total[i] + valor;
        if geral then Campos.TotalGeral[i] := Campos.TotalGeral[i] + valor;
     end
     else
     begin
        Campos.Total[i] := Campos.Total[i] - valor;
        if geral then Campos.TotalGeral[i] := Campos.TotalGeral[i] - valor;
    end;


end;





function CompareValor(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;
var
i : integer;
tnumero : double;
begin
result := true;
with Pagina_Pesq do
begin
  if variavel[linha,0] = '' then exit;
  if variavel[linha,1] = '' then exit;
  result := false;
  tnumero := checkstrtofloat(variavel[linha,1]);
  if (copy(variavel[linha,0],1,1) = '=') and (tnumero = TTable(DataSet).FieldbyName(Campo[linha]).asFloat) then
  begin
     result := true;
     exit;
  end;
  if (copy(variavel[linha,0],1,1) = '>') and (TTable(DataSet).FieldbyName(Campo[linha]).asFloat > tnumero  ) then
  begin
     result := true;
     exit;
  end;
  if (copy(variavel[linha,0],1,1) = '<') and (TTable(DataSet).FieldbyName(Campo[linha]).asFloat < tnumero ) then
  begin
     result := true;
     exit;
  end;
end;
end;

function CompareTipoMov(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;
var
i : integer;
tnumero : integer;
begin
result := true;
with Pagina_Pesq do
begin
  if (variavel[linha,0] = '') or (trim(copy(variavel[linha,0],1,3)) = '') then exit;
  result := false;
  try
    tnumero := strtoint(trim(copy(variavel[linha,0],1,3)));
  except
    result :=false;
    exit;
  end;
  if (tnumero =  TTable(DataSet).FieldbyName(Campo[linha]).asInteger ) then
  begin
     result := true;
     exit;
  end;
end;

end;

{$ifndef Versao2}

function EstaVinculado(DataSet:TDataSet):Boolean;
begin
result := false;

with dmTRab.tblAuxFin do
begin
   if not active then  active := true;
   indexname := 'IAUXF2';
   IndexDefs.Update;
   setkey;
   fieldbyName('DETALHE').asInteger := (DataSet as TTable).fieldbyname('MOV_ID').asInteger;
   if  gotokey then exit;
   indexname := 'IAUXF1';
   IndexDefs.Update;
   setkey;
   fieldbyName('MESTRE').asInteger := (DataSet as TTable).fieldbyname('MOV_ID').asInteger;
   result := GotoKey;
end;
end;

{$else}

function EstaVinculado(DataSet:TDataSet):Boolean;
begin
result := true;
with dataset as TTable do
   if FieldbyName('Outro_ID').asInteger = 0 then result := false;

end;
{$endif}


function ReaproprieAuxFin: Boolean;
var
tnovomestre : integer;
campo : TField;
begin
with dmTRab.tblCTACentro do
begin
  if active = true then active := false;
  active := true;
  indexname := 'ICTAC1';
  indexdefs.Update;
  first;
  while not eof do
  begin
    if fieldbyname('MOV_ID').isnull then
    begin
      next;
      continue;
    end;
    tnovomestre := PegMestre_Detalhe(fieldbyname('MOV_ID').asInteger,TP_APROP);
    if tnovomestre <> 0 then
    begin
       edit;
       campo := FindField('DBCR');
       if campo <> nil then
          if dmTRab.tblAuxFin.FieldByName('TIPO').asInteger = 2 then
             campo.Value := 'C'
          else
             campo.Value := 'D';
       fieldbyname('MOV_ID').asInteger := tnovomestre;
       post;
    end;
    next;
  end;
  active := false;
end;

//dmTRab.tblMovEst.I
with dmTRab.tblMovEst do
begin
  if active = true then active := false;
  //AddIndex('IMES1','SUBS(DTOS(DATA),1,6)+COD+TIPO',[ixExpression]);
  //IndexDefs.Update;
  active := true;
  indexname := 'IMES1';
  indexdefs.Update;
  first;
  while not eof do
  begin
    if fieldbyname('MOV_ID').isnull then
    begin
      next;
      continue;
    end;
    tnovomestre := PegMestre_Detalhe(fieldbyname('MOV_ID').asInteger,TP_APROP);
    if tnovomestre <> 0 then
    begin
       edit;


       fieldbyname('MOV_ID').asInteger := tnovomestre;
       post;
    end;
    next;
  end;
  active := false;
end;

end;

function PegMestre_Detalhe(tdetalhe,ttipo:integer):Integer;
begin
result := 0;
with dmTRab.tblAuxFin do
begin
   // busca o mestre;
   if not active then  active := true;
   indexname := 'IAUXF2';
   IndexDefs.Update;
   setkey;
   fieldbyName('DETALHE').asInteger := tdetalhe; // que 'e ddo tipo pagamento
   //  só deve haver um registro-mestre associado para o detalhe
   if gotokey then
      if (fieldbyName('TIPO2').asInteger = ttipo) then
          result :=  fieldbyName('MESTRE').asInteger;

end;
end;


function TDmFinan.Peg_CtaCentro(tmestre:integer):boolean;
var
bmark : TBookMark;
tindexname : string;
begin
 With dmTrab.tblCtaCentro do
 begin
   if not active then  active := true;
   bMark := GetBookMark;
   tindexname := indexname;
   indexname := 'ICTAC4';
   IndexDefs.Update;
   setkey;
   fieldbyName('MOV_ID').asInteger := tmestre;
   result := gotokey;
   indexName := tindexName;
   GotoBookMark(bMark);
   FreeBookMark(bMark);
 end;
end;

function TDmFinan.Peg_MovEst(tmestre:integer):boolean;
var
bmark : TBookMark;
tindexname : string;
begin
 With dmTrab.tblMovEst do
 begin
   if not active then  active := true;
   bMark := GetBookMark;
   tindexname := indexname;
   indexname := 'IMES6';
   IndexDefs.Update;
   setkey;
   fieldbyName('MOV_ID').asInteger := tmestre;
   result := gotokey;
   indexName := tindexName;
   GotoBookMark(bMark);
   FreeBookMark(bMark);
 end;
end;




function TDmFinan.ReconstruirAuxFin:boolean;

{function Peg_movEst(tmestre:integer):boolean;
begin
 With dmTrab.tblMovEst do
 begin
   if not active then  active := true;
   indexname := 'IMES6';
   IndexDefs.Update;
   setkey;
   fieldbyName('MOV_ID').asInteger := tmestre;
   result := gotokey;
 end;
end;}



function Pesquise_Nf(Campo_fisc:string):TList;
var
 reg_master : TBookMark;
 objVet : TObjVet;
 temissor , tconta : string;
 objDet : tObjDet;
 totdeb, totcre : double;
 controle : TStrings;
 i, ttipo : integer;
 listamov_id : TStringList;
begin
 result := Tlist.Create;

 controle := TStringList.Create;
 ListaMov_id := TStringList.Create;
with  dmTRab.tblMovFin do
begin
   reg_Master := GetBookmark;
   tconta := '';

   while not eof  and
        ( (FieldbyName('EMISSOR').asString+FieldbyName('DOC_FISC').asString+
           FormatDateTime('yyyymm',FieldbyName('DATA_EMI').asDateTime) ) = campo_fisc) do
   begin
      if (( FieldbyName('TP_FIN').isNull or (FieldByName('TP_FIN').asBoolean = false) )
         and (fieldbyName('OUTROS').asFloat <> 0 )
         and (fieldbyName('VALOR').asFloat = fieldbyName('OUTROS').asFloat )
         and (not fieldbyName('DOC_FISC').isnull))
         or
         (
           (FieldbyName('DATA_EMI').asString > '01/10/2001') and ( FieldbyName('TP_FIN').isNull) and
            (fieldbyName('OUTROS').asFloat = 0 )  )
      then
      begin
         tconta := '';
         if FieldbyName('DEBITO').isNull and (not FieldbyName('CREDITO').isNull) then
         begin
            ttipo := 1;
            tconta := FieldbyName('CREDITO').asString;
         end
         else if (not FieldbyName('DEBITO').isNull) and FieldbyName('CREDITO').isNull then
         begin
            tconta := FieldbyName('DEBITO').asString;
            ttipo := 2;
         end
         else
         begin
           next;
           continue;
         end;
         if not (fieldbyName('emissor').isnull) then
         begin
            if ache_emissor(tconta) <> fieldbyName('emissor').asString then
            begin
              next;
              continue;
            end;
         end;
         if trim(tconta) = '' then
         begin
            next;
            continue;
         end;
         objVet := TObjVet.create;
         objVet.tipo_1 := 0;
         objvet.Mestre := FieldByName('MOV_ID').asInteger;
         ListaMov_id.Add(inttostr(objVet.mestre));
         objVet.Detalhe  := TStringList.Create;
         objvet.tipo_1 := ttipo;
         Controle.AddObject(tconta,objVet);
      end;
      next;
   end;
   if Controle.Count = 0 then exit;

   for i := 0 to controle.Count - 1 do
   begin
      objvet := TObjVet(Controle.Objects[i]);
      GotoBookmark(reg_master);
      while not eof  AND
        ( (FieldbyName('EMISSOR').asString+FieldbyName('DOC_FISC').asString+
           FormatDateTime('yyyymm',FieldbyName('DATA_EMI').asDateTime) ) = campo_fisc) do
      begin
         if FieldbyName('MOV_ID').isNull then
         begin
             next;
           continue;
         end;
         if (FieldbyName('TIPO').asString = 'P') then
             tconta := FieldbyName('DEBITO').asString
         else
            tconta := FieldbyName('CREDITO').asString;
         if trim(tconta) <> trim(Controle.Strings[i]) then
         begin
            next;
            continue;
         end;
         if FieldbyName('TP_FIN').asBoolean  then
         begin
            if (FieldbyName('TIPO').asString = 'P') and (objvet.tipo_1 = 2) then
            begin
              next;
              continue;
            end;
            if (FieldbyName('TIPO').asString = 'R') and (objvet.tipo_1 = 1) then
            begin
              next;
              continue;
            end;

            if trim(tconta) = '' then
            begin
               next;
               continue;
            end;
            if trim(tconta) <> trim(Controle.Strings[i]) then
            begin
               next;
               continue;
            end;
            objDet := TObjDet.Create;
            objDet.mov_id := FieldByName('MOV_ID').asInteger;
            objDet.data := FieldbyName('DATA').asDateTime;
            objDet.valor := FieldbyName('VALOR').asFloat;
            objDet.tipo_2 := 1;
            objDet.conta := tconta;
            objVet.Detalhe.AddObject(objDet.conta,objdet);

         end;
         next;
      end;
      GotoBookmark(reg_master);
      while not eof  AND
        ( (FieldbyName('EMISSOR').asString+FieldbyName('DOC_FISC').asString+
           FormatDateTime('yyyymm',FieldbyName('DATA_EMI').asDateTime) ) = campo_fisc) do
      begin
        if FieldbyName('TP_FIN').asBoolean then
        begin
            Next;
            continue;
         end;
         if ListaMov_Id.IndexOf(inttostr(FieldbyName('MOV_ID').asInteger)) <> -1 then
         begin
            Next;
            continue;
         end;
         if (objvet.tipo_1 = 1) and FieldbyName('DEBITO').isNull then
         begin
            Next;
            continue;
         end;
         if (objvet.tipo_1 = 2) and FieldbyName('CREDITO').isNull then
         begin
            Next;
            continue;
         end;
         if (objvet.tipo_1 = 1) and  (not FieldbyName('CREDITO').isNull) then
         begin
            Next;
            continue;
         end;
         if (objvet.tipo_1 = 2) and  (not FieldbyName('DEBITO').isNull) then
         begin
            Next;
            continue;
         end;
         objDet := TObjDet.Create;
         objDet.mov_id := FieldByName('MOV_ID').asInteger;
         objDet.data := FieldbyName('DATA').asDateTime;
         objDet.tipo_2 := 2; // aprop
         if objvet.tipo_1 = 1 then
            objVet.Detalhe.AddObject(FieldByName('DEBITO').asString,objDet)
         else
            objVet.Detalhe.AddObject(FieldByName('CREDITO').asString,objDet);
         next;
      end;
      result.Add(objvet);
    end;
END;
ListaMOv_id.Destroy;
end;

var
 tfisc : string;
 bMark, bmark2 : TBookMark;
 objVet : TObjVet;
 objDet : TObjDet;
 Lista : TList;
 i, j : integer;
 tultimo : integer;
begin
 with  dmTRab.tblAUXFIn  do
 begin
   active := false;

   with FieldDefs do begin
    Clear;
     Add( 'TIPO',ftSmallInt,0,false);
     Add( 'TIPO2',ftSmallInt,0,false);
     Add( 'MESTRE',ftInteger,0,false);
     Add( 'DETALHE',ftInteger,0,false);
     Add( 'MDATA',ftDate,0,false);
   end;


   //indexdefs.Update;

   if exists then
     DeleteTable;
   try
     CreateTable
   except
     ShowMessage('Erro ao Criar Tabela');
     exit;
   end;
    with IndexDefs do begin
    Clear;
    Add('IAUXF1','MESTRE',[]);
     Add('IAUXF2','DETALHE',[]);
   end;

   active := true;
 end;

 with  dmTRab.tblMovFin do
 begin
    if active = false then active := true;
    indexname := 'IMOV7';
    IndexDefs.Update;
    Last;
    tultimo := FieldbyName('MOV_ID').asInteger;
    indexname := 'IMOV5';
    IndexDefs.Update;
    first;
    while not eof do
    begin
       if (FieldbyName('MOV_ID').asInteger < 4)  then
       begin
         INC(tultimo,1);
         edit;
         FieldbyName('MOV_ID').asInteger := tultimo;
         post;
       end;
       next;
    end;
 end;
 with  dmTrab.TblMovFin do
 begin
    if active = false then active := true;
    indexname := 'IMOV5';
    IndexDefs.Update;
    first;
    while not eof do
    begin
      if FieldbyName('DOC_FISC').isnull then
      begin
         next;
         continue;
      end;
      if FieldbyName('MOV_ID').isnull then
      begin
         next;
         continue;
      end;
      if copy(FieldbyName('EMISSOR').asString,1,2) = 'RC' then // _TIPORECIBO
      begin
         next;
         continue;
      end;
      BMark := GetBookMark;
      tfisc := (FieldbyName('EMISSOR').asString+FieldbyName('DOC_FISC').asString+
           FormatDateTime('yyyymm',FieldbyName('DATA_EMI').asDateTime) );
      Lista := Pesquise_Nf(tfisc);

      for i :=0 to  Lista.Count - 1 do
      begin
        objVet := Lista[i];
        if objvet.Mestre <> 0 then
        begin

          with dmTRab.TblAuxFin do
          begin
             append;
             FieldbyName('MESTRE').asInteger  := objVet.Mestre;
             FieldbyName('DETALHE').asInteger := 0;
             FieldbyName('TIPO').asInteger    := objVet.tipo_1;
             FieldbyName('TIPO2').asInteger   := 0;
             FieldbyName('MDATA').asDateTime   := objVet.mdata;
             post;
             for j := 0 to objvet.Detalhe.count - 1 do
             begin

                objdet := TObjDet(objvet.Detalhe.Objects[j]);
                append;
                FieldbyName('MESTRE').asInteger  := objVet.Mestre;
                FieldbyName('DETALHE').asInteger := objDet.mov_id;
                FieldbyName('TIPO').asInteger    := objVet.tipo_1;
                FieldbyName('TIPO2').asInteger   := objDet.tipo_2;
                FieldbyName('MDATA').asDateTime   := objDet.data;
                post;
             end;
          end;

        end;
      end;
      if bMark = GetBookMark then
         next;
    end;
 end;

end;

Function TDMFinan.NovasTabelas:Boolean;

function PegAux_MestreDetalhe(tdetalhe,ttipo:Integer; DataSet : TDataset):Integer;
begin
result := 0;
with DataSet as TTable do
begin
   // busca o mestre;
   if not active then  active := true;
   indexname := 'ITEMPO2';
   IndexDefs.Update;
   setkey;
   fieldbyName('DETALHE').asInteger := tdetalhe; // que 'e ddo tipo pagamento
   //  só deve haver um registro-mestre associado para o detalhe
   if gotokey then
      if (fieldbyName('TIPO2').asInteger = ttipo) then
          result :=  fieldbyName('MESTRE').asInteger;

end;
end;





function Grave_Aprop(tmestre:integer;DataSet : Tdataset):integer;
begin
  result := 0;
  with tblMov_Aprop do
  begin
     if active = false then
     begin
        indexName  := 'IAPRO7';
        active := true;
     end;
     if bof and eof then
        result := 1
     else
     begin
       Last;
       result := Fieldbyname('MOV_ID').asInteger + 1;
     end;
     append;
     FieldbyName('MOV_ID').asInteger := result;

     FieldByName('OUTRO_ID').asInteger := tmestre;

     FieldByName('DATA').asDatetime :=  DataSet.FieldByName('DATA').asDatetime;
     FieldByName('VALOR').asCurrency := DataSet.FieldByName('VALOR').asCurrency;
     FieldByName('DEBITO').asString :=  DataSet.FieldByName('DEBITO').asString;
     FieldByName('CREDITO').asString := DataSet.FieldByName('CREDITO').asString;
     FieldByName('TIPO').asString :=  DataSet.FieldByName('TIPO').asString;
     FieldByName('TP_FIN').asBoolean := false;

     FieldByName('DOC').asString := DataSet.FieldByName('DOC').asString;
     FieldByName('HIST').asString := DataSet.FieldByName('HIST').asString;
     FieldByName('TIPO_DOC').asString := DataSet.FieldByName('TIPO_DOC').asString;
     FieldByName('FORN').asString := DataSet.FieldByName('FORN').asString;
     FieldByName('VENC').asDatetime := DataSet.FieldByName('VENC').asDatetime;
     FieldByName('DOC_DUPL').asString := DataSet.FieldByName('DOC_DUPL').asString;
     FieldByName('NHIST').asString := DataSet.FieldByName('NHIST').asString;
     FieldByName('DOC_FISC').asString := DataSet.FieldByName('DOC_FISC').asString;
     FieldByName('EMISSOR').asString := DataSet.FieldByName('EMISSOR').asString;
     FieldByName('DATA_EMI').asDatetime := DataSet.FieldByName('DATA_EMI').asDatetime;
     FieldByName('OBS').asString := DataSet.FieldByName('OBS').asString;
     FieldbyName('SERIENF').asString := DataSet.FieldbyName('SERIENF').asString;
     FieldbyName('BASECALC').asFloat := Dataset.FieldbyName('BASECALC').asFloat;
     FieldbyName('ISENTO').asFloat := Dataset.FieldbyName('ISENTO').asFloat;
     FieldbyName('OUTROS').asFloat := Dataset.FieldbyName('OUTROS').asFloat;
     FieldbyName('ICMS').asFloat := Dataset.FieldbyName('ICMS').asFloat;
     FieldbyName('LIVRO').asString := Dataset.FieldbyName('LIVRO').asString;
     FieldbyName('CODIGOF').asString := Dataset.FieldbyName('CODIGOF').asString;
     post;

  end;
end;


function Grave_Fin(tmestre:integer;DataSet : Tdataset):integer;
begin
  result := 0;
  if trunc(DataSet.FieldByName('DATA').asDatetime) = strtodate('21/11/2001') then
     result := 1;

  with tblMov_Fin do
  begin
     if active = false then
     begin
        indexName  := 'IFIN7';
        active := true;
     end;
     if bof and eof then
        result := 1
     else
     begin
       Last;
       result := Fieldbyname('MOV_ID').asInteger + 1;
     end;
     append;
     FieldbyName('MOV_ID').asInteger := result;

     FieldByName('OUTRO_ID').asInteger := tmestre;

     FieldByName('DATA').asDatetime :=  DataSet.FieldByName('DATA').asDatetime;
     FieldByName('VALOR').asCurrency := DataSet.FieldByName('VALOR').asCurrency;
     FieldByName('DEBITO').asString :=  DataSet.FieldByName('DEBITO').asString;
     FieldByName('CREDITO').asString := DataSet.FieldByName('CREDITO').asString;
     FieldByName('TIPO').asString :=  DataSet.FieldByName('TIPO').asString;
     FieldByName('TP_FIN').asBoolean := DataSet.FieldByName('TP_FIN').asBoolean;

     FieldByName('TP_OK').asBoolean := true;
     if FieldByName('TIPO').asString = 'P' then
     begin
       if length(trim(DataSet.FieldByName('CREDITO').asString)) < 3 then
          if (trim(DataSet.FieldByName('CREDITO').asString) = '') or
             (trim(DataSet.FieldByName('CREDITO').asString) = '00') then
                FieldByName('TP_OK').asBoolean := false;
     end
     else
     begin
      if FieldByName('TIPO').asString = 'R' then
         if length(trim(DataSet.FieldByName('DEBITO').asString)) < 3 then
            if (trim(DataSet.FieldByName('DEBITO').asString) = '') or
                 (trim(DataSet.FieldByName('DEBITO').asString) = '00') then
                FieldByName('TP_OK').asBoolean := false;
     end;



     FieldByName('DOC').asString := DataSet.FieldByName('DOC').asString;
     FieldByName('HIST').asString := DataSet.FieldByName('HIST').asString;
     FieldByName('TIPO_DOC').asString := DataSet.FieldByName('TIPO_DOC').asString;
     FieldByName('FORN').asString := DataSet.FieldByName('FORN').asString;
     FieldByName('VENC').asDatetime := DataSet.FieldByName('VENC').asDatetime;
     FieldByName('DOC_DUPL').asString := DataSet.FieldByName('DOC_DUPL').asString;
     FieldByName('NHIST').asString := DataSet.FieldByName('NHIST').asString;
     FieldByName('DOC_FISC').asString := DataSet.FieldByName('DOC_FISC').asString;
     FieldByName('EMISSOR').asString := DataSet.FieldByName('EMISSOR').asString;
     FieldByName('DATA_EMI').asDatetime := DataSet.FieldByName('DATA_EMI').asDatetime;
     FieldByName('OBS').asString := DataSet.FieldByName('OBS').asString;
     FieldbyName('SERIENF').asString := DataSet.FieldbyName('SERIENF').asString;
     FieldbyName('BASECALC').asFloat := Dataset.FieldbyName('BASECALC').asFloat;
     FieldbyName('ISENTO').asFloat := Dataset.FieldbyName('ISENTO').asFloat;
     FieldbyName('OUTROS').asFloat := Dataset.FieldbyName('OUTROS').asFloat;
     FieldbyName('ICMS').asFloat := Dataset.FieldbyName('ICMS').asFloat;
     FieldbyName('LIVRO').asString := Dataset.FieldbyName('LIVRO').asString;
     FieldbyName('CODIGOF').asString := Dataset.FieldbyName('CODIGOF').asString;
     post;

  end;
end;



function GraveMestre(ttipo:integer;DataSet : Tdataset):integer;
begin
  result := 0;
  with tblMov_PgRc do
  begin
     if active = false then
     begin

        active := true;
     end;
     indexName  := 'IPGRC7';
     IndexDefs.Update;
     if (bof and eof )then
        result := 1
     else
     begin
       Last;
       result := Fieldbyname('MOV_ID').asInteger + 1;
     end;
     append;
     FieldbyName('MOV_ID').asInteger := result;

    // FieldByName('OUTRO_ID').asInteger :=

     FieldByName('DATA').asDatetime :=  DataSet.FieldByName('DATA').asDatetime;
     FieldByName('VALOR').asCurrency := DataSet.FieldByName('VALOR').asCurrency;
     FieldByName('DEBITO').asString :=  DataSet.FieldByName('DEBITO').asString;
     FieldByName('CREDITO').asString := DataSet.FieldByName('CREDITO').asString;
     if ttipo = 1 then
        FieldByName('TIPO').asString := 'P'
     else
     begin
       if ttipo = 2 then
          FieldByName('TIPO').asString := 'R'
       else
       begin
         if not DataSet.FieldByName('TIPO').isnull then
           FieldByName('TIPO').asString := DataSet.FieldByName('TIPO').asString
         else
         begin
           if DataSet.FieldByName('DEBITO').isNull then
              FieldByName('TIPO').asString := 'P'
           else
           if DataSet.FieldByName('CREDITO').isNull then
              FieldByName('TIPO').asString := 'R';
         end;
       end;
     end;
     FieldByName('TP_FIN').asBoolean := false;
     FieldByName('DOC').asString := DataSet.FieldByName('DOC').asString;
     FieldByName('HIST').asString := DataSet.FieldByName('HIST').asString;
     FieldByName('TIPO_DOC').asString := DataSet.FieldByName('TIPO_DOC').asString;
     FieldByName('FORN').asString := DataSet.FieldByName('FORN').asString;
     FieldByName('VENC').asDatetime := DataSet.FieldByName('VENC').asDatetime;
     FieldByName('DOC_DUPL').asString := DataSet.FieldByName('DOC_DUPL').asString;
     FieldByName('NHIST').asString := DataSet.FieldByName('NHIST').asString;
     FieldByName('DOC_FISC').asString := DataSet.FieldByName('DOC_FISC').asString;
     FieldByName('EMISSOR').asString := DataSet.FieldByName('EMISSOR').asString;
     FieldByName('DATA_EMI').asDatetime := DataSet.FieldByName('DATA_EMI').asDatetime;
     FieldByName('OBS').asString := DataSet.FieldByName('OBS').asString;
     FieldbyName('SERIENF').asString := DataSet.FieldbyName('SERIENF').asString;
     FieldbyName('BASECALC').asFloat := Dataset.FieldbyName('BASECALC').asFloat;
     FieldbyName('ISENTO').asFloat := Dataset.FieldbyName('ISENTO').asFloat;
     FieldbyName('OUTROS').asFloat := Dataset.FieldbyName('OUTROS').asFloat;
     FieldbyName('ICMS').asFloat := Dataset.FieldbyName('ICMS').asFloat;
     FieldbyName('LIVRO').asString := Dataset.FieldbyName('LIVRO').asString;
     FieldbyName('CODIGOF').asString := Dataset.FieldbyName('CODIGOF').asString;

     post;

  end;
end;

function Passagem:Boolean;
var
tmov_id : integer;
tmestre : integer;
tblAux : TTable;

oMaestro : TObjMestre;
i, tipoMaestro : integer;
vMark : TBookMark;
ListaCentro, ListaEst : TStringlist;
begin

 ListaCentro := TStringlist.create;
 ListaEst := TStringlist.create;



 tblAux := TTable.Create(self);
 with  tblAUX  do
 begin
   DataBaseName := 'DBESCRITOR';
   TABLEName := 'TEMPOAUX';
   TableType := ttFoxPro;

   active := false;

   with FieldDefs do begin
    Clear;
     Add( 'TIPO',ftSmallInt,0,false);
     Add( 'TIPO2',ftSmallInt,0,false);
     Add( 'MESTRE',ftInteger,0,false);
     Add( 'DETALHE',ftInteger,0,false);
     Add( 'MDATA',ftDate,0,false);
   end;

   with IndexDefs do begin
    Clear;
    Add('ITEMPO1','MESTRE',[]);
     Add('ITEMPO2','DETALHE',[]);
   end;

   //indexdefs.Update;

   if exists then
     DeleteTable;
   try
     CreateTable
   except
     ShowMessage('Erro ao Criar Tabela'+TableName);
     exit;
   end;
   active := true;

 end;




with dmTRab.tblMovFin do
begin
   indexname := 'IMOV7';
   active := true;
   indexdefs.update;
   first;
   tmov_id := FieldByName('MOV_ID').asInteger;
   while not eof do
   begin
       tmestre := -1;

       if VerifiqueMov_ID(FieldByName('MOV_ID').asInteger,1) then //compras //
       BEGIN
          tmestre := GraveMestre(1,dmTRab.tblMovFin)
       END
       else
         if VerifiqueMov_ID(FieldByName('MOV_ID').asInteger,2) then //venda
         begin
            tmestre := GraveMestre(2,dmTRab.tblMovFin);
         end;

       if (tmestre <> -1) and (tmestre <> 0) then
       begin
         With dmTrab.tblAUXFIN do
         begin
            if not active then  active := true;
            indexname := 'IAUXF1';
            IndexDefs.Update;
            setkey;
            fieldbyName('MESTRE').asInteger := dmTrab.tblMovFin.fieldbyName('MOV_ID').asInteger;
            gotonearest;
            while not eof and (fieldbyName('MESTRE').asInteger = dmTrab.tblMovFin.fieldbyName('MOV_ID').asInteger)do
            begin
              if (fieldbyName('DETALHE').isnull) or (fieldbyName('DETALHE').asInteger = 0) then
              begin
               next;
               continue;
              end;
              with tblAux do
              begin
                  append;
                  FieldbyName('TIPO').asInteger := dmTrab.tblAUXFIN.FieldbyName('TIPO').asinteger;
                  FieldbyName('TIPO2').asInteger := dmTrab.tblAUXFIN.FieldbyName('TIPO2').asinteger;
                  FieldbyName('DETALHE').asInteger := dmTrab.tblAUXFIN.FieldbyName('DETALHE').asinteger;
                  FieldbyName('MESTRE').asInteger := tmestre;
                  post;
              end;
              next;
            end;
         end;
         With dmTrab.tblCTACentro do
         begin
            if not active then  active := true;
            indexname := 'ICTAC4';
            IndexDefs.Update;
            setkey;
            fieldbyName('MOV_ID').asInteger := dmTrab.tblMovFin.fieldbyName('MOV_ID').asInteger;
            if gotoKey then
            begin
               oMaestro := TObjMestre.Create;
               oMaestro.mstVelho := dmTrab.tblMovFin.fieldbyName('MOV_ID').asInteger;
               oMaestro.mstNovo  := tmestre;
               //oMaestro.bMark   := GetBookMark;
               ListaCentro.AddObject(inttostr(omaestro.mstvelho),oMaestro);
            end;
         end;
         With dmTrab.tblMovEst do
         begin
            if not active then  active := true;
            indexname := 'IMES6';
            IndexDefs.Update;
            setkey;
            fieldbyName('MOV_ID').asInteger := dmTrab.tblMovFin.fieldbyName('MOV_ID').asInteger;
            if gotoKey then
            begin
               oMaestro := TObjMestre.Create;
               oMaestro.mstVelho := dmTrab.tblMovFin.fieldbyName('MOV_ID').asInteger;
               oMaestro.mstNovo  := tmestre;
            ///   oMaestro.bMark   := GetBookMark;
               ListaEst.AddObject(inttostr(omaestro.mstvelho),oMaestro);
            end;
         end;

       end
       else
       begin
         if ((PegMestre_Detalhe(FieldByName('MOV_ID').asInteger,TP_APROP) = 0) and
            (PegMestre_Detalhe(FieldByName('MOV_ID').asInteger,TP_APAGAR) = 0)) then
         begin
            if (not FieldbyName('TP_FIN').isNull) and (FieldbyName('TP_FIN').asBoolean = true  )then
            begin
                Grave_fin(0,dmTRab.tblMovfin);
            end
            else
            begin
               if (not FieldbyName('OUTROS').isNull) and
                  (FieldbyName('VALOR').asCurrency =  FieldbyName('OUTROS').asCurrency) and
                    (not FieldbyName('DOC_FISC').isnull) and
                   (  (uppercase(Copy(FieldbyName('HIST').asString,1,7)) = 'COMPRAS')
                   or ( uppercase(Copy(FieldbyName('HIST').asString,1,6)) = 'VENDAS') )
                   and           ( (FieldbyName('TIPO').asString = 'P') or (FieldbyName('TIPO').asString = 'R') ) then
                      graveMestre(0,dmTRab.tblMovfin)
               else
                  Grave_Aprop(0,dmTRab.tblMovfin);

            end;
         end;

       end;
       next;

    end;
     // verifica os detalhes
    first;
    while not eof do
    begin
       tmestre := PegAux_MestreDetalhe(FieldByName('MOV_ID').asInteger,TP_APROP,tblAux);
       if tmestre <> 0 then
       begin
         Grave_Aprop(tmestre,dmTRab.tblMovFin);
         next;
         continue;
       end;
       tmestre := PegAux_MestreDetalhe(FieldByName('MOV_ID').asInteger,TP_APAGAR,tblAux);
       if tmestre <> 0 then
          Grave_Fin(tmestre,dmTRab.tblMovFin);
       next;
    end;
 end;
 With dmTrab.tblCTACentro do
 begin
   indexname := 'ICTAC1';
   indexdefs.Update;
   active := true;
   first;
   while not eof do
   begin
     i := ListaCentro.IndexOf(inttostr(fieldbyname('MOV_ID').asInteger));
     edit;
     if i <> -1 then
        FieldbyName('MOV_ID').asInteger := TObjMestre(ListaCentro.objects[i]).mstNovo
     else
       FieldbyName('MOV_ID').asInteger := 0;
     post;
     next;
   end;
 end;
 With dmTrab.tblMovEst do
 begin
   indexname := 'IMES1';
   indexdefs.Update;
   active := true;
   first;
   while not eof do
   begin
     i := ListaEst.IndexOf(inttostr(fieldbyname('MOV_ID').asInteger));
     edit;
     if i <> -1 then
        FieldbyName('MOV_ID').asInteger := TObjMestre(ListaEst.objects[i]).mstNovo
     else
       FieldbyName('MOV_ID').asInteger := 0;
     post;
     next;
   end;
 end;

 tblAux.Destroy;
end;





var
 i, j : integer;

begin
 result := false;

with  tblMov_Fin do
begin

  DataBaseName := 'DBESCRITOR';
  TableName := 'MOV_FIN.DBF';
  TableType := ttFoxPro;
  indexname := '';
  active := false;

  if  exists then
     DELETETABLE;

  with IndexDefs do Clear;


  with FieldDefs do begin
   Clear;
     Add('DATA',ftDate,0,false);
     Add('VALOR',ftCurrency,0,false);
     Add('DEBITO',ftString,25,false);
     Add('CREDITO',ftString,25,false);
     Add('TIPO',ftString,1,false);
     Add('TP_FIN',ftBoolean,0,false);
     Add('TP_OK',ftBoolean,0,false); // passará a indicar a realizacao do evento
     Add('DOC',ftString,13,false);
     Add('HIST',ftString,40,false);
     Add('TIPO_DOC',ftString,1,false);
     Add('FORN',ftString,35,false);
     Add('VENC',ftDate,0,false);
     Add('DOC_DUPL',ftString,8,false);
     Add('NHIST',ftString,3,false);
     Add('DOC_FISC',ftString,13,false);
     Add('EMISSOR',ftString,8,false);
     Add('DATA_EMI',ftDate,0,false);
     Add('OBS',ftString,20,false);
     Add('MOV_ID',ftInteger,0,false); // chave estrangeira
     Add('OUTRO_ID',ftInteger,0,false); //chave priamria
     Add('SERIENF',ftstring,4,false);
     Add('BASECALC',ftFloat,0,false);
     Add('ISENTO',ftFloat,0,false);
     Add('OUTROS',ftFloat,0,false);
     Add('ICMS',ftFloat,0,false);
     Add('LIVRO',ftstring,2,false);
     Add('CODIGOF',ftstring,3,false);

   end;
    with IndexDefs do begin
    Clear;
     with addIndexDef do
     begin
         Name := 'IFIN1';
         Fields := 'DTOS(DATA)+DOC';
         Options := [ixExpression];
         Source := 'MOV_FIN.CDX';
     end;
    { with addIndexDef do
     begin
         Name := 'IFIN2';
         Fields := 'DEBITO+DTOS(DATA)+DOC';
         Options := [ixExpression];
          Source := 'MOV_FIN.CDX';
     end;
     with addIndexDef do
     begin
         Name := 'IFIN3';
         Fields := 'CREDITO+DTOS(DATA)+DOC';
         Options := [ixExpression];
          Source := 'MOV_FIN.CDX';
     end;
     with addIndexDef do
     begin
         Name := 'IFIN4';
         Fields := 'DOC+DTOS(DATA)';
         Options := [ixExpression];
          Source := 'MOV_FIN.CDX';
     end;

     with addIndexDef do
     begin
         Name := 'IFIN5';
         Fields := 'EMISSOR+DOC_FISC+SUBS(DTOS(DATA_EMI),1,6)';
         Options := [ixExpression];
          Source := 'MOV_FIN.CDX';
     end;}

     with addIndexDef do
     begin
         Name := 'IFIN6';
         Fields := 'OUTRO_ID';
         Options := [];
          Source := 'MOV_FIN.CDX';
     end;

     with addIndexDef do
     begin
         Name := 'IFIN7';
         Fields := 'MOV_ID';
         Options := [];
         Source := 'MOV_FIN.CDX';
     end;

   end;


  // indexfiles.Add('MOV_FIN.CDX');

   //indexdefs.Update;


   try
    CreateTable;
   except
     ShowMessage('Erro ao Criar Tabela:'+Tablename);
     exit;
   end;


   active := true;
   IndexDefs.Update;
end;


with  tblMov_PgRc do
begin

  DataBaseName := 'DBESCRITOR';
  TableName := 'MOV_PGRC';
  TableType := ttFoxPro;
  active := false;
  indexname := '';
  if exists then
    DELETETABLE;
  with IndexDefs do Clear;
  with FieldDefs do begin
   Clear;
     Add('DATA',ftDate,0,false);
     Add('VALOR',ftCurrency,0,false);
     Add('DEBITO',ftString,25,false);
     Add('CREDITO',ftString,25,false);
     Add('TIPO',ftString,1,false);
     Add('TP_FIN',ftBoolean,0,false);  // passará a indicar a realizacao do evento
     Add('DOC',ftString,13,false);
     Add('HIST',ftString,40,false);
     Add('TIPO_DOC',ftString,1,false);
     Add('FORN',ftString,35,false);
     Add('VENC',ftDate,0,false);
     Add('DOC_DUPL',ftString,8,false);
     Add('NHIST',ftString,3,false);
     Add('DOC_FISC',ftString,13,false);
     Add('EMISSOR',ftString,8,false);
     Add('DATA_EMI',ftDate,0,false);
     Add('OBS',ftString,20,false);
     Add('MOV_ID',ftInteger,0,false); // chave primaria
     Add('OUTRO_ID',ftInteger,0,false); //chave
     Add('SERIENF',ftstring,4,false);
     Add('BASECALC',ftFloat,0,false);
     Add('ISENTO',ftFloat,0,false);
     Add('OUTROS',ftFloat,0,false);
     Add('ICMS',ftFloat,0,false);
     Add('LIVRO',ftstring,2,false);
     Add('CODIGOF',ftstring,3,false);

   end;

   with IndexDefs do begin
    Clear;
     with addIndexDef do
     begin
         Name := 'IPGRC1';
         Fields := 'DTOS(DATA)+DOC';
         Options := [ixExpression];
         Source := 'MOV_PGRC.CDX';
     end;
   {  with addIndexDef do
     begin
         Name := 'IPGRC2';
         Fields := 'DEBITO+DTOS(DATA)+DOC';
         Options := [ixExpression];
          Source := 'MOV_PGRC.CDX';
     end;
     with addIndexDef do
     begin
         Name := 'IPGRC3';
         Fields := 'CREDITO+DTOS(DATA)+DOC';
         Options := [ixExpression];
          Source := 'MOV_PGRC.CDX';
     end;
     with addIndexDef do
     begin
         Name := 'IPGRC4';
         Fields := 'DOC+DTOS(DATA)';
         Options := [ixExpression];
          Source := 'MOV_PGRC.CDX';
     end;

     with addIndexDef do
     begin
         Name := 'IPGRC5';
         Fields := 'EMISSOR+DOC_FISC+SUBS(DTOS(DATA_EMI),1,6)';
         Options := [ixExpression];
          Source := 'MOV_PGRC.CDX';
     end;}

     with addIndexDef do
     begin
         Name := 'IPGRC6';
         Fields := 'OUTRO_ID';
         Options := [];
          Source := 'MOV_PGRC.CDX';
     end;

     with addIndexDef do
     begin
         Name := 'IPGRC7';
         Fields := 'MOV_ID';
         Options := [];
         Source := 'MOV_PGRC.CDX';
     end;

   end;

   //indexdefs.Update;

   if not exists then
   begin
     try
       CreateTable
     except
       ShowMessage('Erro ao Criar Tabela:'+Tablename);
       exit;
     end;
   end;


   active := true;
   IndexDefs.Update;

 end;

 with  tblMov_Aprop do
 begin
  DataBaseName := 'DBESCRITOR';
  TableName := 'MOV_APRO';
  TableType := ttFoxPro;
   indexname := '';
  active := false;
  if  exists then
     DELETETABLE;
  with IndexDefs do Clear;
  with FieldDefs do begin
   Clear;
     Add('DATA',ftDate,0,false);
     Add('VALOR',ftCurrency,0,false);
     Add('DEBITO',ftString,25,false);
     Add('CREDITO',ftString,25,false);
     Add('TIPO',ftString,1,false);
     Add('TP_FIN',ftBoolean,0,false);  // passará a indicar a realizacao do evento
     Add('DOC',ftString,13,false);
     Add('HIST',ftString,40,false);
     Add('TIPO_DOC',ftString,1,false);
     Add('FORN',ftString,35,false);
     Add('VENC',ftDate,0,false);
     Add('DOC_DUPL',ftString,8,false);
     Add('NHIST',ftString,3,false);
     Add('DOC_FISC',ftString,13,false);
     Add('EMISSOR',ftString,8,false);
     Add('DATA_EMI',ftDate,0,false);
     Add('OBS',ftString,20,false);
     Add('MOV_ID',ftInteger,0,false); // chave estrangeira
     Add('OUTRO_ID',ftInteger,0,false); //chave primaria
     Add('SERIENF',ftstring,4,false);
     Add('BASECALC',ftFloat,0,false);
     Add('ISENTO',ftFloat,0,false);
     Add('OUTROS',ftFloat,0,false);
     Add('ICMS',ftFloat,0,false);
     Add('LIVRO',ftstring,2,false);
     Add('CODIGOF',ftstring,3,false);

   end;

   with IndexDefs do begin
    Clear;
    with addIndexDef do
    begin
         Name := 'IAPRO1';
         Fields := 'DTOS(DATA)+DOC';
         Options := [ixExpression];
         Source := 'MOV_APRO.CDX';
    end;
 {   with addIndexDef do
    begin
         Name := 'IAPRO2';
         Fields := 'DEBITO+DTOS(DATA)+DOC';
         Options := [ixExpression];
          Source := 'MOV_APRO.CDX';
     end;
     with addIndexDef do
     begin
         Name := 'IAPRO3';
         Fields := 'CREDITO+DTOS(DATA)+DOC';
         Options := [ixExpression];
          Source := 'MOV_APRO.CDX';
     end;
     with addIndexDef do
     begin
         Name := 'IAPRO4';
         Fields := 'DOC+DTOS(DATA)';
         Options := [ixExpression];
          Source := 'MOV_APRO.CDX';
     end;

     with addIndexDef do
     begin
         Name := 'IAPRO5';
         Fields := 'EMISSOR+DOC_FISC+SUBS(DTOS(DATA_EMI),1,6)';
         Options := [ixExpression];
          Source := 'MOV_APRO.CDX';
     end;}

     with addIndexDef do
     begin
         Name := 'IAPRO6';
         Fields := 'OUTRO_ID';
         Options := [];
          Source := 'MOV_APRP.CDX';
     end;

     with addIndexDef do
     begin
         Name := 'IAPRO7';
         Fields := 'MOV_ID';
         Options := [];
         Source := 'MOV_APRO.CDX';
     end;

   end;

   //indexdefs.Update;


   if not exists then
   begin
     try
      CreateTable
     except
       ShowMessage('Erro ao Criar Tabela:'+Tablename);
       exit;
     end;
   end;
   active := true;
   IndexDefs.Update;


 end;
 result := true;
 //

Passagem;



 end;

function CompareModelo(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;
var
i : integer;
tnummod : string;
begin
result := true;
with Pagina_Pesq do
begin
  if (variavel[linha,0] = '')  then exit;
  result := false;
  with oEdite[linha,0] as TComboBox do
  begin
     if text = '' then exit;
     i := Items.indexof(text);

     if i <> - 1 then
        tnummod := TObjDoc(Items.Objects[i]).tdoc;

  end;

  if (tnummod =  TTable(DataSet).FieldbyName(Campo[linha]).asString) then
  begin
     result := true;
     exit;
  end;
end;
end;


end.





