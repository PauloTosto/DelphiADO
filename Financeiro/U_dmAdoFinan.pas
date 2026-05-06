unit U_dmAdoFinan;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, ComCtrls, ExtCtrls, Db, DBctrls, DBGrids, System.JSon, funcoes_obj,
  Buttons, Grids, funcoes_check, NumEdit, funcoes_prev, funcoes_aprop,
  variants, ntableAdo,
  ADODB, criteriaclass, OleDB, funcoes_uti, Datasnap.Provider,
  Datasnap.DBClient,
  Data.DBXDataSnap //, IndyPeerImpl
  , Data.DBXCommon, Data.SqlExpr, DBXJSON, IPPeerClient,
  {$ifdef NCOMPACT}
     FServidorConfigCompact,
  {$endif}

  FrmServidor,  estoque_atualiza, funcoes_Conversao,
  Datasnap.DSHTTPLayer, Class_Thread, funcoes_transf_dbf, funcoes_blocosnovos,
   Data.DbxHTTPLayer, class_rede, RequestAPI,Class_AcessoAPi, Winsock, funcoes_ClassApi;
// funcoesfiltro, funcoes,

// dbfuncoes,
type
  TdmAdoFinan = class(TDataModule)
    dsAprop: TDataSource;
    dsMestre: TDataSource;
    dsPagar: TDataSource;
    DsCentros: TDataSource;
    dsModelo: TDataSource;
    DsEst: TDataSource;
    dsFinPg: TDataSource;
    DsFinRc: TDataSource;
    // dsAssocMov: TDataSource;
    // dsAssoc: TDataSource;
    dsCredito: TDataSource;
    DsDebito: TDataSource;
    dsVendas: TDataSource;
    ADOdsMov_Pg: TADODataSet;
    ADOdsMov_Rc: TADODataSet;
    ADOdsMov_Mestre: TADODataSet;
    ADOdsMOV_Fin: TADODataSet;
    ADODsMOV_Aprop: TADODataSet;
    ADOdsMOV_Centro: TADODataSet;
    ADOdsMOV_Estoque: TADODataSet;
    ADOdsMov_Vendas: TADODataSet;
    ADOdsMOV_Estoqueid: TIntegerField;
    ADOdsMOV_Estoquedata: TDateField;
    ADOdsMOV_Estoquecod: TStringField;
    ADOdsMOV_Estoquetipo: TStringField;
    ADOdsMOV_Estoquequant: TBCDField;
    ADOdsMOV_Estoquepunit: TBCDField;
    ADOdsMOV_Estoquedeposito: TStringField;
    ADOdsMOV_Estoqueforn: TStringField;
    ADOdsMOV_Estoquesetor: TStringField;
    ADOdsMOV_Estoquegleba: TStringField;
    ADOdsMOV_Estoquequadra: TStringField;
    ADOdsMOV_Estoquevalor: TBCDField;
    ADOdsMOV_Estoquedoc: TStringField;
    ADOdsMOV_Estoquedatac: TDateField;
    ADOdsMOV_Estoquetipo2: TStringField;
    ADOdsMOV_Estoquecodser: TStringField;
    ADOdsMOV_Estoquetipo_cat: TStringField;
    ADOdsMOV_Estoqueprod: TStringField;
    ADOdsMOV_Estoquenum_mod: TStringField;
    ADOdsMOV_Estoquecentro: TStringField;
    ADOdsMOV_Estoqueobs: TStringField;
    ADOdsMOV_Estoquemov_id: TBCDField;
    ADOdsMOV_Estoquequant_pa: TBCDField;
    ADOdsMOV_Estoquequant_fr: TBCDField;
    ADOdsMOV_Estoquevlr_pa: TBCDField;
    ADOdsMOV_Estoquevlr_fr: TBCDField;
    ADOdsMOV_Estoquemuda_int: TBooleanField;
    ADOdsMOV_Estoquenumero: TBCDField;
    AdodsCentros_Cr: TADODataSet;
    adodsCentros_Db: TADODataSet;
    QrCatProd: TADODataSet;
    ADOdsMov_Mestreid: TIntegerField;
    ADOdsMov_Mestredata: TDateField;
    ADOdsMov_Mestrevalor: TBCDField;
    ADOdsMov_Mestredebito: TStringField;
    ADOdsMov_Mestrecredito: TStringField;
    ADOdsMov_Mestretipo: TStringField;
    ADOdsMov_Mestretp_fin: TBooleanField;
    ADOdsMov_Mestredoc: TStringField;
    ADOdsMov_Mestrehist: TStringField;
    ADOdsMov_Mestretipo_doc: TStringField;
    ADOdsMov_Mestreforn: TStringField;
    ADOdsMov_Mestrevenc: TDateField;
    ADOdsMov_Mestredoc_dupl: TStringField;
    ADOdsMov_Mestrenhist: TStringField;
    ADOdsMov_Mestredoc_fisc: TStringField;
    ADOdsMov_Mestreemissor: TStringField;
    ADOdsMov_Mestredata_emi: TDateField;
    ADOdsMov_Mestreobs: TStringField;
    ADOdsMov_Mestremov_id: TBCDField;
    ADOdsMov_Mestreoutro_id: TBCDField;
    ADOdsMov_Mestreserienf: TStringField;
    ADOdsMov_Mestrebasecalc: TBCDField;
    ADOdsMov_Mestreisento: TBCDField;
    ADOdsMov_Mestreoutros: TBCDField;
    ADOdsMov_Mestreicms: TBCDField;
    ADOdsMov_Mestrelivro: TStringField;
    ADOdsMov_Mestrecodigof: TStringField;
    ADOdsMov_Mestremuda_int: TBooleanField;
    ADOdsMOV_Finid: TIntegerField;
    ADOdsMOV_Findata: TDateField;
    ADOdsMOV_Finvalor: TBCDField;
    ADOdsMOV_Findebito: TStringField;
    ADOdsMOV_Fincredito: TStringField;
    ADOdsMOV_Fintipo: TStringField;
    ADOdsMOV_Fintp_fin: TBooleanField;
    ADOdsMOV_Fintp_ok: TBooleanField;
    ADOdsMOV_Findoc: TStringField;
    ADOdsMOV_Finhist: TStringField;
    ADOdsMOV_Fintipo_doc: TStringField;
    ADOdsMOV_Finforn: TStringField;
    ADOdsMOV_Finvenc: TDateField;
    ADOdsMOV_Findoc_dupl: TStringField;
    ADOdsMOV_Finnhist: TStringField;
    ADOdsMOV_Findoc_fisc: TStringField;
    ADOdsMOV_Finemissor: TStringField;
    ADOdsMOV_Findata_emi: TDateField;
    ADOdsMOV_Finobs: TStringField;
    ADOdsMOV_Finmov_id: TBCDField;
    ADOdsMOV_Finoutro_id: TBCDField;
    ADOdsMOV_Finserienf: TStringField;
    ADOdsMOV_Finbasecalc: TBCDField;
    ADOdsMOV_Finisento: TBCDField;
    ADOdsMOV_Finoutros: TBCDField;
    ADOdsMOV_Finicms: TBCDField;
    ADOdsMOV_Finlivro: TStringField;
    ADOdsMOV_Fincodigof: TStringField;
    ADOdsMOV_Finmuda_int: TBooleanField;
    ADOdsMOV_Centroid: TIntegerField;
    ADOdsMOV_Centrodata: TDateField;
    ADOdsMOV_Centrodoc: TStringField;
    ADOdsMOV_Centrosetor: TStringField;
    ADOdsMOV_Centrogleba: TStringField;
    ADOdsMOV_Centrocodser: TStringField;
    ADOdsMOV_Centroperc: TBCDField;
    ADOdsMOV_Centrovalor: TBCDField;
    ADOdsMOV_Centrotipomov: TStringField;
    ADOdsMOV_Centroquant: TBCDField;
    ADOdsMOV_Centrocodmat: TStringField;
    ADOdsMOV_Centromov_id: TBCDField;
    ADOdsMOV_Centroquadra: TStringField;
    ADOdsMOV_Centrodbcr: TStringField;
    ADOdsMOV_Centrohistorico: TStringField;
    ADOdsMOV_Centroicodser: TBCDField;
    ADOdsMOV_Centromuda_int: TBooleanField;
    ADODsMOV_Apropid: TIntegerField;
    ADODsMOV_Apropdata: TDateField;
    ADODsMOV_Apropvalor: TBCDField;
    ADODsMOV_Apropdebito: TStringField;
    ADODsMOV_Apropcredito: TStringField;
    ADODsMOV_Aproptipo: TStringField;
    ADODsMOV_Aproptp_fin: TBooleanField;
    ADODsMOV_Apropdoc: TStringField;
    ADODsMOV_Aprophist: TStringField;
    ADODsMOV_Aproptipo_doc: TStringField;
    ADODsMOV_Apropforn: TStringField;
    ADODsMOV_Apropvenc: TDateField;
    ADODsMOV_Apropdoc_dupl: TStringField;
    ADODsMOV_Apropnhist: TStringField;
    ADODsMOV_Apropdoc_fisc: TStringField;
    ADODsMOV_Apropemissor: TStringField;
    ADODsMOV_Apropdata_emi: TDateField;
    ADODsMOV_Apropobs: TStringField;
    ADODsMOV_Apropmov_id: TBCDField;
    ADODsMOV_Apropoutro_id: TBCDField;
    ADODsMOV_Apropserienf: TStringField;
    ADODsMOV_Apropbasecalc: TBCDField;
    ADODsMOV_Apropisento: TBCDField;
    ADODsMOV_Apropoutros: TBCDField;
    ADODsMOV_Apropicms: TBCDField;
    ADODsMOV_Aproplivro: TStringField;
    ADODsMOV_Apropcodigof: TStringField;
    ADODsMOV_Apropmuda_int: TBooleanField;
    ADOdsMov_Vendasid: TIntegerField;
    ADOdsMov_Vendasdata: TDateField;
    ADOdsMov_Vendassafra: TStringField;
    ADOdsMov_Vendasprod: TStringField;
    ADOdsMov_Vendascont: TStringField;
    ADOdsMov_Vendasquant: TBCDField;
    ADOdsMov_Vendasvalor: TBCDField;
    ADOdsMov_Vendaspreco: TBCDField;
    ADOdsMov_Vendasdoc: TStringField;
    ADOdsMov_Vendasfirma: TStringField;
    ADOdsMov_Vendasmov_id: TBCDField;
    ADOdsMov_Vendasoutro_id: TBCDField;
    ADOdsMov_Vendasmuda_int: TBooleanField;
    ADOdsMov_Vendasprod_tp: TBCDField;
    ADOdsMov_Vendascertif: TBCDField;
    ADOdsMov_Rcid: TIntegerField;
    ADOdsMov_Rcdata: TDateField;
    ADOdsMov_Rcvalor: TBCDField;
    ADOdsMov_Rcdebito: TStringField;
    ADOdsMov_Rccredito: TStringField;
    ADOdsMov_Rctipo: TStringField;
    ADOdsMov_Rctp_fin: TBooleanField;
    ADOdsMov_Rctp_ok: TBooleanField;
    ADOdsMov_Rcdoc: TStringField;
    ADOdsMov_Rchist: TStringField;
    ADOdsMov_Rctipo_doc: TStringField;
    ADOdsMov_Rcforn: TStringField;
    ADOdsMov_Rcvenc: TDateField;
    ADOdsMov_Rcdoc_dupl: TStringField;
    ADOdsMov_Rcnhist: TStringField;
    ADOdsMov_Rcdoc_fisc: TStringField;
    ADOdsMov_Rcemissor: TStringField;
    ADOdsMov_Rcdata_emi: TDateField;
    ADOdsMov_Rcobs: TStringField;
    ADOdsMov_Rcmov_id: TBCDField;
    ADOdsMov_Rcoutro_id: TBCDField;
    ADOdsMov_Rcserienf: TStringField;
    ADOdsMov_Rcbasecalc: TBCDField;
    ADOdsMov_Rcisento: TBCDField;
    ADOdsMov_Rcoutros: TBCDField;
    ADOdsMov_Rcicms: TBCDField;
    ADOdsMov_Rclivro: TStringField;
    ADOdsMov_Rccodigof: TStringField;
    ADOdsMov_Rcmuda_int: TBooleanField;
    ADOdsMov_Pgid: TIntegerField;
    ADOdsMov_Pgdata: TDateField;
    ADOdsMov_Pgvalor: TBCDField;
    ADOdsMov_Pgdebito: TStringField;
    ADOdsMov_Pgcredito: TStringField;
    ADOdsMov_Pgtipo: TStringField;
    ADOdsMov_Pgtp_fin: TBooleanField;
    ADOdsMov_Pgtp_ok: TBooleanField;
    ADOdsMov_Pgdoc: TStringField;
    ADOdsMov_Pghist: TStringField;
    ADOdsMov_Pgtipo_doc: TStringField;
    ADOdsMov_Pgforn: TStringField;
    ADOdsMov_Pgvenc: TDateField;
    ADOdsMov_Pgdoc_dupl: TStringField;
    ADOdsMov_Pgnhist: TStringField;
    ADOdsMov_Pgdoc_fisc: TStringField;
    ADOdsMov_Pgemissor: TStringField;
    ADOdsMov_Pgdata_emi: TDateField;
    ADOdsMov_Pgobs: TStringField;
    ADOdsMov_Pgmov_id: TBCDField;
    ADOdsMov_Pgoutro_id: TBCDField;
    ADOdsMov_Pgserienf: TStringField;
    ADOdsMov_Pgbasecalc: TBCDField;
    ADOdsMov_Pgisento: TBCDField;
    ADOdsMov_Pgoutros: TBCDField;
    ADOdsMov_Pgicms: TBCDField;
    ADOdsMov_Pglivro: TStringField;
    ADOdsMov_Pgcodigof: TStringField;
    ADOdsMov_Pgmuda_int: TBooleanField;
    adodsCentros_Dbid: TIntegerField;
    adodsCentros_Dbdata: TDateField;
    adodsCentros_Dbdoc: TStringField;
    adodsCentros_Dbsetor: TStringField;
    adodsCentros_Dbgleba: TStringField;
    adodsCentros_Dbcodser: TStringField;
    adodsCentros_Dbperc: TBCDField;
    adodsCentros_Dbvalor: TBCDField;
    adodsCentros_Dbtipomov: TStringField;
    adodsCentros_Dbquant: TBCDField;
    adodsCentros_Dbcodmat: TStringField;
    adodsCentros_Dbmov_id: TBCDField;
    adodsCentros_Dbquadra: TStringField;
    adodsCentros_Dbdbcr: TStringField;
    adodsCentros_Dbhistorico: TStringField;
    adodsCentros_Dbicodser: TBCDField;
    adodsCentros_Dbmuda_int: TBooleanField;
    AdodsCentros_Crid: TIntegerField;
    AdodsCentros_Crdata: TDateField;
    AdodsCentros_Crdoc: TStringField;
    AdodsCentros_Crsetor: TStringField;
    AdodsCentros_Crgleba: TStringField;
    AdodsCentros_Crcodser: TStringField;
    AdodsCentros_Crperc: TBCDField;
    AdodsCentros_Crvalor: TBCDField;
    AdodsCentros_Crtipomov: TStringField;
    AdodsCentros_Crquant: TBCDField;
    AdodsCentros_Crcodmat: TStringField;
    AdodsCentros_Crmov_id: TBCDField;
    AdodsCentros_Crquadra: TStringField;
    AdodsCentros_Crdbcr: TStringField;
    AdodsCentros_Crhistorico: TStringField;
    AdodsCentros_Cricodser: TBCDField;
    AdodsCentros_Crmuda_int: TBooleanField;
    SQLConnection1: TSQLConnection;
    ADOdsMOV_Centronum_mod: TStringField;
    AdodsCentros_Crnum_mod: TStringField;
    adodsCentros_Dbnum_mod: TStringField;
    procedure DataModuleCreate(Sender: TObject);
    procedure DataModuleDestroy(Sender: TObject);

  private

    function CrieTabelaSalariosBase(): boolean;

    function CrieTabelaISindical(): boolean;
    function CrieTabelaProdutoTipo(): boolean;
    function CrieTabelaCategoria(): boolean;

    function CrieTabelaControle_ENF_Insumos(): boolean;
    function CrieTabelaLink_ENF_Cadest(): boolean;

    function CrieTabela_LoteTriagem(): boolean;
    function CrieTabela_MovTriagem(): boolean;

    function CrieTabelas_NFe(): boolean;

    function CrieTabelas_NFe_Lote(): boolean;
    function CrieTabela_NFe_Vendas(): boolean;

    function CrieTabela_FrutaDlt(): boolean;

    function CrieTabela_LOTE_Vendas: boolean;

    function CrieTabelasCertificado(): boolean;
    function CrieTabelasFermenta(): boolean;

    function CrieTabelasComplementa: boolean;

     function GetIPAddress():string;
     function WUserName(): String;
 // TIREI EM MARCO 2020
   //function CrieTabelaSobras: boolean;

    { Private declarations }
  public

    inicio, fim: TDateTime;
    MestreCopia : TadoDataset;
    iniciocopia, fimcopia: TDateTime;

    RequestAPI: ClassRequestApi;

    TabelasDBF: TStrings;
    // TabelasErroDESC : TStrings;




    qrCadMat, qrFirmas: TADODataSet;
    QrServicoModelo, qrsetores: TADODataSet;

    QrDeposito: TADODataSet;

    QrBancos: TADODataSet;

    QrCLTCAD: TADODataSet;

    Usuario : string;
    UsuarioNAME : string;
    IPNAME : string;
    Privilegio : integer;

    QrUsuarios:TadoDataSet;
    QrPesqDesc2: TADODataSet;
    QrFornCli: TADODataSet;
    QrTipoMov: TADODataSet;
    QrTipoProd: TADODataSet;
    QrModelo: TADODataSet;
    QrClassMat: TADODataSet;

    QrGlebas: TADODataSet;
    QrAreas: TADODataSet;
    QrNegocio: TADODataSet;
    QrQuadras: TADODataSet;

    QrServicoOnly, qrCultura, qrVaried, qrFerias, qrFOLHAFI: TADODataSet;
    QrCodFisc: TADODataSet;
    QrLivro: TADODataSet;
    QrSEFIP: TADODataSet;
    QrCavalo: TADODataSet;
    QrPLantio: TADODataSet;

    QrPesqParceiro: TADODataSet;

    UD_MAPCLIENTE: string;
    ApiDBF: integer;

    UD_SERVER: string;
    PATH_BASICO: string;
    PATH_ESCRITOR: string;
    PATH_TRABALHO: string;
    PATH_CAMPO: string;
    PATH_CONTAB: string;
    SERVIDOR_IP: string;

    SERVIDOR_IP_NUMERO: string;


    UD_NOMEFIRMA: string;

    UD_APIMODO: boolean;

    // fiscais  (configurações fiscais default)
    cUF_pad : String;
    PATHNFE : string;
    CNPJ_pad : string;




    FrmServidor: TFrmNomeServidor;
{$ifdef NCOMPACT}
    FrmServidorCompact: TFrmServidorCompact;
 {$endif}

    oclassparceria: TClassParceria;

    ofinanthread: TFinanThread;
    oListThread: TList;
    oSqlString, ouddiretorio: TStrings;

    AtualizaQueries: TStrings;

    oDetalhe1, ODetalhe2, oDetalheCentro, oDetalheEst: TADOFiltroEspecial;

    oReceber, oPagar, oMestre: TADOFiltroEspecial;

    oCredito, oDebito: TADOFiltroEspecial;

    oVendas, oCompras: TADOFiltroEspecial;

    TipoConta: integer;
    TipoContaLocal: integer;

    oPesquisa, oPesqFin, oPesqDbCr: TPesquisa;

    NovaVersao: boolean;
    DesligueConfirma: boolean;

    function WriteLista(Lista: TStrings; tarquivo: string): boolean;
    function LeiaLista(tarquivo: string; tamlinha: integer): TStrings;

    function AtualQuery(tabela: string): integer;
    // procedure ConfigureFieldsTamanho;

    { Public declarations }
  end;

  TAtualizaQueries = class(TObject)
    tabela: string;
    str: string;
    diretorio: string;
    adodataset: TADODataSet;
    atualizado: boolean;
    constructor create;
    procedure atualize();
  end;

   TAtualizaQueriesApi = class
    class procedure atualizeTodos();
  end;



  // ffuncao_Filtro = function(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):boolean;

var
  dmAdoFinan: TdmAdoFinan;

implementation

uses adoParsept, MetodoExposto, funcoes_server,  eventos_finan
{$IFNDEF NCOMPACT}
  ,fmenu;
 {$ELSE}
   ,fmenuCompacto;
  {$ENDIF}





{$R *.dfm}

function TdmAdoFinan.AtualQuery(tabela: string): integer;
begin
  try
    result := dmAdoFinan.AtualizaQueries.IndexOf(uppercase(tabela));
    if result <> -1 then
      if TAtualizaQueries(dmAdoFinan.AtualizaQueries.Objects[result])
        .atualizado = false then
        TAtualizaQueries(dmAdoFinan.AtualizaQueries.Objects[result]).atualize();
  except
    ShowMessage(tabela + 'Erro');
  end;

end;

procedure TdmAdoFinan.DataModuleCreate(Sender: TObject);
var
  campo: TField;
  i: integer;
  Lista: TStrings;
  oAtualiza: TAtualizaQueries;
  oArray: TJsonArray;
  // conn :TadoConnection;
  companhia, usuario: string;
  orede: TQTXNetworkPath;
  odriveList: TQTXNetworkDriveList;
  fileCaminhoXML: string;
  ipAdress : string;
begin


  ApiDBF := -1;



   IPNAME := GetIPAddress();
   usuarioNAME := WUserName();
   //ShowMessage(usuario);
   //ShowMessage(ipAdress);
    // Notas Fiscais XML ( frmConfFiscal)
    cUF_pad := '29';
    PATHNFE :='X:\RECEPÇÃO\Notas Fiscais\MLSA';
    CNPJ_pad :='14512735000109';

 Lista := TStringList.Create;
 fileCaminhoXML := 'ConfigXml.txt';

if FileExists(ExtractFilePath(paramstr(0)) + fileCaminhoXML) then
    Lista := dmadofinan.LeiaLista(ExtractFilePath(paramstr(0)) + fileCaminhoXML, 0)
  else
  begin
    Lista.Add('CNPJ=' + CNPJ_pad + CHR(13) + CHR(10));
    Lista.Add('CAMINHOXML=' + PATHNFE + CHR(13) + CHR(10));
    Lista.Add('CUF=' + cUF_pad + CHR(13) + CHR(10));
    dmadofinan.WriteLista(Lista, ExtractFilePath(paramstr(0)) + fileCaminhoXML);

  end;

  for i := 0 to Lista.Count - 1 do
  begin
    if Pos('CNPJ=', Lista[i]) <> 0 then
      CNPJ_pad := Copy(Lista[i], Pos('=', Lista[i]) + 1)
    else if Pos('CAMINHOXML=', Lista[i]) <> 0 then
      PATHNFE := Copy(Lista[i], Pos('=', Lista[i]) + 1)
    else if Pos('CUF=', Lista[i]) <> 0 then
      CUF_pad := Copy(Lista[i], Pos('=', Lista[i]) + 1);


  end;

  QrUsuarios := TadoDataSet.Create(nil);

  TabelasDBF := TStringList.create;

  RequestAPI := ClassRequestApi.create;

  AtualizaQueries := TStringList.create;

  UD_APIMODO := false;

  {UD_SERVER := 'D:';
  PATH_BASICO := 'SISTEMAS\NOVO';
  SERVIDOR_IP := 'SRVDC1';

  UD_MAPCLIENTE := 'X:\SYS\NOVO';

  UD_NOMEFIRMA := 'M.Libânio Agricola S.A.';

  PegaUsuarioeCompanhia(usuario, companhia);

    FrmMenu.Caption := companhia +  FrmMenu.Caption;
   }
   ApiDBF := -1;
  {$IFDEF NCOMPACT}
    UD_SERVER := 'C:';
    PATH_BASICO := 'NOVO';
    SERVIDOR_IP := 'LOCALHOST';
     ApiDBF := 1;
     UD_MAPCLIENTE := 'X:\SYS\NOVO';

     UD_NOMEFIRMA := 'M.Libânio Agricola S.A.';

 //   PegaUsuarioeCompanhia(usuario, companhia);

    FrmMenuCompacto.Caption := companhia +  FrmMenuCompacto.Caption;

 {$ELSE}

    UD_SERVER := 'C:';
    PATH_BASICO := '\NOVO';
    SERVIDOR_IP := 'SRVDC1';

    UD_MAPCLIENTE := 'X:\SYS\NOVO';

    UD_NOMEFIRMA := 'M.Libânio Agricola S.A.';

    PegaUsuarioeCompanhia(usuario, companhia);

      FrmMenu.Caption := companhia +  FrmMenu.Caption;



  {$ENDIF}

     // '- Sistema Integrado de Informaçoes Gerenciais';
  Lista.Clear;
  if FileExists(ExtractFilePath(paramstr(0)) + 'ConfigServidor.txt') then
    Lista := LeiaLista(ExtractFilePath(paramstr(0)) + 'ConfigServidor.txt', 0)
  else
  begin
    Lista.Add('SERVIDOR_IP=' + SERVIDOR_IP + CHR(13) + CHR(10));
    Lista.Add('UD_SERVER=' + UD_SERVER + CHR(13) + CHR(10));
    Lista.Add('PATH_BASICO=' + PATH_BASICO + CHR(13) + CHR(10));
    Lista.Add('UD_MAPCLIENTE=' + UD_MAPCLIENTE + CHR(13) + CHR(10));
    Lista.Add('UD_NOMEFIRMA=' + UD_NOMEFIRMA + CHR(13) + CHR(10));
     Lista.Add('SERVIDOR_IP_NUMERO=' + SERVIDOR_IP_NUMERO + CHR(13) + CHR(10));
    WriteLista(Lista, ExtractFilePath(paramstr(0)) + 'ConfigServidor.txt');

  end;

  for i := 0 to Lista.Count - 1 do
  begin
    if Pos('UD_SERVER=', Lista[i]) <> 0 then
      UD_SERVER := Copy(Lista[i], Pos('=', Lista[i]) + 1)
    else if Pos('PATH_BASICO=', Lista[i]) <> 0 then
      PATH_BASICO := Copy(Lista[i], Pos('=', Lista[i]) + 1)
    else if Pos('SERVIDOR_IP=', Lista[i]) <> 0 then
      SERVIDOR_IP := Copy(Lista[i], Pos('=', Lista[i]) + 1)
    else if Pos('UD_MAPCLIENTE=', Lista[i]) <> 0 then
      UD_MAPCLIENTE := Copy(Lista[i], Pos('=', Lista[i]) + 1);
    if Pos('UD_NOMEFIRMA=', Lista[i]) <> 0 then
      UD_NOMEFIRMA := Copy(Lista[i], Pos('=', Lista[i]) + 1);
    if Pos('SERVIDOR_IP_NUMERO=', Lista[i]) <> 0 then
      SERVIDOR_IP_NUMERO := Copy(Lista[i], Pos('=', Lista[i]) + 1);



  end;

  if uppercase(SERVIDOR_IP) = 'LOCALHOST' then
  begin
    UD_MAPCLIENTE := UD_SERVER + '\' + PATH_BASICO;
  end;

  if SQLConnection1.Connected then
    SQLConnection1.Connected := false;

  {$IFDEF NCOMPACT}
    //LockWindowUpdate(Application.MainForm.Handle);

     Application.CreateForm(TFrmServidorCompact, FrmServidorCompact);

     if (FrmServidorCompact.ShowModal = mrCancel) then
     begin
         Application.Terminate;
         exit;
      end;
      Application.MainForm.Refresh;
     //LockWindowUpdate(0);


  {$ELSE}
  Application.CreateForm(TFrmNomeServidor, FrmServidor);
  if (FrmServidor.ShowModal = mrCancel) then
  begin
    Application.Terminate;
    // Application.Terminated := true;
    exit;

  end;
  {$ENDIF}
  if (dmAdoFinan.UD_APIMODO = false)  then
  begin

    if SQLConnection1.Connected then
      SQLConnection1.Connected := false;

    if uppercase(SERVIDOR_IP) = 'LOCALHOST' then
    begin
      UD_MAPCLIENTE := UD_SERVER + '\' + PATH_BASICO;
    end
    else
    if uppercase(SERVIDOR_IP) = 'SRVDC1' then
    begin
      i := SQLConnection1.Params.IndexOfName('HostName');
    end;

    SQLConnection1.Params[i] := 'HostName=' + SERVIDOR_IP;

    try
      SQLConnection1.SQLHourGlass := true;

      SQLConnection1.Connected := true;
      if (SQLConnection1.Connected = false) then
      begin
        if Application.MessageBox
          (PWideChar('Servidor Inexistente:' + SERVIDOR_IP),
          'Termina Aplicaçao', MB_YESNO) = IDYES then
        begin
          Application.Terminate;
          // Application.Terminated := true;
          exit;
        end;
      end;
      SQLConnection1.SQLHourGlass := false;
    except
      ShowMessage('Servidor Inexistente' + SERVIDOR_IP);
      Application.Terminate;
      exit;
    end;

  end;

  Lista := TStringList.create;

  Lista.Add('SERVIDOR_IP=' + SERVIDOR_IP + CHR(13) + CHR(10));
  Lista.Add('UD_SERVER=' + UD_SERVER + CHR(13) + CHR(10));
  Lista.Add('PATH_BASICO=' + PATH_BASICO + CHR(13) + CHR(10));
  Lista.Add('UD_MAPCLIENTE=' + UD_MAPCLIENTE + CHR(13) + CHR(10));
  Lista.Add('UD_NOMEFIRMA=' + UD_NOMEFIRMA + CHR(13) + CHR(10));
  Lista.Add('SERVIDOR_IP_NUMERO=' + SERVIDOR_IP_NUMERO + CHR(13) + CHR(10));

  WriteLista(Lista, ExtractFilePath(paramstr(0)) + 'ConfigServidor.txt');

  if (PATH_BASICO.Contains('\DADOS') = false) then
  begin
    PATH_ESCRITOR :=  '\' + PATH_BASICO + '\DADOS';
    PATH_TRABALHO :=  '\' + PATH_BASICO + '\DADOS';
    PATH_CAMPO :=  '\' + PATH_BASICO + '\DADOS';
  end;

  PATH_CONTAB := '\' + PATH_BASICO + '\CONTAB';

  { orede := TQTXNetworkPath.Create;
    orede.Connect(SERVIDOR_IP,UD_SERVER+'\'+PATH_BASICO);
    usuario := orede.getRelativePath(UD_SERVER+'\'+PATH_BASICO);

    orede.Destroy;

    odriveList :=TQTXNetworkDriveList.Create;
    odriveList.Refresh;
  }

  if (dmAdoFinan.UD_APIMODO = false) then
  begin

    try
      PegaUsuarioeCompanhia(usuario, companhia);

   {$IFNDEF NCOMPACT}
           if companhia <> '' then
          FrmMenu.Caption := companhia +
          FrmMenu.Caption + ' [' + SERVIDOR_IP +
          '\\' + UD_SERVER + '\' + PATH_BASICO + ']';
    {$ELSE}
         if companhia <> '' then
          FrmMenuCompacto.Caption := companhia +
          FrmMenuCompacto.Caption + ' [' + SERVIDOR_IP +
          '\\' + UD_SERVER + '\' + PATH_BASICO + ']';
     {$ENDIF}




      try

        TabelasDBF := ListaTabelasExistentes(PATH_TRABALHO);

        if (TabelasDBF.Count < 1) then
        begin
          ShowMessage('Faltam Tabelas de Dados// Diretorio Invalido');
          Application.Terminate;
          exit;
        end;

        // CUSPARC e PFECHA
       { if (TabelasDBF.IndexOf('PARCEIRO') = -1) or
          (TabelasDBF.IndexOf('CONTRATO') = -1) or
          (TabelasDBF.IndexOf('PRGAREA') = -1) then
        begin
          FrmMenu.ParceriaAgrcola1.Visible := false;
        end;

        if (TabelasDBF.IndexOf('CUSPARC') = -1) or
          (TabelasDBF.IndexOf('PFECHA') = -1) then
        begin
          FrmMenu.UsoInsumoseServios1.Visible := false;
          FrmMenu.ContaCorrenteParceiros1.Visible := false;
          FrmMenu.ResultadosGlebas1.Visible := false;
        end;
        }



        {

        if (TabelasDBF.IndexOf('NOVACLTFOLHA') = -1) then
        begin
          FrmMenu.atualizafolha.Visible := false;
          FrmMenu.Relatorios2.Visible := false;
          FrmMenu.EstatisticasTrabalho1.Visible := false;
          //FrmMenu.SEFIPExporta1.Visible := false;
         // FrmMenu.RAIsExporta.Visible := false;
         // FrmMenu.Salarios.Visible := false;
        end;
        if (TabelasDBF.IndexOf('FERIAS') = -1) or
          (TabelasDBF.IndexOf('NOVACLTFOLHA') = -1) then
        begin
          FrmMenu.Frias2.Visible := false;
          FrmMenu.REscisa.Visible := false;
          FrmMenu.SEFIPExporta1.Visible := false;
          //FrmMenu.RAIsExporta.Visible := false;
          //FrmMenu.FeriasPassivo.Visible := false;
        end;
        if (TabelasDBF.IndexOf('CLTDECIM') = -1) or
          (TabelasDBF.IndexOf('NOVACLTFOLHA') = -1) then
        begin
          FrmMenu.Frias2.Visible := false;
          FrmMenu.DecimoTerceiro1.Visible := false;
          FrmMenu.SEFIPExporta1.Visible := false;
         // FrmMenu.RAIsExporta.Visible := false;
        end;
        if (TabelasDBF.IndexOf('NOVACLTFOLHA') = -1) or
          (TabelasDBF.IndexOf('PRODUTO') = -1) or
          (TabelasDBF.IndexOf('CTACENTR') = -1) or
          (TabelasDBF.IndexOf('MOVEST') = -1) then
        begin
          if (TabelasDBF.IndexOf('VENDAS') = -1) then
            FrmMenu.RelEconomico20091.Visible := false;
          FrmMenu.RazoGerencial1.Visible := false;
        end;
        if (TabelasDBF.IndexOf('CLTPONTO') = -1) or
          (TabelasDBF.IndexOf('CTACENTR') = -1) or
          (TabelasDBF.IndexOf('MOVEST') = -1) then
        begin
          FrmMenu.AjusteLanamentosGerencial1.Visible := false;

        end;
        if (TabelasDBF.IndexOf('MOV_FIN') = -1) or
          (TabelasDBF.IndexOf('PLACON') = -1) or
          (TabelasDBF.IndexOf('ITENSFIS') = -1) then
        begin
          with FrmMenu do
          begin

            // limitação de Menu para a VERSAO FAZENDA
            IP_SETORES_SERVIDOR.Visible := false;
            xpServidor_Setor.Visible := false;

            Contabil1.Visible := false; // aba geral do financeiro

            Financeiro2.Visible := false;
            PagareReceber1.Visible := false;
            PlanoContas.Visible := false;
            RelaoGerencialxContbil1.Visible := false;
            NFiscaisProduo1.Visible := false;
            Contabilidade1.Visible := false;

            // da aba ferramenta
            OrdensdeVendaParceiros1.Visible := false;
            Disponibiliade1.Visible := false;
            NFParceiros1.Visible := false;
            AjusteCCParcerias1.Visible := false;
            VendasParceria1.Visible := false;
            CheckSdoVendas1.Visible := false;
            AjusteContratosProdutoxFechas1.Visible := false;
            AlteraTabelasID1.Visible := false;
            esteFiltro1.Visible := false;
          end;

        end;  }

      {$IFNDEF NCOMPACT}


       { if (TabelasDBF.IndexOf('MODAPROP') = -1) then // or
        begin
          FrmMenu.Rateio1.Visible := false;
        end;
        if (TabelasDBF.IndexOf('TRIAG_MOV') = -1) then // or
        begin
          FrmMenu.riagemCacau1.Visible := false;
        end;
        if (TabelasDBF.IndexOf('LINKCERT') = -1) then // or
        begin
          FrmMenu.riagemCacau1.Visible := false;
        end;
        if (TabelasDBF.IndexOf('FIRMA') = -1) then // or
        begin
          FrmMenu.ajustesPeso.Visible := false;
        end;
        if (TabelasDBF.IndexOf('CERTIFIC') = -1) then // or
        begin
          FrmMenu.Certificaes1.Visible := false;
        end;

        if (TabelasDBF.IndexOf('LINKCERT') = -1) then // or
        begin
          FrmMenu.ContratoseLotes1.Visible := false;
        end; }
      {$ELSE}

      {$ENDIF}

      except
        ShowMessage('Serviço Desatualizado Procure Linsmar ...no Host:' +
          SERVIDOR_IP);
        TabelasDBF := TStringList.create;
      end;

      if FileExists(UD_MAPCLIENTE + '\' + '*.CDX') then
      begin
        ShowMessage
          ('Existem Tabelas CDX que Causam Instabilidade no Banco de Dados!! Delete-as');
      end;





    finally

    end;
  end;
  DesligueConfirma := false;


  if (Privilegio = 1) then
  begin
   {$IFNDEF NCOMPACT}
     FrmMenu.Contabil1.Visible := false;
     FrmMenu.Trabalhos1.Visible := false;
     FrmMenu.Importa.Visible := false;
     FrmMenu.ExportaDados.Visible := false;
     FrmMenu.Contabilidade1.Visible := false;
     FrmMenu.ParceriaAgrcola1.Visible := false;
     FrmMenu.RelatrioGerencial1.Visible := false;
     FrmMenu.RelatorioEconomico2.Visible := false;
     FrmMenu.Acomp_Orçamento.Visible := false;
     FrmMenu.SqlServerExportaeImporta1.Visible := false;
     FrmMenu.Rateio1.Visible := false;
     FrmMenu.Rastreabilidade1.Visible := false;
     FrmMenu.Ferramentas1.Visible := false;
     FrmMenu.riagemCacau1.Visible := false;
   {$ELSE}
    { FrmMenuCompacto.Trabalhos1.Visible := false;
     FrmMenuCompacto.Importa.Visible := false;
     FrmMenu.ExportaDados.Visible := false;
     FrmMenu.ParceriaAgrcola1.Visible := false;
     FrmMenu.RelatrioGerencial1.Visible := false;
     FrmMenu.RelatorioEconomico2.Visible := false;
     FrmMenu.Ferramentas1.Visible := false;
     }
      {$ENDIF}
  end;


 {$IFNDEF NCOMPACT}
  oMestre := TADOFiltroEspecial.create(self);

  oDetalhe1 := TADOFiltroEspecial.create(self);
  ODetalhe2 := TADOFiltroEspecial.create(self);
  oDetalheCentro := TADOFiltroEspecial.create(self);
  oDetalheEst := TADOFiltroEspecial.create(self);
  oVendas := TADOFiltroEspecial.create(self);
  oCompras := TADOFiltroEspecial.create(self);

  // Financeiro
  oReceber := TADOFiltroEspecial.create(self);
  oPagar := TADOFiltroEspecial.create(self);

  // Debitos e Creditos do CtaCentro
  oCredito := TADOFiltroEspecial.create(self);
  oDebito := TADOFiltroEspecial.create(self);

  TipoConta := -1;

  dsPagar.DataSet := ADOdsMOV_Fin;
  dsAprop.DataSet := ADODsMOV_Aprop;

  dsMestre.DataSet := ADOdsMov_Mestre;

  DsCentros.DataSet := ADOdsMOV_Centro;
  DsEst.DataSet := ADOdsMOV_Estoque;
  dsVendas.DataSet := ADOdsMov_Vendas;

  dsFinPg.DataSet := ADOdsMov_Pg;
  DsFinRc.DataSet := ADOdsMov_Rc;

  DsDebito.DataSet := adodsCentros_Db;
  dsCredito.DataSet := AdodsCentros_Cr;

  with oMestre do
  begin
    oTable := ADOdsMov_Mestre;
    oTable.Name := 'MMOV_PGRC';
    dsMestre.DataSet := oTable;
    oTable.BeforePost := TFinancMethodo.tblMovFinBeforePost;
    oTable.BeforeDelete := TFinancMethodo.tblMovFinBeforeDelete;
    oTable.BeforeCancel := TFinancMethodo.tblMovFinBeforeCancel;
    oTable.AfterCancel := TFinancMethodo.tblMovFinAfterCancel;
    oTable.OnNewRecord := TFinancMethodo.tblMestreMovFinOnNewRecord;
  end;

  with oDetalhe1 do
  begin
    oTable := ADOdsMOV_Fin;
    oTable.Name := 'DMOV_FIN';

    dsPagar.DataSet := oTable;
    oTable.BeforePost := TFinancMethodo.tblMovFinBeforePost;

    oTable.BeforeDelete := TFinancMethodo.tblMovFinBeforeDelete;
    oTable.BeforeCancel := TFinancMethodo.tblMovFinBeforeCancel;
    oTable.AfterCancel := TFinancMethodo.tblMovFinAfterCancel;
    oTable.OnNewRecord := TFinancMethodo.tblDet1MovFinOnNewRecord;
  end;

  with ODetalhe2 do
  begin
    oTable := ADODsMOV_Aprop;
    oTable.Name := 'DMOV_APRO';
    // dsAprop.DataSet.Active := false;
    dsAprop.DataSet := oTable;
    oTable.BeforePost := TFinancMethodo.tblMovFinBeforePost;
    // oTable.AfterPost := tblMovFinAfterPost;
    oTable.BeforeDelete := TFinancMethodo.tblMovFinBeforeDelete;
    oTable.BeforeCancel := TFinancMethodo.tblMovFinBeforeCancel;
    oTable.AfterCancel := TFinancMethodo.tblMovFinAfterCancel;
    oTable.OnNewRecord := TFinancMethodo.tblDet2MovFinOnNewRecord;
  end;

  with oDetalheCentro do
  begin
    oTable := ADOdsMOV_Centro;
    oTable.Name := 'DCTACENTR';
    // dsCentros.DataSet.Active := false;
    DsCentros.DataSet := oTable;
    oTable.BeforeCancel := TFinancMethodo.tblMovFinBeforeCancel;
    oTable.AfterCancel := TFinancMethodo.tblMovFinAfterCancel;
    oTable.BeforePost := TFinancMethodo.tblCtaCentroBeforePost;
    oTable.BeforeDelete := TFinancMethodo.tblCtaCentroBeforeDelete;
    oTable.OnNewRecord := TFinancMethodo.tblDetCentroOnNewRecord;
  end;

  with oDetalheEst do
  begin
    oTable := ADOdsMOV_Estoque;
    oTable.Name := 'DMOVEST';
    // dsEst.DataSet.Active := false;
    DsEst.DataSet := oTable;
    oTable.BeforeCancel := TFinancMethodo.tblMovFinBeforeCancel;
    oTable.AfterCancel := TFinancMethodo.tblMovFinAfterCancel;
    oTable.BeforePost := TFinancMethodo.tblCtaCentroBeforePost;
    oTable.AfterPost := TFinancMethodo.MovestAfterPost;
    oTable.BeforeDelete := TFinancMethodo.tblCtaCentroBeforeDelete;
    oTable.OnNewRecord := TFinancMethodo.tblDetEstOnNewRecord;
  end;

  with oVendas do
  begin
    oTable := ADOdsMov_Vendas;
    oTable.Name := 'DVENDAS';
    // dsVendas.DataSet.Active := false;
    dsVendas.DataSet := oTable;
    oTable.BeforeCancel := TFinancMethodo.tblMovFinBeforeCancel;
    oTable.AfterCancel := TFinancMethodo.tblMovFinAfterCancel;
    oTable.BeforePost := TFinancMethodo.tblVendasBeforePost;
    oTable.BeforeDelete := TFinancMethodo.tblCtaCentroBeforeDelete;
    oTable.OnNewRecord := TFinancMethodo.tblVendasonNewRecord;
  end;

  // Rotinas Do Financeiro //
  with oReceber do
  begin
    oTable := ADOdsMov_Rc;
    oTable.Name := 'RMOV_FIN';
    DsFinRc.DataSet := oTable;
    oTable.BeforeCancel := TFinancMethodo.tblMovFinBeforeCancel;
    oTable.AfterCancel := TFinancMethodo.tblMovFinAfterCancel;
    oTable.BeforePost := TFinancMethodo.tblMovFinBeforePost;
    oTable.BeforeDelete := TFinancMethodo.tblMovFinBeforeDelete;
    oTable.OnNewRecord := TFinancMethodo.tblMestreMovFinOnNewRecord;
  end;

  with oPagar do
  begin
    oTable := ADOdsMov_Pg;
    oTable.Name := 'PMOV_FIN';
    dsFinPg.DataSet := oTable;
    oTable.BeforeCancel := TFinancMethodo.tblMovFinBeforeCancel;
    oTable.AfterCancel := TFinancMethodo.tblMovFinAfterCancel;
    oTable.BeforePost := TFinancMethodo.tblMovFinBeforePost;
    oTable.BeforeDelete := TFinancMethodo.tblMovFinBeforeDelete;
    oTable.OnNewRecord := TFinancMethodo.tblMestreMovFinOnNewRecord;
  end;

  with oDebito do
  begin
    oTable := adodsCentros_Db;
    oTable.Name := 'BCtaCentr'; // tabdb
    DsDebito.DataSet := oTable;
    oTable.AfterCancel := TFinancMethodo.tblMovFinAfterCancel;

    oTable.BeforePost := TFinancMethodo.tblCentroDBCRBeforePost;
    oTable.BeforeDelete := TFinancMethodo.tblCentroDBCRBeforeDelete;

    oTable.OnNewRecord := TFinancMethodo.tblMestreMovFinOnNewRecord;
  end;

  with oCredito do
  begin
    oTable := AdodsCentros_Cr;
    oTable.Name := 'RCtaCentr'; // tabcr
    dsCredito.DataSet := oTable;
    oTable.BeforeCancel := TFinancMethodo.tblMovFinBeforeCancel;
    oTable.AfterCancel := TFinancMethodo.tblMovFinAfterCancel;

    oTable.BeforePost := TFinancMethodo.tblCentroDBCRBeforePost;
    oTable.BeforeDelete := TFinancMethodo.tblCentroDBCRBeforeDelete;

    oTable.OnNewRecord := TFinancMethodo.tblMestreMovFinOnNewRecord;
  end;

  {$ELSE}
  {$ENDIF}
  // ConfigureFieldsTamanho;

  // tabelas auxiliares

  QrModelo := TADODataSet.create(self);
  QrDeposito := TADODataSet.create(self);
  QrBancos := TADODataSet.create(self);
  QrPesqDesc2 := TADODataSet.create(self);
  QrFornCli := TADODataSet.create(self);
  QrTipoMov := TADODataSet.create(self);
  QrTipoProd := TADODataSet.create(self);
  qrCadMat := TADODataSet.create(self);
  qrFirmas := TADODataSet.create(self);
  QrServicoModelo := TADODataSet.create(self);
  qrsetores := TADODataSet.create(self);
  QrGlebas := TADODataSet.create(self);
  QrNegocio := TADODataSet.create(self);
  QrQuadras := TADODataSet.create(self);
  QrClassMat := TADODataSet.create(self);
  QrServicoOnly := TADODataSet.create(self);
  qrCultura := TADODataSet.create(self);
  qrVaried := TADODataSet.create(self);
  qrFerias := TADODataSet.create(self);
  qrFOLHAFI := TADODataSet.create(self);
  QrCodFisc := TADODataSet.create(self);
  QrLivro := TADODataSet.create(self);
  QrSEFIP := TADODataSet.create(self);
  QrAreas := TADODataSet.create(self);
  QrCavalo := TADODataSet.create(self);
  QrPLantio := TADODataSet.create(self);
  QrCLTCAD := TADODataSet.create(self);

  QrPesqParceiro := TADODataSet.Create(self);


 {$IFDEF NCOMPACT}


  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'SERVICOMODELO';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str :=
    'SELECT NUM,SEQ,MODELO.COD,MODELO.DESC as Descricao,Serv.Cod as Codserv,'
    + ' SERV.DESC as DescServ,MODELO.TIPO,modelo.PROD FROM MODELO, ' +
    ' SERVIC SERV WHERE  (MODELO.COD = SERV.COD) ' +
    ' AND  ( MODELO.COD <> '''' ) order by SERV.DESC';
  oAtualiza.adodataset := QrServicoModelo;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);
  {
MODELO
   1 - NUM       : '97'
  2 - PROD      : '   '
  3 - TIPO      : ' '
  4 - COD       : '   '
  5 - SEQ       : '  '
  6 - DESC      : 'GERAL 1        '
  7 - CULT      : '   '

   }
  { 1 - COD       : '  1 '
  2 - DESC      : 'SERVICOS DIVERSOS        '
  3 - UNID      : '               '
  4 - TIPO      : ' '
  5 - INDICE    : 0.0
  6 - APAGADO   : 'S'
  7 - NINDICE   : 0.0
   }
  // qrCatProd := DevolveQuery('SELECT * FROM CATPROD',DmAdoFinan.PATH_TRABALHO,'',qrCatProd);
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'CATPROD';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM CATPROD';
  oAtualiza.adodataset := QrCatProd;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'MODELO';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str :=
    'SELECT NUM,SEQ,COD,Modelo.DESC as Descricao, TIPO,PROD FROM MODELO ' +
    'WHERE MODELO.DESC <> '''' ORDER BY DESCRICAO;';
  oAtualiza.adodataset := QrModelo;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'ARMAZEM';
  oAtualiza.diretorio :=  dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT COD, NOME_DEP FROM ARMAZEM.DBF ' +
    ' WHERE  (COD IS NOT NULL) and (NOME_DEP is not NULL) ORDER BY COD';
  oAtualiza.adodataset := QrDeposito;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);


  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'TIPOMOV';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM TIPOMOV WHERE ALLTRIM(DESCRICAO) <> '''' ';
  oAtualiza.adodataset := QrTipoMov;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'TIPOPROD';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM TIPOPROD WHERE ALLTRIM(DESCRICAO) <> '''' ';
  oAtualiza.adodataset := QrTipoProd;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  // qrCadMat := DevolveQuery('SELECT * FROM CADEST',DmAdoFinan.PATH_ESCRITOR,'',qrCadMat);
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'CADEST';
  oAtualiza.diretorio :=  dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str :=
    'SELECT id, cod, DESC as descr, forn, unid, quant, pmedio, punit, data_cad, data, valor, tp_mat FROM CADEST';
  oAtualiza.adodataset := qrCadMat;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);
  {
  1 - COD       : '  67'
  2 - DESC      : 'KLERAT GRANULADO                        '
  3 - FORN      : '                                        '
  4 - UNID      : 'PCT'
  5 - QUANT     : 10.0
  6 - PMEDIO    : 0.0
  7 - PUNIT     : 0.0
  8 - DATA_CAD  : datetime.date(1997, 3, 31)
  9 - DATA      : datetime.date(2001, 8, 20)
 10 - VALOR     : 8.0
 11 - TP_MAT    : 'RA'}
  // qrFirmas := DevolveQuery('SELECT con FROM FIRMA',DmAdoFinan.PATH_ESCRITOR,'',qrFirmas);



  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'AREAS';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM AREAS';
  oAtualiza.adodataset := QrAreas;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);


  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'CAVALO';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM CAVALO';
  oAtualiza.adodataset := QrCavalo;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'SERVIC';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT COD, DESC DESCRI,UNID, TIPO, INDICE,APAGADO,NINDICE FROM SERVIC where (alltrim(DESC) <> '''') ';
  oAtualiza.adodataset := QrServicoOnly;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);
 { - COD       : '  1 '
  2 - DESC      : 'SERVICOS DIVERSOS        '
  3 - UNID      : '               '
  4 - TIPO      : ' '
  5 - INDICE    : 0.0
  6 - APAGADO   : 'S'
  7 - NINDICE
  }

  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'SETORES';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str :=
    'SELECT COD, DESC DESCRI, NEGOCIO,INICIO,FIM,CLASS FROM SETORES where (alltrim(DESC) <> '''') and (ALLTRIM(DTOS(FIM)) = '''') order by cod';
  oAtualiza.adodataset := qrsetores;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);
  {1 - COD       : ' 6'
  2 - DESC      : 'GRUPO ITALIA LIMEIRA     '
  3 - NEGOCIO   : 1.0
  4 - INICIO    : datetime.date(1999, 12, 31)
  5 - FIM       : None
  6 - CLASS     : 1.0
   }


  // qrNegocio := DEvolveQuery('SELECT * FROM NEGOCIO',DmAdoFinan.PATH_TRABALHO,'',qrNegocio);
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'NEGOCIO';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM NEGOCIO';
  oAtualiza.adodataset := QrNegocio;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);




  // qrGlebas := DevolveQuery('SELECT * FROM GLEBAS ORDER BY SETOR,COD',
  // DmAdoFinan.PATH_TRABALHO,'',qrGlebas);

  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'GLEBAS';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT COD, DESC DESCRI, INICIO,FIM, SETOR,SETORANT,SETORPOS ,CLASS FROM GLEBAS ORDER BY SETOR,COD';
  oAtualiza.adodataset := QrGlebas;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);
  {
  1 - COD       : ' 601'
  2 - DESC      : 'GLEBA 601                '
  3 - INICIO    : datetime.date(1995, 1, 1)
  4 - FIM       : None
  5 - SETOR     : ' 6'
  6 - SETORANT  : '  '
  7 - SETORPOS  : '  '
  8 - CLASS     : 1.0

  }
  // qrQuadras := DevolveQuery('SELECT * FROM Quadras ORDER BY GLEBA,QUA',
  // DmAdoFinan.PATH_TRABALHO,'',qrQuadras);
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'QUADRAS';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT QUA, DESC DESCRI,INICIO,FIM,GLEBA,GLEBAANT,GLEBAPOS, SETOR FROM Quadras ORDER BY GLEBA,QUA';
  oAtualiza.adodataset := QrQuadras;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);
  {
   1 - QUA       : '601'
  2 - DESC      : 'BLOCO 601                '
  3 - INICIO    : datetime.date(1995, 1, 1)
  4 - FIM       : datetime.date(2000, 2, 8)
  5 - GLEBA     : ' 602'
  6 - GLEBAANT  : '    '
  7 - GLEBAPOS  : ' 606'
  8 - SETOR
  }
  // QrClassMat := DevolveQuery('SELECT * FROM ClassMat order by nome_mat',
  // DmAdoFinan.PATH_ESCRITOR,'',QrClassMat);
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'CLASSMAT';
  oAtualiza.diretorio :=  dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM ClassMat order by nome_mat';
  oAtualiza.adodataset := QrClassMat;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'CULTURA';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM CULTURA';
  oAtualiza.adodataset := qrCultura;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  {oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'VARIED';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM VARIED';
  oAtualiza.adodataset := qrVaried;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);
   }
/// COLOQUEI O ATUALIZA TODOS AQUI

  TAtualizaQueriesApi.atualizeTodos();


  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'CLTCAD';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM CLTCAD';
  oAtualiza.adodataset := QrCLTCAD;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);



  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'PLANTIO';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM PLANTIO';
  oAtualiza.adodataset := QrPLantio;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);


  // Ferias para data de aquisicao
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'FERIAS';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str :=
    'SELECT COD,DATA,AQUIS_FIM,AQUIS_INI ,GOZO_FIM,GOZO_INI,VLR,TERCVLR FROM FERIAS ORDER BY AQUIS_INI';
  oAtualiza.adodataset := qrFerias;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);


  // Ferias para data de aquisicao
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'NOVACLTFOLHA';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str :=
    'SELECT TRAB,DATA,FALTAS,PONTO FROM  NOVACLTFOLHA  as CLTFOLHA WHERE ALLTRIM(PONTO) <> ''''';
  // FALTAS <> 0';
  oAtualiza.adodataset := qrFOLHAFI;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);


  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'OBSSEFIP';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str :=
    'SELECT   obssefip.cod, obssefip.data, obssefip.tpsefip, obssefip.entsaisefi'
    +', obssefip.obs, tabsefip.tipo, '
    + ' obssefip.data_sai,obssefip.num_prev  FROM            obssefip, tabsefip '
    + ' WHERE        obssefip.tpsefip = tabsefip.cod ' +
    ' ORDER BY obssefip.cod, obssefip.data DESC, TIPO'; //, TIPO
  oAtualiza.adodataset := QrSEFIP;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);
 {  1 - COD       : '1604'
  2 - DATA      : datetime.date(2011, 12, 13)
  3 - TPSEFIP   : 'O1'
  4 - ENTSAISEFI: '  '
  5 - OBS       : 'BENEFICIO 549 465 401 6                                     '
  6 - DATA_SAI  : None
  7 - NUM_PREV  : 0
  tabsefip
  1 - COD       : 'H '
  2 - DESCRICAO : 'RESCISÃO, COM JUSTA CAUSA, POR INICIATIVA DO EMPREGADOR;                                            '
  3 - TIPO      : 'S '

  }
  // Ferias para data de aquisicao
 { oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'FERIAS';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str :=
    'SELECT COD,DATA,AQUIS_FIM,AQUIS_INI ,GOZO_FIM,GOZO_INI,VLR,TERCVLR FROM FERIAS ORDER BY AQUIS_INI';
  oAtualiza.adodataset := qrFerias;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);
  }


  {$ELSE}
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'SERVICOMODELO';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str :=
    'SELECT NUM,SEQ,MODELO.COD,MODELO.DESCRI as Descricao,Serv.Cod as Codserv,'
    + ' SERV.DESCRI as DescServ,MODELO.TIPO,modelo.PROD FROM MODELO, ' +
    ' SERVIC SERV WHERE  (MODELO.COD = SERV.COD) ' +
    ' AND  ( MODELO.COD <> '''' ) order by SERV.DESCRI';
  oAtualiza.adodataset := QrServicoModelo;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  // qrCatProd := DevolveQuery('SELECT * FROM CATPROD',DmAdoFinan.PATH_TRABALHO,'',qrCatProd);
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'CATPROD';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM CATPROD';
  oAtualiza.adodataset := QrCatProd;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'MODELO';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str :=
    'SELECT NUM,SEQ,COD,Modelo.DESCRI as Descricao, TIPO,PROD FROM MODELO ' +
    'WHERE MODELO.DESCRI <> '''' ORDER BY DESCRICAO;';
  oAtualiza.adodataset := QrModelo;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'ARMAZEM';
  oAtualiza.diretorio :=  dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT COD, NOME_DEP FROM ARMAZEM.DBF ' +
    ' WHERE  (COD IS NOT NULL) and (NOME_DEP is not NULL) ORDER BY COD';
  oAtualiza.adodataset := QrDeposito;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  // QrBancos := DevolveQuery('Select NBANCO, NOME_BANCO, DESC2  FROM Bancos',dmadofinan.PATH_ESCRITOR,'',QrBancos);
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'BANCOS';
  oAtualiza.diretorio :=  dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'Select NBANCO, NOME_BANCO, DESC2  FROM Bancos';
  oAtualiza.adodataset := QrBancos;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'PLACON';
  oAtualiza.diretorio :=  dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT DESC2, NUMCONTA,DESCRICAO FROM  Placon ' +
    'WHERE  (alltrim(DESC2) <> '''') and ' +
    ' (alltrim(DESCRICAO) <> '''') and ' + '(Numconta not LIKE ''%000'')' +
    'ORDER BY DESC2';
  oAtualiza.adodataset := QrPesqDesc2;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'FORN_CLI';
  oAtualiza.diretorio := dmAdoFinan.PATH_ESCRITOR;
  oAtualiza.str := 'SELECT *  FROM FORN_CLI ' +
    'WHERE  SUBS(NUMCONTA,1,3) = ''211'' and SUBS(NUMCONTA,6,3) <> ''000'' ';
  oAtualiza.adodataset := QrFornCli;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);


  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'TIPOMOV';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM TIPOMOV WHERE ALLTRIM(DESCRICAO) <> '''' ';
  oAtualiza.adodataset := QrTipoMov;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'TIPOPROD';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM TIPOPROD WHERE ALLTRIM(DESCRICAO) <> '''' ';
  oAtualiza.adodataset := QrTipoProd;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  // qrCadMat := DevolveQuery('SELECT * FROM CADEST',DmAdoFinan.PATH_ESCRITOR,'',qrCadMat);
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'CADEST';
  oAtualiza.diretorio := dmAdoFinan.PATH_ESCRITOR;
  oAtualiza.str :=
    'SELECT id, cod, DESCRI as descr, forn, unid, quant, pmedio, punit, data_cad, data, valor, tp_mat FROM CADEST';
  oAtualiza.adodataset := qrCadMat;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  // qrFirmas := DevolveQuery('SELECT con FROM FIRMA',DmAdoFinan.PATH_ESCRITOR,'',qrFirmas);
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'FIRMA';
  oAtualiza.diretorio := dmAdoFinan.PATH_ESCRITOR;
  oAtualiza.str := 'SELECT COD,contabil,DESCRI,CNPJ FROM FIRMA';
  oAtualiza.adodataset := qrFirmas;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);



  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'AREAS';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM AREAS';
  oAtualiza.adodataset := QrAreas;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);


  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'CAVALO';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM CAVALO';
  oAtualiza.adodataset := QrCavalo;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'SERVIC';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM SERVIC where (alltrim(DESCRI) <> '''') ';
  oAtualiza.adodataset := QrServicoOnly;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'SETORES';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str :=
    'SELECT * FROM SETORES where (alltrim(DESCRI) <> '''') and (ALLTRIM(DTOS(FIM)) = '''') order by cod';
  oAtualiza.adodataset := qrsetores;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  // qrNegocio := DEvolveQuery('SELECT * FROM NEGOCIO',DmAdoFinan.PATH_TRABALHO,'',qrNegocio);
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'NEGOCIO';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM NEGOCIO';
  oAtualiza.adodataset := QrNegocio;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);




  // qrGlebas := DevolveQuery('SELECT * FROM GLEBAS ORDER BY SETOR,COD',
  // DmAdoFinan.PATH_TRABALHO,'',qrGlebas);

  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'GLEBAS';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM GLEBAS ORDER BY SETOR,COD';
  oAtualiza.adodataset := QrGlebas;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  // qrQuadras := DevolveQuery('SELECT * FROM Quadras ORDER BY GLEBA,QUA',
  // DmAdoFinan.PATH_TRABALHO,'',qrQuadras);
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'QUADRAS';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM Quadras ORDER BY GLEBA,QUA';
  oAtualiza.adodataset := QrQuadras;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  // QrClassMat := DevolveQuery('SELECT * FROM ClassMat order by nome_mat',
  // DmAdoFinan.PATH_ESCRITOR,'',QrClassMat);
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'CLASSMAT';
  oAtualiza.diretorio := dmAdoFinan.PATH_ESCRITOR;
  oAtualiza.str := 'SELECT * FROM ClassMat order by nome_mat';
  oAtualiza.adodataset := QrClassMat;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'CULTURA';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM CULTURA';
  oAtualiza.adodataset := qrCultura;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'VARIED';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM VARIED';
  oAtualiza.adodataset := qrVaried;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

/// COLOQUEI O ATUALIZA TODOS AQUI

  TAtualizaQueriesApi.atualizeTodos();


  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'CLTCAD';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM CLTCAD';
  oAtualiza.adodataset := QrCLTCAD;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);



  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'PLANTIO';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str := 'SELECT * FROM PLANTIO';
  oAtualiza.adodataset := QrPLantio;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  // Ferias para data de aquisicao
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'FERIAS';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str :=
    'SELECT COD,DATA,AQUIS_FIM,AQUIS_INI ,GOZO_FIM,GOZO_INI,VLR,TERCVLR FROM FERIAS ORDER BY AQUIS_INI';
  oAtualiza.adodataset := qrFerias;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);


  // Ferias para data de aquisicao
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'NOVACLTFOLHA';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str :=
    'SELECT TRAB,DATA,FALTAS,PONTO FROM  NOVACLTFOLHA  as CLTFOLHA WHERE ALLTRIM(PONTO) <> ''''';
  // FALTAS <> 0';
  oAtualiza.adodataset := qrFOLHAFI;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  // QrCodFiscal
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'CODFISC';
  oAtualiza.diretorio := dmAdoFinan.PATH_ESCRITOR;
  oAtualiza.str := 'SELECT * FROM  CODFISC ';
  oAtualiza.adodataset := QrCodFisc;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'OBSSEFIP';
  oAtualiza.diretorio := dmAdoFinan.PATH_TRABALHO;
  oAtualiza.str :=
    'SELECT  obssefip.id, obssefip.cod, obssefip.data, obssefip.tpsefip, obssefip.entsaisefi, obssefip.obs, tabsefip.tipo, '
    + ' obssefip.data_sai,obssefip.num_prev  FROM            obssefip, tabsefip '
    + ' WHERE        obssefip.tpsefip = tabsefip.cod ' +
    ' ORDER BY obssefip.cod, obssefip.data DESC,TIPO';
  oAtualiza.adodataset := QrSEFIP;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);


   oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'LIVRO';
  oAtualiza.diretorio := dmAdoFinan.PATH_ESCRITOR;
  oAtualiza.str := 'SELECT * FROM LIVRO';
  oAtualiza.adodataset := QrLivro;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

   // verificar estas tabelas
  oAtualiza := TAtualizaQueries.create;
  oAtualiza.tabela := 'PESQPARC';
  oAtualiza.diretorio := dmAdoFinan.PATH_ESCRITOR;
  oAtualiza.str :=
    'SELECT prgarea.id as ID, prgarea.ncontra as NCONTRA, prgarea.cod as COD, prgarea.gleba as GLEBA, ' +
    'prgarea.qua, prgarea.prod, prgarea.plant1, prgarea.plant2, prgarea.quant1, prgarea.quant2,'
    + ' prgarea.quant3 as QUANT3, prgarea.parc as PARC, prgarea.inicio as INICIO, prgarea.fim as FIM,' +
    '     PARCEIRO.nome as NOME FROM    prgarea, PARCEIRO WHERE  prgarea.cod = PARCEIRO.cod';
  oAtualiza.adodataset := QrPesqParceiro;
  AtualizaQueries.AddObject(oAtualiza.tabela, oAtualiza);

  {$ENDIF}









  // CrieTabelaSalariosBase;

  //Verifique_Tabelas('GRATIF',DmadoFinan.PATH_TRABALHO, DmAdoFinan.UD_MAPCLIENTE+'\DADOS');



  // GRUPO de alteração de ID_LOTE
  // em 19.04.2016 no servidor
  {
    // Verifique_Tabelas('FERGERAL', dmAdoFinan.PATH_TRABALHO,
  }

{except
  ShowMessage('Ao Acessar Dados Iniciais Erro: Servidor Inexistente ' +
    SERVIDOR_IP);
  Application.Terminate;
  exit;

end;
 }
end;

procedure TdmAdoFinan.DataModuleDestroy(Sender: TObject);
begin
  if (oMestre <> nil) then
  begin
    oMestre.Destroy;
    oDetalhe1.Destroy;
    ODetalhe2.Destroy;
    oDetalheCentro.Destroy;
    oDetalheEst.Destroy;
    oVendas.Destroy;
    oPagar.Destroy;
    oReceber.Destroy;
  end;

end;

function TdmAdoFinan.WriteLista(Lista: TStrings; tarquivo: string): boolean;
var
  FileStream: TFileStream;
  Buffer: System.RawByteString;
  escritos: int64;
  i: integer;
begin

  result := true;
  // caracteres de fim de linha implicito:  #$D #$A
  FileStream := TFileStream.create(tarquivo, fmCreate); // or fmOpenWrite);
  // or fmOpenWrite); //OpenTextFileDialog1

  try

    for i := 0 to Lista.Count - 1 do
    begin
      Buffer := Lista[i];
      escritos := FileStream.Write(Pchar(Buffer)^, Length(Lista[i]));
      if (escritos <> Length(Lista[i])) then
      begin
        ShowMessage('Linha ' + inttostr(i) + ' não gravada direito');
        result := false;
      end;
    end;
  except
    result := false
  end;
  FileStream.Destroy;
end;

function TdmAdoFinan.LeiaLista(tarquivo: string; tamlinha: integer): TStrings;
var
  FileStream: TFileStream;
  Buffer: System.RawByteString;
  lidos, i: int64;
  streamleitura: TStringStream;
  geral, tcampo: string;
begin
  // caracteres de fim de linha implicito:  #$D #$A
  FileStream := TFileStream.create(tarquivo, fmOpenRead); // OpenTextFileDialog1
  SetLength(Buffer, FileStream.Size + 1);
  try
    lidos := FileStream.Read(Pchar(Buffer)^, FileStream.Size);
    streamleitura := TStringStream.create(Buffer);
    streamleitura.Seek(0, soFromBeginning);
    result := TStringList.create;
    geral := streamleitura.datastring;
    i := 1;
    while lidos >= i do
    begin
      tcampo := '';
      while ((Copy(geral, i, 1) <> CHR(13)) and (lidos >= i)) do
      begin
        tcampo := tcampo + Copy(geral, i, 1);
        i := i + 1;
      end;
      i := i + 2;
      result.Add(tcampo);
    end;
  finally
  end;
  streamleitura.Free;
  FileStream.Destroy;
end;

function TdmAdoFinan.CrieTabelaISindical: boolean;
var
  adosindical: TADODataSet;
begin
  result := false;
  if FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'IMPSIND.DBF') then

    exit;

  adosindical := TADODataSet.create(self);
  with adosindical.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;
  with adosindical.FieldDefs.AddFieldDef do
  begin
    Name := 'CODIGO';
    DataType := ftString;
    Size := 4;
  end;

  with adosindical.FieldDefs.AddFieldDef do
  begin
    Name := 'ANO';
    DataType := ftInteger;
  end;
  with adosindical.FieldDefs.AddFieldDef do
  begin
    Name := 'VALOR';
    DataType := ftBCD;
  end;
  with adosindical.FieldDefs.AddFieldDef do
  begin
    Name := 'DTA_PG';
    DataType := ftDate;
  end;
  with adosindical.FieldDefs.AddFieldDef do
  begin
    Name := 'DTA_EMI';
    DataType := ftDate;
  end;
  with adosindical.FieldDefs.AddFieldDef do
  begin
    Name := 'ORIGEM'; // desconto
    DataType := ftString;
    Size := 3;
    // FOL
    // FER
    // DEC
    // RES
    // OUT

  end;

  adosindical.CreateDataSet;
  Crie_Nova_Tabela_DBF('IMPSIND.DBF', adosindical)

end;

function TdmAdoFinan.CrieTabelaProdutoTipo(): boolean;
var
  adotipoprod: TADODataSet;
begin
  result := true;
  if FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'TIPOPROD.DBF') then
    exit;

  adotipoprod := TADODataSet.create(self);
  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;
  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'COD';
    DataType := ftInteger;
  end;

  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'PROD';
    DataType := ftString;
    Size := 3;
  end;
  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'DESCRICAO';
    DataType := ftString;
    Size := 25;

  end;
  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'CATEGORIA';
    DataType := ftInteger;
  end;
  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'GRUPO';
    DataType := ftInteger;
  end;

  adotipoprod.CreateDataSet;

  Crie_Nova_Tabela_DBF('TIPOPROD.DBF', adotipoprod);

  adotipoprod := DevolveQuery('SELECT * FROM TIPOPROD',
    dmAdoFinan.PATH_TRABALHO, '', adotipoprod);
  if adotipoprod.RecordCount > 0 then
    exit;
  adotipoprod.Insert;
  adotipoprod.FieldByName('PROD').AsString := '  1';
  adotipoprod.FieldByName('COD').AsInteger := 0;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'BULK      ';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'TIPOPROD');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('PROD').AsString := '  1';
  adotipoprod.FieldByName('COD').AsInteger := 1;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'FINO      ';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'TIPOPROD');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('PROD').AsString := '  1';
  adotipoprod.FieldByName('COD').AsInteger := 10;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'FINO/CATAR   ';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'TIPOPROD');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('PROD').AsString := '  1';
  adotipoprod.FieldByName('COD').AsInteger := 2;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'EX-FINO  ';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'TIPOPROD');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('PROD').AsString := '  1';
  adotipoprod.FieldByName('COD').AsInteger := 3;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'FINO/RESIDUO';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'TIPOPROD');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('PROD').AsString := '  1';
  adotipoprod.FieldByName('COD').AsInteger := 4;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'PÓ(FINO)';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'TIPOPROD');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('PROD').AsString := '  1';
  adotipoprod.FieldByName('COD').AsInteger := 21;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'VASSOURA';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'TIPOPROD');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('PROD').AsString := '  1';
  adotipoprod.FieldByName('COD').AsInteger := 61;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'FAPESB';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'TIPOPROD');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('PROD').AsString := '  1';
  adotipoprod.FieldByName('COD').AsInteger := 62;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'FAPESB/DESC';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'TIPOPROD');
  adotipoprod.Post;

end;

function TdmAdoFinan.CrieTabelaSalariosBase: boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  if not FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'SALGERAL.DBF') then
  begin

    adotabela := TADODataSet.create(self);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TRAB';
      DataType := ftString;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;

    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIO';
      DataType := ftDate;

    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FIM';
      DataType := ftDate;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VALOR';
      DataType := ftBCD;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'REAJUST';
      DataType := ftBCD;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FATOR';
      DataType := ftBCD;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DEMI';
      DataType := ftDate;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ADMI';
      DataType := ftDate;

    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ULTATUAL';
      DataType := ftDate;

    end;

    adotabela.CreateDataSet;

    Crie_Nova_Tabela_DBF('SALGERAL.DBF', adotabela);

    adotabela.Destroy;
  end;

end;

function TdmAdoFinan.CrieTabelasCertificado: boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  if not FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'CERTIFIC.DBF') then
  begin

    adotabela := TADODataSet.create(self);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NCERTIF';
      DataType := ftInteger;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NOME';
      DataType := ftString;
      Size := 50;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ENTIDADE';
      DataType := ftString;
      Size := 60;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIO';
      DataType := ftDate;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FIM';
      DataType := ftDate;

    end;

    adotabela.CreateDataSet;

    Crie_Nova_Tabela_DBF('CERTIFIC.DBF', adotabela);

    adotabela.Destroy;
  end;

  if not FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'LINKCERT.DBF') then
  begin
    adotabela := TADODataSet.create(self);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID_CERTIF';
      DataType := ftInteger;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftString;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIO';
      DataType := ftDate;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FIM';
      DataType := ftDate;

    end;

    adotabela.CreateDataSet;

    Crie_Nova_Tabela_DBF('LINKCERT.DBF', adotabela);
    adotabela.Destroy;

  end;

end;

function TdmAdoFinan.CrieTabelasFermenta: boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    if not FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'FERGERAL.DBF')
    then
    begin

      adotabela := TADODataSet.create(self);
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'ID';
        DataType := ftInteger;
      end;

      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'ID_LOTE';
        DataType := ftInteger;
      end;

      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'DTA_COCHO';
        DataType := ftDate;

      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'INICIO_FER';
        DataType := ftDate;

      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'FIM_FER';
        DataType := ftDate;
      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'ALT_MASS';
        DataType := ftFloat;
      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'TEM_AMB';
        DataType := ftFloat;
      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'HUMID_AMB';
        DataType := ftFloat;
      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'LOTE';
        DataType := ftString;
        Size := 3;
      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'SETOR';
        DataType := ftString;
        Size := 2;
      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'SAFRA';
        DataType := ftString;
        Size := 4;
      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'PROD';
        DataType := ftString;
        Size := 3;
      end;

      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'TRAB';
        DataType := ftString;
        Size := 4;
      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'TRAB2';
        DataType := ftString;
        Size := 4;
      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'INICIO_SEC';
        DataType := ftDate;

      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'FIM_SEC';
        DataType := ftDate;
      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'TIPO_SEC';
        DataType := ftInteger;
      end;

      adotabela.CreateDataSet;

      Crie_Nova_Tabela_DBF('FERGERAL.DBF', adotabela);

      adotabela.Destroy;
    end;
  except

  end;
  if not FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'FERDADOS.DBF') then
  begin

    adotabela := TADODataSet.create(self);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID_LOTE';
      DataType := ftInteger;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID_GERAL';
      DataType := ftInteger;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDateTime;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'HORA';
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SUPERFICIE';
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MEIO';
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FUNDO';
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MEDIA';
      DataType := ftFloat;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'EVENTO';
      DataType := ftString;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftString;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SAFRA';
      DataType := ftString;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'LOTE';
      DataType := ftString;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD';
      DataType := ftString;
      Size := 3;
    end;

    adotabela.CreateDataSet;

    Crie_Nova_Tabela_DBF('FERDADOS.DBF', adotabela);

    adotabela.Destroy;
  end;

end;

// copia de vendas
{function TdmAdoFinan.CrieTabelaSobras: boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    if not FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'SOBRAS.DBF') then
    begin

      // liga o contrato de complementação com o original
      adotabela := TADODataSet.create(self);
      adotabela := DevolveQuery('Select * from Vendas where id = null',
        dmAdoFinan.PATH_TRABALHO, '', adotabela);
      adotabela.Recordset := nil;
      adotabela.CreateDataSet;

      Crie_Nova_Tabela_DBF('SOBRAS.DBF', adotabela);

      adotabela.Destroy;
    end;
  except
    ShowMessage('Erro ao criar tabela sobras')

  end;

  try
    if not FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'SOBRA_LINK.DBF')
    then
    begin

      // liga o contrato de complementação com o original
      adotabela := TADODataSet.create(self);
      adotabela := DevolveQuery('Select * from Venda_LINK where id = null',
        dmAdoFinan.PATH_TRABALHO, '', adotabela);
      adotabela.Recordset := nil;
      adotabela.CreateDataSet;

      Crie_Nova_Tabela_DBF('SOBRA_LINK.DBF', adotabela);

      adotabela.Destroy;
    end;
  except
    ShowMessage('Erro ao criar tabela sobra_link')

  end;
  try
    if not FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'SOBRACALC.DBF')
    then
    begin

      // liga o contrato de complementação com o original
      adotabela := TADODataSet.create(self);
      adotabela := DevolveQuery('Select * from VendaCALC where id = null',
        dmAdoFinan.PATH_TRABALHO, '', adotabela);
      adotabela.Recordset := nil;
      adotabela.CreateDataSet;

      Crie_Nova_Tabela_DBF('SOBRACALC.DBF', adotabela);

      adotabela.Destroy;
    end;
  except
    ShowMessage('Erro ao criar tabela sobraCALC')

  end;

end;
 }
//






function TdmAdoFinan.CrieTabelasComplementa: boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    if not FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'VENDA_LINK.DBF')
    then
    begin
      // liga o contrato de complementação com o original
      adotabela := TADODataSet.create(self);
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'ID';
        DataType := ftInteger;
      end;
      // data da alteração
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'DATA_LINK';
        DataType := ftDate;
      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'SITUACAO';
        DataType := ftInteger;
      end;

      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'ID_CMP';
        DataType := ftInteger;
      end;

      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'DATA_CMP';
        DataType := ftDate;

      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'SAFRA_CMP';
        DataType := ftString;
        Size := 4;
      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'PROD_CMP';
        DataType := ftString;
        Size := 3;
      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'CONT_CMP';
        DataType := ftString;
        Size := 4;
      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'FIRMA_CMP';
        DataType := ftString;
        Size := 8;
      end;

      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'PROD_TP';
        DataType := ftInteger;
      end;

      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'CERTIF';
        DataType := ftInteger;
      end;

      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'ID_ORG';
        DataType := ftInteger;
      end;

      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'DATA_ORG';
        DataType := ftDate;

      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'SAFRA_ORG';
        DataType := ftString;
        Size := 4;
      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'PROD_ORG';
        DataType := ftString;
        Size := 3;
      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'CONT_ORG';
        DataType := ftString;
        Size := 4;
      end;
      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'FIRMA_ORG';
        DataType := ftString;
        Size := 8;
      end;

      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'PRODTP_O';
        DataType := ftInteger;
      end;

      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'CERTIF_O';
        DataType := ftInteger;
      end;

      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'QUANT_CMP';
        DataType := ftFloat;
      end;

      with adotabela.FieldDefs.AddFieldDef do
      begin
        Name := 'QUANT_ORG';
        DataType := ftFloat;
      end;

      adotabela.CreateDataSet;

      Crie_Nova_Tabela_DBF('VENDA_LINK.DBF', adotabela);

      adotabela.Destroy;
    end;
  except

  end;
  if not FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'VENDACALC.DBF') then
  begin
    // memoria dos calculos que alteraram lotes a partir dos complementos
    adotabela := TADODataSet.create(self);

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID_CMP';
      DataType := ftInteger;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID_ORG';
      DataType := ftInteger;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID_LOTE';
      DataType := ftInteger;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftString;
      Size := 2;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'LOTE';
      DataType := ftString;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SAFRA';
      DataType := ftString;
      Size := 4;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD_TP';
      DataType := ftInteger;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD_TPLOT';
      DataType := ftInteger;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CERTIF';
      DataType := ftInteger;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT_CMP';
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT_ORG';
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'BENEF';
      DataType := ftFloat;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'KG_ENT';
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'KG_FAZ';
      DataType := ftFloat;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'APROVE'; //
      DataType := ftFloat;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESAPR';
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'BOM'; //
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PEQ'; //
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MOFO'; //
      DataType := ftFloat;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'BENEF_A';
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'KG_FAZ_A';
      DataType := ftFloat;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'KG_ENT_A';
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'APROVE_A'; //
      DataType := ftFloat;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESAPR_A';
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'BOM_A'; //
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PEQ_A'; //
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MOFO_A'; //
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA_ALT';
      DataType := ftDate;

    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'KG_LOTE';
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'BULK_KG';
      DataType := ftFloat;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FINO';
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DALTON';
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'KG_LOTE_A';
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'BULK_A';
      DataType := ftFloat;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FINO_A';
      DataType := ftFloat;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DALTON_A';
      DataType := ftFloat;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'KG_RAT';
      DataType := ftFloat;
    end;

    adotabela.CreateDataSet;

    Crie_Nova_Tabela_DBF('VENDACALC.DBF', adotabela);

    adotabela.Destroy;
  end;

end;

function TdmAdoFinan.CrieTabelas_NFe: boolean;

var
  adotabela: TADODataSet;
begin
  result := true;
  if not FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'UF_CIDADE.DBF') then
  begin

    adotabela := TADODataSet.create(self);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'UF';
      DataType := ftString;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CODIGO';
      DataType := ftInteger;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NOME';
      DataType := ftString;
      Size := 50;

    end;
    adotabela.CreateDataSet;

    Crie_Nova_Tabela_DBF('UF_CIDADE.DBF', adotabela);

    adotabela.Destroy;
  end;

  if not FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'CLIENTE.DBF') then
  begin
    adotabela := TADODataSet.create(self);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CNPJ';
      DataType := ftString;
      Size := 14;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'xNome';
      DataType := ftString;
      Size := 60;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'xLgr';
      DataType := ftString;
      Size := 60;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'nro';
      DataType := ftString;
      Size := 12;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'xBairro';
      DataType := ftString;
      Size := 50;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'cMun';
      DataType := ftString;
      Size := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'xMun';
      DataType := ftString;
      Size := 50;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'UF';
      DataType := ftString;
      Size := 3;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CEP';
      DataType := ftString;
      Size := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'cPais';
      DataType := ftString;
      Size := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'xPais';
      DataType := ftString;
      Size := 30;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'fone';
      DataType := ftString;
      Size := 12;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'IE';
      DataType := ftString;
      Size := 12;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'email';
      DataType := ftString;
      Size := 30;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NUMCONTA';
      DataType := ftString;
      Size := 10;
    end;

    adotabela.CreateDataSet;

    Crie_Nova_Tabela_DBF('CLIENTE.DBF', adotabela);
    adotabela.Destroy;
    { - <sistema versao="1.02" xmlns="http://www.portalfiscal.inf.br/nfe">
      - <dest>
      <CNPJ>01606759000185</CNPJ>
      <xNome>BABY BODE EMPREENDIMENTOS AGROPECUARIOS</xNome>
      - <enderDest>
      <xLgr>FAZENDA JOAO LEITE</xLgr>
      <nro>SN</nro>
      <xBairro>CAMPO DO GADO NOVO</xBairro>
      <cMun>2910800</cMun>
      <xMun>Feira de Santana</xMun>
      <UF>BA</UF>
      <CEP>44001999</CEP>
      <cPais>1058</cPais>
      <xPais>BRASIL</xPais>
      <fone>7536242677</fone>
      </enderDest>
      <IE>45800670</IE>
      <email>qualidade@babybode.com.br</email>
      </dest>
      </sistema>
    }

  end;
  { if not FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'CLIENTE.DBF') then
    begin
    adotabela := TADODataSet.create(self);
    with adotabela.FieldDefs.AddFieldDef do
    begin
    Name := 'ID';
    DataType := ftInteger;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
    Name := 'CNPJ';
    DataType := ftString;
    Size := 14;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
    Name := 'xNome';
    DataType := ftString;
    Size := 60;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
    Name := 'xLgr';
    DataType := ftString;
    Size := 60;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
    Name := 'nro';
    DataType := ftString;
    Size := 12;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
    Name := 'nro';
    DataType := ftString;
    Size := 12;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
    Name := 'xBairro';
    DataType := ftString;
    Size := 50;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
    Name := 'cMun';
    DataType := ftString;
    Size := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
    Name := 'xMun';
    DataType := ftString;
    Size := 50;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
    Name := 'UF';
    DataType := ftString;
    Size := 3;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
    Name := 'CEP';
    DataType := ftString;
    Size := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
    Name := 'cPais';
    DataType := ftString;
    Size := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
    Name := 'xPais';
    DataType := ftString;
    Size := 30;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
    Name := 'fone';
    DataType := ftString;
    Size := 12;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
    Name := 'IE';
    DataType := ftString;
    Size := 12;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
    Name := 'email';
    DataType := ftString;
    Size := 30;
    end;

    adotabela.CreateDataSet;

    Crie_Nova_Tabela_DBF('CLIENTE.DBF', adotabela);

    end; }
  if not FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'EPRODUTO.DBF') then
  begin
    adotabela := TADODataSet.create(self);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'cProd';
      DataType := ftString;
      Size := 5;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'Prod';
      DataType := ftString;
      Size := 3;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'xProd';
      DataType := ftString;
      Size := 60;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'uCom';
      DataType := ftString;
      Size := 10;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'uTrib';
      DataType := ftString;
      Size := 12;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'vUnCom';
      DataType := ftFloat;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'vUnTrib';
      DataType := ftFloat;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'orig_ICMS';
      DataType := ftInteger;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CST_ICMS';
      DataType := ftInteger;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'pICMS';
      DataType := ftFloat;
    end;

    adotabela.CreateDataSet;

    Crie_Nova_Tabela_DBF('EPRODUTO.DBF', adotabela);
    adotabela.Destroy;
  end;
  if not FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'TRANSPORTA.DBF')
  then
  begin
    adotabela := TADODataSet.create(self);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CNPJ';
      DataType := ftString;
      Size := 14;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'xNome';
      DataType := ftString;
      Size := 60;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'IE';
      DataType := ftInteger;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'xEnder';
      DataType := ftString;
      Size := 60;

    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'xMun';
      DataType := ftString;
      Size := 12;

    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'UF';
      DataType := ftString;
      Size := 2;

    end;

    adotabela.CreateDataSet;

    Crie_Nova_Tabela_DBF('TRANSPORTA.DBF', adotabela);
    adotabela.Destroy;
  end;

  if not FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'PAISES.DBF') then
  begin
    adotabela := TADODataSet.create(self);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CODIGO';
      DataType := ftInteger;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'Nome';
      DataType := ftString;
      Size := 60;
    end;

    adotabela.CreateDataSet;

    Crie_Nova_Tabela_DBF('PAISES.DBF', adotabela);
    adotabela.Destroy;
  end;

  {
    <CNPJ>00657921000121</CNPJ>
    <xNome>Dani Transporte Rodoviario de Cargas LTDA</xNome>
    <IE>44361516</IE>
    <xEnder>Rod BR 101, SN, Km 504, São Lourenço</xEnder>
    <xMun>Itabuna</xMun>
    <UF>BA</UF>

  }

end;

function TdmAdoFinan.CrieTabelas_NFe_Lote: boolean;
var
  adoLote_Link: TADODataSet;
begin
  result := true;
  if FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'NFE_LOTE.DBF') then
    exit;
  adoLote_Link := TADODataSet.create(self);
  with adoLote_Link.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;

  with adoLote_Link.FieldDefs.AddFieldDef do
  begin
    Name := 'ITENSNF_ID';
    DataType := ftInteger;
  end;
  with adoLote_Link.FieldDefs.AddFieldDef do
  begin
    Name := 'LOTE_ID';
    DataType := ftInteger;
  end;
  with adoLote_Link.FieldDefs.AddFieldDef do
  begin
    Name := 'DTA_ENT';
    DataType := ftDate;
  end;
  with adoLote_Link.FieldDefs.AddFieldDef do
  begin
    Name := 'DTA_EMI';
    DataType := ftDate;
  end;
  with adoLote_Link.FieldDefs.AddFieldDef do
  begin
    Name := 'KG';
    DataType := ftFloat;
  end;
  // Id lote
  with adoLote_Link.FieldDefs.AddFieldDef do
  begin
    Name := 'PROD';
    DataType := ftString;
    Size := 3;
  end;
  with adoLote_Link.FieldDefs.AddFieldDef do
  begin
    Name := 'LOTE';
    DataType := ftString;
    Size := 3;
  end;
  with adoLote_Link.FieldDefs.AddFieldDef do
  begin
    Name := 'SETOR';
    DataType := ftString;
    Size := 2;
  end;

  with adoLote_Link.FieldDefs.AddFieldDef do
  begin
    Name := 'SAFRA';
    DataType := ftString;
    Size := 4;
  end;
  // ID nFisc
  with adoLote_Link.FieldDefs.AddFieldDef do
  begin
    Name := 'NFiscal';
    DataType := ftInteger;
  end;
  with adoLote_Link.FieldDefs.AddFieldDef do
  begin
    Name := 'Serie';
    DataType := ftInteger;
  end;
  with adoLote_Link.FieldDefs.AddFieldDef do
  begin
    Name := 'FORN_CLI';
    DataType := ftString;
    Size := 8;
  end;
  with adoLote_Link.FieldDefs.AddFieldDef do
  begin
    Name := 'E_ORIG';
    DataType := ftString;
    Size := 8;
  end;
  with adoLote_Link.FieldDefs.AddFieldDef do
  begin
    Name := 'CODIGOF';
    DataType := ftString;
    Size := 5;
  end;

  adoLote_Link.CreateDataSet;

  Crie_Nova_Tabela_DBF('NFE_LOTE.DBF', adoLote_Link);

end;

function TdmAdoFinan.CrieTabela_FrutaDlt: boolean;
// id, safra, lote, prod, setor, data, quant, scs, tipoprod
var
  adotabela: TADODataSet;
begin
  result := true;
  if FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'FRUTADLT.DBF') then
    exit;

  adotabela := TADODataSet.create(self);
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'ID_LOTE';
    DataType := ftInteger;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'LOTE';
    DataType := ftString;
    Size := 3;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'SAFRA';
    DataType := ftString;
    Size := 4;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'SETOR';
    DataType := ftString;
    Size := 2;

  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'PROD';
    DataType := ftString;
    Size := 3;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'CODPROD';
    DataType := ftString;
    Size := 3;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'TPPROD';
    DataType := ftInteger;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'DTACOMPRA';
    DataType := ftDate;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'QUANT';
    DataType := ftFloat;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'VALOR';
    DataType := ftFloat;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'POLPA';
    DataType := ftFloat;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'CONTRATO';
    DataType := ftString;
    Size := 12;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'FORN';
    DataType := ftString;
    Size := 25;
  end;

  adotabela.CreateDataSet;

  Crie_Nova_Tabela_DBF('FRUTADLT.DBF', adotabela);

end;

function TdmAdoFinan.CrieTabela_LoteTriagem: boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  if FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'TRIAG_LOTE.DBF') then
    exit;

  adotabela := TADODataSet.create(self);
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'ID_LOTE';
    DataType := ftInteger;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'LOTE';
    DataType := ftString;
    Size := 3;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'SAFRA';
    DataType := ftString;
    Size := 4;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'SETOR';
    DataType := ftString;
    Size := 2;

  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'PROD';
    DataType := ftString;
    Size := 3;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'TPPROD';
    DataType := ftInteger;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'APRONTE';
    DataType := ftDate;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'U_BENEF';
    DataType := ftString;
    Size := 2;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'NATURA';
    DataType := ftFloat;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'BENEF';
    DataType := ftFloat;
  end;

  adotabela.CreateDataSet;

  Crie_Nova_Tabela_DBF('TRIAG_LOTE.DBF', adotabela);

end;

function TdmAdoFinan.CrieTabela_MovTriagem: boolean;

var
  adotabela: TADODataSet;
begin
  result := true;
  if FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'TRIAG_MOV.DBF') then
    exit;

  adotabela := TADODataSet.create(self);
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'ID_LOTE';
    DataType := ftInteger;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'LOTE';
    DataType := ftString;
    Size := 3;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'SAFRA';
    DataType := ftString;
    Size := 4;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'SETOR';
    DataType := ftString;
    Size := 2;

  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'PROD';
    DataType := ftString;
    Size := 3;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'EDITADO';
    DataType := ftInteger;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'TRANSP'; // datacampo
    DataType := ftDate;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'NATURA';
    DataType := ftFloat;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'BENEF';
    DataType := ftFloat;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'TIPOPROD';
    DataType := ftInteger;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'APRONTE';
    DataType := ftDate;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'KG_FAZ';
    DataType := ftFloat;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'DTA_ENT';
    DataType := ftDate;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'KG_ENT';
    DataType := ftFloat;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'DTA_APROVE';
    DataType := ftDate;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'APROVE';
    DataType := ftFloat;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'DESAPROVE';
    DataType := ftFloat;
  end;

  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'DTA_CATAG';
    DataType := ftDate;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'BOM';
    DataType := ftFloat;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'PEQ';
    DataType := ftFloat;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'PO';
    DataType := ftFloat;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'DTA_MOFO';
    DataType := ftDate;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'MOFO';
    DataType := ftFloat;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'DTA_BULK';
    DataType := ftDate;
  end;
  with adotabela.FieldDefs.AddFieldDef do
  begin
    Name := 'DTA_RES';
    DataType := ftDate;
  end;

  adotabela.CreateDataSet;

  Crie_Nova_Tabela_DBF('TRIAG_MOV.DBF', adotabela);
end;

function TdmAdoFinan.CrieTabela_NFe_Vendas: boolean;
var
  adodataset: TADODataSet;
  oQuery: TADODataSet;
  str: string;
  ado_int: integer;
begin
  result := true;
  if FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'NFE_VENDA.DBF') then
    exit;

  adodataset := TADODataSet.create(self);
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'ID_VENDA';
    DataType := ftInteger;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'ID_ITENS';
    DataType := ftInteger;
  end;

  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'SAFRA';
    DataType := ftString;
    Size := 4;

  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'CONT';
    DataType := ftString;
    Size := 4;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'PROD';
    DataType := ftString;
    Size := 3;
  end;

  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'NFISCAL';
    DataType := ftInteger;

  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'SERIE';
    DataType := ftInteger;

  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'Dta_Venda';
    DataType := ftDate;

  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'Dta_Emi';
    DataType := ftDate;

  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'PROD_TP';
    DataType := ftInteger;

  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'CERTIF';
    DataType := ftInteger;
  end;

  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'FIRMA';
    DataType := ftString;
    Size := 8;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'CNPJ';
    DataType := ftString;
    Size := 14;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'QUANT_V';
    DataType := ftFloat;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'VALOR_V';
    DataType := ftFloat;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'PUNIT_V';
    DataType := ftFloat;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'VALOR_FIS';
    DataType := ftFloat;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'QUANT_FIS';
    DataType := ftFloat;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'PUNIT_FIS';
    DataType := ftFloat;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'E_ORIG';
    DataType := ftString;
    Size := 8;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'CODIGOF';
    DataType := ftString;
    Size := 5;
  end;

  adodataset.CreateDataSet;

  Crie_Nova_Tabela_DBF('NFE_VENDA.DBF', adodataset);

  adodataset := DevolveQuery('SELECT * FROM NFE_VENDA',
    dmAdoFinan.PATH_TRABALHO, '', adodataset);

  oQuery := TADODataSet.create(self);

  str := 'SELECT  itensfis.id AS id_ITENSFIS, vendas.vendas_id AS id_VENDA, itensfis.doc docfiscal,'
    + 'CAST(CAST (itensfis.doc AS NUMERIC(19,4)) AS INT) AS NFiscal, vendas.data, vendas.safra, '
    + 'vendas.prod, vendas.cont, vendas.quant, ' +
    'vendas.valor, vendas.firma, vendas.prod_tp, vendas.certif, ' +
    'itensfis.e_orig, itensfis.emissor, itensfis.codigof, itensfis.quant AS Itens_quant,'
    + ' itensfis.vunit, itensfis.valor AS Itens_Valor, itensfis.forn_cli, itensfis.cont AS Itens_Cont,'
    + ' itensfis.data_emi as dta_emi ' + ' FROM            vendas, itensfis ' +
    ' WHERE  ((vendas.safra + vendas.cont) = itensfis.cont) AND (vendas.firma = itensfis.forn_cli) AND '
    + ' (itensfis.cont <> '''') AND (substr(itensfis.codigof, 1, 1) = ''5'') AND (vendas.prod = ''  1'') ';

  oQuery := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', oQuery);

  ado_int := 0;
  while not oQuery.Eof do
  begin
    adodataset.Insert;
    INC(ado_int, 1);
    adodataset.FieldByName('ID').AsInteger := ado_int;

    adodataset.FieldByName('ID_Venda').AsInteger :=
      oQuery.FieldByName('ID_Venda').AsInteger;
    adodataset.FieldByName('ID_ITENS').AsInteger :=
      oQuery.FieldByName('ID_ITENSFIS').AsInteger;
    adodataset.FieldByName('NFISCAL').AsInteger := oQuery.FieldByName('NFISCAL')
      .AsInteger;
    adodataset.FieldByName('SERIE').AsInteger := 9999999;

    adodataset.FieldByName('SAFRA').AsString :=
      oQuery.FieldByName('SAFRA').AsString;
    adodataset.FieldByName('CONT').AsString :=
      oQuery.FieldByName('CONT').AsString;
    adodataset.FieldByName('PROD').AsString :=
      oQuery.FieldByName('PROD').AsString;

    adodataset.FieldByName('DTA_VENDA').AsdateTime := oQuery.FieldByName('DATA')
      .AsdateTime;
    adodataset.FieldByName('DTA_EMI').AsdateTime :=
      oQuery.FieldByName('DTA_EMI').AsdateTime;

    adodataset.FieldByName('CONT').AsString :=
      oQuery.FieldByName('CONT').AsString;
    adodataset.FieldByName('PROD').AsString :=
      oQuery.FieldByName('PROD').AsString;

    adodataset.FieldByName('PROD_TP').AsString :=
      oQuery.FieldByName('PROD_TP').AsString;

    adodataset.FieldByName('CERTIF').AsString :=
      oQuery.FieldByName('CERTIF').AsString;
    adodataset.FieldByName('FIRMA').AsString :=
      oQuery.FieldByName('FIRMA').AsString;
    // adodataset.FieldbyName('CNPJ').AsString := oQuery.FieldbyName('CNPJ').AsString;

    adodataset.FieldByName('QUANT_V').AsFloat :=
      oQuery.FieldByName('QUANT').AsFloat;
    adodataset.FieldByName('VALOR_V').AsFloat :=
      oQuery.FieldByName('VALOR').AsFloat;

    adodataset.FieldByName('QUANT_FIS').AsFloat :=
      oQuery.FieldByName('ITENS_QUANT').AsFloat;
    adodataset.FieldByName('VALOR_FIS').AsFloat :=
      oQuery.FieldByName('ITENS_VALOR').AsFloat;

    adodataset.FieldByName('E_ORIG').AsString :=
      oQuery.FieldByName('E_ORIG').AsString;
    adodataset.FieldByName('CODIGOF').AsString :=
      oQuery.FieldByName('CODIGOF').AsString;

    GraveRegistro(adodataset, dmAdoFinan.PATH_TRABALHO, 'NFE_VENDA');
    adodataset.Post;

    oQuery.Next;
  end;

end;

function TdmAdoFinan.CrieTabela_LOTE_Vendas: boolean;
var
  adodataset: TADODataSet;
  oQuery: TADODataSet;
  str: string;
  ado_int: integer;
begin

  result := true;
  if FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'LOT_VENDA.DBF') then
    exit;

  adodataset := TADODataSet.create(self);
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'ID_VENDA';
    DataType := ftInteger;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'ID_LOTE';
    DataType := ftInteger;
  end;

  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'SAFRA';
    DataType := ftString;
    Size := 4;

  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'CONT';
    DataType := ftString;
    Size := 4;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'PROD';
    DataType := ftString;
    Size := 3;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'LOTE';
    DataType := ftString;
    Size := 3;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'SETOR';
    DataType := ftString;
    Size := 2;
  end;

  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'Dta_Venda';
    DataType := ftDate;

  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'Dta_Dep';
    DataType := ftDate;

  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'Apronte';
    DataType := ftDate;

  end;

  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'TIPOPROD';
    DataType := ftInteger;

  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'TIPOKG';
    DataType := ftInteger;
  end;

  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'TIPOVENDA';
    DataType := ftInteger;
  end;

  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'KG_LOTE';
    DataType := ftFloat;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'BULK_KG';
    DataType := ftFloat;
  end;

  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'FINO';
    DataType := ftFloat;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'DALTON';
    DataType := ftFloat;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'VASSOURA';
    DataType := ftFloat;
  end;

  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'PO';
    DataType := ftFloat;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'CERTIF';
    DataType := ftInteger;
  end;

  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'FIRMA';
    DataType := ftString;
    Size := 8;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'CNPJ';
    DataType := ftString;
    Size := 14;
  end;
  with adodataset.FieldDefs.AddFieldDef do
  begin
    Name := 'Dta_Evento';
    DataType := ftDate;

  end;

  adodataset.CreateDataSet;

  Crie_Nova_Tabela_DBF('LOT_VENDA.DBF', adodataset);

  { str := 'INSERT INTO ' + nometabela +
    ' ( id, data, safra, prod, cont, quant, valor, preco, doc, firma, mov_id, outro_id, muda_int, prod_tp, certif) ' +
    ' SELECT '+
    ' id, data, safra, prod, cont, quant, valor, preco, doc, firma, mov_id, outro_id, muda_int, round(prod_tp,0) as prod_tp, round(certif,0) as certif '
    + ' FROM    ' + 'R_' + nometabela;
  }
  GenericoAdoEdite(str, dmAdoFinan.PATH_TRABALHO);
  // bulk
  { str := 'INSERT INTO LOT_VENDA (id, id_venda, id_lote, safra, cont, prod, lote, setor,'
    + ' dta_venda, dta_dep, apronte,tipoprod, tipokg, tipovenda, ' +
    'kg_lote, ulk, fino,' +
    ' dalton, vassoura, po, certif, firma, cnpj,dta_evento) ' +
    ' SELECT 0 as id, 9999999 as id_venda, id as id_lote, safra, '''' as cont, prod, lote, setor,'
    + ' ctod('''') as dta_venda, dta_ent, apronte, tipoprod, 0 as tipokg,0 as tipovenda, '
    + ' (iif((tipoprod = 0)or(tipoprod=21) or (tipoprod=61) or (tipoprod = 62),KG_ENT,0) + '
    + ' iif((tipoprod = 1)or(tipoprod=11),((desaprove+peq) -(quant_Pa+quant_ri)),0) +'
    + ' iif((tipoprod = 1)or(tipoprod=11),MOFO,0)  ) as kg_lote,' +
    '(iif((tipoprod = 0)or(tipoprod=21) or (tipoprod=61) or (tipoprod = 62),KG_ENT,0) +'
    + '        iif((tipoprod = 1)or(tipoprod=11),((desaprove+peq) -(quant_Pa+quant_ri)),0) +'
    + 'iif((tipoprod = 1)or(tipoprod=11),MOFO,0)  ) as ulk,' +
    '0 as fino, 0 as dalton, 0 as vassoura, 0 as po, '''' as certif, '''' as firma, '''' as cnpj,'
    +
    // ' dta_ent as dta_evento '+
    'iif(dta_res <> ctod(''''),dta_res,iif(desaprove<>0,dta_aprove,dta_ent)) as dta_evento     '
    + ' from lote' + ' where ' +
    '(  (iif((tipoprod = 0)or(tipoprod=21) or (tipoprod=61) or (tipoprod = 62),KG_ENT,0) +'
    + ' iif((tipoprod = 1)or(tipoprod=11),((desaprove+peq) -(quant_Pa+quant_ri)),0) + '
    + '   iif((tipoprod = 1)or(tipoprod=11),MOFO,0)  ) <> 0) ';

    GenericoAdoEdite(str, dmAdoFinan.PATH_TRABALHO);
    // fino
    str := 'INSERT INTO LOT_VENDA (id, id_venda, id_lote, safra, cont, prod, lote, setor,'
    + ' dta_venda, dta_dep,apronte, tipoprod, tipokg, tipovenda, ' +
    'kg_lote, ulk, fino,' +
    ' dalton, vassoura, po, certif, firma, cnpj,dta_evento) ' +
    ' SELECT 0 as id, 9999999 as id_venda, id as id_lote, safra, '''' as cont, prod, lote, setor,'
    + ' ctod('''') as dta_venda, dta_ent,apronte, tipoprod, 1 as tipokg,0 as tipovenda, '
    + ' iif((tipoprod = 1), (bom-mofo) ,0.0000 )  as kg_lote,' + '  0  as ulk,'
    + ' iif((tipoprod = 1), (bom-mofo) ,0.0000 )  as fino,' +
    ' 0 as dalton, 0 as vassoura, 0 as po, '''' as certif, '''' as firma, '''' as cnpj,'
    + 'iif(dta_res <> ctod(''''),dta_res,iif(desaprove<>0,dta_aprove,dta_ent)) as dta_evento '
    + ' from lote' + ' where ' +
    ' (iif((tipoprod = 1), (bom-mofo) ,0.0000 ) <> 0) ';

    GenericoAdoEdite(str, dmAdoFinan.PATH_TRABALHO);
    // DALTON
    str := 'INSERT INTO LOT_VENDA (id, id_venda, id_lote, safra, cont, prod, lote, setor,'
    + ' dta_venda, dta_dep,apronte, tipoprod, tipokg, tipovenda, ' +
    'kg_lote, ulk, fino,' +
    ' dalton, vassoura, po, certif, firma, cnpj,dta_evento) ' +
    ' SELECT 0 as id, 9999999 as id_venda, id as id_lote, safra, '''' as cont, prod, lote, setor,'
    + ' ctod('''') as dta_venda, dta_ent,apronte, tipoprod, 11 as tipokg,0 as tipovenda, '
    + ' iif((tipoprod = 11), (bom-mofo) ,0.0000 )  as kg_lote,' +
    '  0  as ulk,' + ' 0 as fino,' +
    ' iif((tipoprod = 11), (bom-mofo) ,0.0000 )  as dalton,' +
    '  0 as vassoura, 0 as po, '''' as certif, '''' as firma, '''' as cnpj,' +
    ' iif(dta_res <> ctod(''''),dta_res,iif(desaprove<>0,dta_aprove,dta_ent)) as dta_evento     '
    + ' from lote' + ' where ' +
    ' (iif((tipoprod = 11), (bom-mofo) ,0.0000 ) <> 0) ';

    GenericoAdoEdite(str, dmAdoFinan.PATH_TRABALHO);

    try
    str := 'UPDATE       LOT_VENDA ' + ' SET    id = recno() ';
    GenericoAdoEdite(str, dmAdoFinan.PATH_TRABALHO);

    except
    ShowMessage('Aqui Erro');
    end;
  }
  { // pó
    str := 'INSERT INTO LOT_VENDA (id, id_venda, id_lote, safra, cont, prod, lote, setor,'+
    ' dta_venda, dta_dep, tipoprod, tipokg, tipovenda, '+
    'kg_lote, ulk, fino,'+
    ' dalton, vassoura, po, certif, firma, cnpj,dta_evento) '+
    ' SELECT 0 as id, 9999999 as id_venda, id as id_lote, safra, '''' as cont, prod, lote, setor,'+
    ' ctod('') as dta_venda, dta_ent, tipoprod, 11 as tipokg,0 as tipovenda, '+
    ' iif((tipoprod = 11), (bom-mofo) ,0.0000 )  as kg_lote,'+
    '  0  as ulk,'+
    ' 0 as fino,'+
    ' iif((tipoprod = 11), (bom-mofo) ,0.0000 )  as dalton,'+
    '  0 as vassoura, 0 as po, '''' as certif, '''' as firma, '''' as cnpj,'+
    +'iif(dta_res <> ctod(''''),dta_res,iif(desaprove<>0,dta_aprove,dta_ent)) as dta_evento     '+
    ' from lote'+
    ' where '+
    ' (iif((tipoprod = 11), (bom-mofo) ,0.0000 ) <> 0) ';

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  }

  {
    INSERT INTO LOT_VENDA (id, id_venda, id_lote, safra, cont, prod, lote, setor, dta_venda, dta_dep, tipoprod, tipokg, tipovenda, kg_lote, ulk, fino, dalton, vassoura, po, certif, firma, cnpj)
    SELECT 0 as id, 9999999 as id_venda, id as id_lote, safra, '' as cont, prod, lote, setor, ctod('') as dta_venda, dta_ent, tipoprod, 11 as tipokg,0 as tipovenda,
    iif((tipoprod = 11), (bom-mofo) ,0.0000 ) as kg_lote,
    0 as ulk,
    0 as fino,
    iif((tipoprod = 11), (bom-mofo) ,0.0000 ) as dalton,
    0 as vassoura, 0 as po, '' as certif, '' as firma, '' as cnpj
    from lote
    where
    (  iif((tipoprod = 11), (bom-mofo) ,0.0000 )  <> 0)


  }

  {
    INSERT INTO LOT_VENDA (id, id_venda, id_lote, safra, cont, prod, lote, setor, dta_venda, dta_dep, tipoprod, tipokg, tipovenda, kg_lote, ulk, fino, dalton, vassoura, po, certif, firma, cnpj)
    SELECT 0 as id, 9999999 as id_venda, id as id_lote, safra, '' as cont, prod, lote, setor, ctod('') as dta_venda, dta_ent, tipoprod, 0 as tipokg,0 as tipovenda,
    (iif((tipoprod = 0)or(tipoprod=21) or (tipoprod=61) or (tipoprod = 62),KG_ENT,0) +
    iif((tipoprod = 1)or(tipoprod=11),((desaprove+peq) -(quant_Pa+quant_ri)),0) +
    iif((tipoprod = 1)or(tipoprod=11),MOFO,0)  ) as kg_lote,
    (iif((tipoprod = 0)or(tipoprod=21) or (tipoprod=61) or (tipoprod = 62),KG_ENT,0) +
    iif((tipoprod = 1)or(tipoprod=11),((desaprove+peq) -(quant_Pa+quant_ri)),0) +
    iif((tipoprod = 1)or(tipoprod=11),MOFO,0)  ) as ulk,
    0 as fino, 0 as dalton, 0 as vassoura, 0 as po, '' as certif, '' as firma, '' as cnpj
    from lote
    where
    (  (iif((tipoprod = 0)or(tipoprod=21) or (tipoprod=61) or (tipoprod = 62),KG_ENT,0) +
    iif((tipoprod = 1)or(tipoprod=11),((desaprove+peq) -(quant_Pa+quant_ri)),0) +
    iif((tipoprod = 1)or(tipoprod=11),MOFO,0)  ) <> 0)

    {
    INSERT INTO LOT_VENDA (id, id_venda, id_lote, safra, cont, prod, lote, setor, dta_venda, dta_dep, tipoprod, tipokg, tipovenda, kg_lote, ulk, fino, dalton, vassoura, po, certif, firma, cnpj)
    SELECT 0 as id, 9999999 as id_venda, id as id_lote, safra, cont, prod, lote, setor, ctod('') as dta_venda,  tipoprod, 0 as tipokg,-1 as tipovenda,
    (iif((tipoprod = 0)or(tipoprod=21) or (tipoprod=61) or (tipoprod = 62),KG_ENT,0) +
    iif((tipoprod = 1)or(tipoprod=11),((desaprove+peq) -(quant_Pa+quant_ri)),0) +
    iif((tipoprod = 1)or(tipoprod=11),MOFO,0)  ) as kg_lote,
    (iif((tipoprod = 0)or(tipoprod=21) or (tipoprod=61) or (tipoprod = 62),KG_ENT,0) +
    iif((tipoprod = 1)or(tipoprod=11),((desaprove+peq) -(quant_Pa+quant_ri)),0) +
    iif((tipoprod = 1)or(tipoprod=11),MOFO,0)  ) as ulk,

    iif((tipoprod = 1), (bom-mofo) ,0.0000 ) as fino,
    iif((tipoprod = 1) or (tipoprod = 11), po ,0 ) as po,
    iif((tipoprod = 11), (bom-mofo) ,0 ) as dalton
    from lote
    where safra = '2015' and prod = '  1' and dta_ent >= ctod('06/10/2015') and
    (  (iif((tipoprod = 0)or(tipoprod=21) or (tipoprod=61) or (tipoprod = 62),KG_ENT,0) +
    iif((tipoprod = 1)or(tipoprod=11),((desaprove+peq) -(quant_Pa+quant_ri)),0) +
    iif((tipoprod = 1)or(tipoprod=11),MOFO,0)  ) <> 0)

    order by setor,lote
  }

  {
  }
end;

function TdmAdoFinan.CrieTabelaCategoria(): boolean;
var
  adotipoprod: TADODataSet;
begin
  result := true;
  if FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'CATEGORIA.DBF') then
    exit;

  adotipoprod := TADODataSet.create(self);
  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;
  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'NUMCAT';
    DataType := ftInteger;
  end;
  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'CBO';
    DataType := ftInteger;
  end;

  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'DESCRICAO';
    DataType := ftString;
    Size := 40;

  end;

  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'GLECAD_SUB';
    DataType := ftString;
    Size := 2;

  end;

  adotipoprod.CreateDataSet;

  Crie_Nova_Tabela_DBF('CATEGORIA.DBF', adotipoprod);

  adotipoprod := DevolveQuery('SELECT * FROM CATEGORIA',
    dmAdoFinan.PATH_TRABALHO, '', adotipoprod);
  if adotipoprod.RecordCount > 0 then
    exit;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 1;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'ADMINISTRADOR';
  adotipoprod.FieldByName('GLECAD_SUB').AsString := '90'; // adm
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 1;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'ADMINISTRADOR DE FAZENDA';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 2;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'AUX. ESCRITORIO E ARMAZEM';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 3;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'AUXILIAR DE ADMINISTRADOR';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 4;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'AUXILIAR DE ESCRITORIO';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 5;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'AUXILIAR DE PEDREIRO';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 6;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'ENC. DEPARTAMENTO PESSOAL';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 7;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'ENC. DEPTO ADMINISTRATIVO';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 8;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'JARDINEIRO';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 9;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'MOTORISTA';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 10;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'MOTORISTA DE CAMINHAO';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 11;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'PEDREIRO';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 12;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'SUPERVISOR ADM FAZENDAS';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 13;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'TECNICO AGRICOLA';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 14;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'TRABALHADOR RURAL';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 15;
  adotipoprod.FieldByName('DESCRICAO').AsString :=
    'TRABALHADOR RURAL (BARCACEIRO)';
  adotipoprod.FieldByName('GLECAD_SUB').AsString := '61'; // barcaceiro
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 16;
  adotipoprod.FieldByName('DESCRICAO').AsString :=
    'TRABALHADOR RURAL (TROPEIRO)';
  adotipoprod.FieldByName('GLECAD_SUB').AsString := '63'; // semovente
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 17;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'TRABALHADOR RURAL (VIGIA)';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 18;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'TRATORISTA AGRICOLA';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

  adotipoprod.Insert;
  adotipoprod.FieldByName('NUMCAT').AsInteger := 24;
  adotipoprod.FieldByName('DESCRICAO').AsString := 'GLEBISTA';
  GraveRegistro(adotipoprod, dmAdoFinan.PATH_TRABALHO, 'CATEGORIA');
  adotipoprod.Post;

end;

function TdmAdoFinan.CrieTabelaControle_ENF_Insumos(): boolean;
var
  adotipoprod: TADODataSet;
begin
  result := true;
  if FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'NF_REFER.DBF') then
    exit;

  adotipoprod := TADODataSet.create(self);
  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;
  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'MOV_ID';
    DataType := ftInteger;
  end;
  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'ID_ENF';
    DataType := ftString;
    Size := 60;

  end;

  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'SERIE';
    DataType := ftString;
    Size := 10;

  end;

  adotipoprod.CreateDataSet;

  Crie_Nova_Tabela_DBF('NF_REFER.DBF', adotipoprod);
end;

function TdmAdoFinan.CrieTabelaLink_ENF_Cadest(): boolean;
var
  adotipoprod: TADODataSet;
begin
  result := true;
  if FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'NF_CADEST.DBF') then
    exit;

  adotipoprod := TADODataSet.create(nil);
  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;
  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'CADEST_ID';
    DataType := ftInteger;
  end;
  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'ID_NCM';
    DataType := ftString;
    Size := 20;

  end;
  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'OCORRE';
    DataType := ftInteger;
  end;

  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'UNID_NCM';
    DataType := ftString;
    Size := 10;

  end;
  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'UNID_CAD';
    DataType := ftString;
    Size := 10;

  end;

  with adotipoprod.FieldDefs.AddFieldDef do
  begin
    Name := 'RELACAO';
    DataType := ftFloat;
  end;

  adotipoprod.CreateDataSet;

  Crie_Nova_Tabela_DBF('NF_CADEST.DBF', adotipoprod);

end;


function TdmAdoFinan.WUserName(): String;
var
  nSize: DWord;
begin
 nSize := 1024;
 SetLength(Result, nSize);
 if GetUserName(PChar(Result), nSize) then
   SetLength(Result, nSize-1)
 else
   RaiseLastOSError;
end;


{begin
  try
   Writeln(WUserName);
  except
    on E: Exception do
      Writeln(E.ClassName, ': ', E.Message);
  end;
  readln;
end.}

Function TdmAdoFinan.GetIPAddress():String;
type
  pu_long = ^u_long;
var
  varTWSAData : TWSAData;
  varPHostEnt : PHostEnt;
  varTInAddr : TInAddr;
  namebuf :  Array[0..255] of Ansichar;
begin
  If WSAStartup($101,varTWSAData) <> 0 Then
  Result := 'No. IP Address'
  Else Begin
    gethostname(namebuf ,sizeof(namebuf));
    varPHostEnt := gethostbyname(namebuf);
    varTInAddr.S_addr := u_long(pu_long(varPHostEnt^.h_addr_list^)^);
    Result := inet_ntoa(varTInAddr);
  End;
  WSACleanup;
end;




{ TAtualizaQueries }

procedure TAtualizaQueries.atualize;
begin
  try
    if adodataset <> nil then
      adodataset := DevolveQuery(str, diretorio, '', adodataset);
  except
    raise;
    exit;
  end;
  atualizado := true;
end;

constructor TAtualizaQueries.create;
begin
  atualizado := false;
  inherited;
end;

{ TAtualizaQueriesApi }

class procedure TAtualizaQueriesApi.atualizeTodos();
var
i,i2,i1 : integer;
count1,count2 :integer;
oacesso : AcessoAPiLista;
oacesso2 : AcessoAPiLista;
begin
//  if (not dmadofinan.UD_APIMODO) then exit;

 oacesso := AcessoAPiLista.create;
 oacesso2 := AcessoAPiLista.create;
 i2 := -1;
 i1 := -1;
 count1 := -1;
 count2 := -1;
 for I := 0 to DmAdoFinan.AtualizaQueries.Count -1 do
 begin
    if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado then continue;
    if (oacesso.Count() > oacesso.max_select) then
    begin
        if (i2 = -1) then
            i2 := i;
       oacesso2.Add(TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).str,
           TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset);
       count2 := i+1;
    end
    else
    begin
        if (i1 = -1) then
            i1 := i;

       oacesso.Add(TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).str,
         TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset);
       count1 := i+1;
    end;

 end;
 if (oacesso.Count > 0) then
 begin
    try
      oacesso.Execute();
    except
      ShowMessage('Erro Acesso Diversos');
    end;
    for I := 0 to count1-1 do
    begin
      TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado := true;
    end;
 end;
 if (oacesso2.Count > 0) then
 begin
    try
      oacesso2.Execute();
    except
      ShowMessage('Erro Acesso Diversos');
    end;
    for I := i2 to count2-1 do
    begin
      TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado := true;
    end;
 end;



end;


end.
