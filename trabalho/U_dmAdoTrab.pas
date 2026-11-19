unit U_dmAdoTrab;

interface

uses
  System.SysUtils,
  System.Classes,
  Controls, Forms, DBGrids, fPadraoOk, Windows, // uses para pegadados...
  Data.DB, Data.Win.ADODB, Dialogs, System.UITypes, Data.SqlExpr, Class_Thread,
  ActiveX,
  ntableAdo, funcoes_server, funcoes_uti, DBXJSON, funcoes_trab_cliente,
  funcoes_check, funcoes;

type

  TdmAdoTrab = class(TDataModule)
    ADOdsCltPonto: TADODataSet;
    ADOdsCltPontoid: TIntegerField;
    ADOdsCltPontodata: TDateField;
    ADOdsCltPontosetor: TStringField;
    ADOdsCltPontofazmov: TStringField;
    ADOdsCltPontotrab: TStringField;
    ADOdsCltPontotipomov: TStringField;
    ADOdsCltPontonum_mod: TStringField;
    ADOdsCltPontocodser: TStringField;
    ADOdsCltPontoquant: TBCDField;
    ADOdsCltPontosemana: TStringField;
    ADOdsCltPontovalor: TBCDField;
    ADOdsCltPontobl: TStringField;
    ADOdsCltPontook: TStringField;
    ADOdsCltPontodiaria: TBCDField;
    ADOdsCltPontodia1: TStringField;
    ADOdsCltPontodia2: TStringField;
    ADOdsCltPontodia3: TStringField;
    ADOdsCltPontodia4: TStringField;
    ADOdsCltPontodia5: TStringField;
    ADOdsCltPontodia6: TStringField;
    ADOdsCltPontodia7: TStringField;
    ADOdsCltPontodta_ini: TDateField;
    ADOdsCltPontodta_fim: TDateField;
    ADOdsCltPontoobs: TStringField;
    ADOdsCltPontonoturno: TStringField;
    ADOdsCltPontonreg: TBCDField;
    ADOdsPontoN: TADODataSet;
    ADOdsPontoTar: TADODataSet;
    ADOdsPontoNid: TIntegerField;
    ADOdsPontoNdata: TDateField;
    ADOdsPontoNsetor: TStringField;
    ADOdsPontoNfazmov: TStringField;
    ADOdsPontoNtrab: TStringField;
    ADOdsPontoNtipomov: TStringField;
    ADOdsPontoNnum_mod: TStringField;
    ADOdsPontoNcodser: TStringField;
    ADOdsPontoNquant: TBCDField;
    ADOdsPontoNsemana: TStringField;
    ADOdsPontoNvalor: TBCDField;
    ADOdsPontoNbl: TStringField;
    ADOdsPontoNok: TStringField;
    ADOdsPontoNdiaria: TBCDField;
    ADOdsPontoNdia1: TStringField;
    ADOdsPontoNdia2: TStringField;
    ADOdsPontoNdia3: TStringField;
    ADOdsPontoNdia4: TStringField;
    ADOdsPontoNdia5: TStringField;
    ADOdsPontoNdia6: TStringField;
    ADOdsPontoNdia7: TStringField;
    ADOdsPontoNdta_ini: TDateField;
    ADOdsPontoNdta_fim: TDateField;
    ADOdsPontoNobs: TStringField;
    ADOdsPontoNnoturno: TStringField;
    ADOdsPontoNnreg: TBCDField;
    ADOdsPontoTarid: TIntegerField;
    ADOdsPontoTardata: TDateField;
    ADOdsPontoTarsetor: TStringField;
    ADOdsPontoTarfazmov: TStringField;
    ADOdsPontoTartrab: TStringField;
    ADOdsPontoTartipomov: TStringField;
    ADOdsPontoTarnum_mod: TStringField;
    ADOdsPontoTarcodser: TStringField;
    ADOdsPontoTarquant: TBCDField;
    ADOdsPontoTarsemana: TStringField;
    ADOdsPontoTarvalor: TBCDField;
    ADOdsPontoTarbl: TStringField;
    ADOdsPontoTarok: TStringField;
    ADOdsPontoTardiaria: TBCDField;
    ADOdsPontoTardia1: TStringField;
    ADOdsPontoTardia2: TStringField;
    ADOdsPontoTardia3: TStringField;
    ADOdsPontoTardia4: TStringField;
    ADOdsPontoTardia5: TStringField;
    ADOdsPontoTardia6: TStringField;
    ADOdsPontoTardia7: TStringField;
    ADOdsPontoTardta_ini: TDateField;
    ADOdsPontoTardta_fim: TDateField;
    ADOdsPontoTarobs: TStringField;
    ADOdsPontoTarnoturno: TStringField;
    ADOdsPontoTarnreg: TBCDField;
    ADOdsCLTCAD: TADODataSet;
    ADOdsCLTCADid: TIntegerField;
    ADOdsCLTCADcodcad: TStringField;
    ADOdsCLTCADnomecad: TStringField;
    ADOdsCLTCADglecad: TStringField;
    ADOdsCLTCADsetor: TStringField;
    ADOdsCLTCADadmi: TDateField;
    ADOdsCLTCADdemi: TDateField;
    ADOdsCLTCADprazo: TDateField;
    ADOdsCLTCADsalbase: TBCDField;
    ADOdsCLTCADopcao: TDateField;
    ADOdsCLTCADavulso: TStringField;
    ADOdsCLTCADmensalista: TStringField;
    dsTrabCad: TDataSource;
    dsTrabMov: TDataSource;
    dsTrabNoturno: TDataSource;
    dsTrabTarefa: TDataSource;
    ADOdsCLTCADDiarias: TFloatField;
    ADOdsCLTCADHoras50: TFloatField;
    ADOdsCLTCADHoras100: TFloatField;
    ADOdsCLTCADHorasFe: TFloatField;
    ADOdsCLTCADCritica: TStringField;
    ADOdsCLTCADValorEmp: TCurrencyField;
    ADOdsCLTCADDiariasN: TCurrencyField;
    ADOdsCLTCADult_atual: TDateField;
    procedure DataModuleCreate(Sender: TObject);
    procedure DataModuleDestroy(Sender: TObject);
    private
      { Private declarations }

      // procedure FiltroMestre(tdata1:TDateTime);
      // procedure FiltroTrabMov(DataSet : TDataSet);

      //procedure PegSemanaAnterior(ttrab:string);

    public
      { Public declarations }
      // ADOdsVazio:TAdoDataSet;
      oTrabCad, oTrabMov, oTrabNoturno, oTrabTarefa,
        ocltCad: TADOFiltroEspecial;
      //ListaAssociado: TStrings;
      ListaCodigo: TStrings;
      DataSemana: TDateTime;
      oPesquisa: TPesquisa;
      dsPassadoMov: TADODataSet;
      adoGeralMov: TADODataSet;

      adoLista: TADODataSet;
      function AtualizeTotaisCad(tcodcad: String;
        oFiltro: TADOFiltroEspecial): Boolean;

      // function PegAssociadoNovo(tcod: String;tadmi:TdateTime): integer;

      // Rotinas ADOLISTA
      function ConstruaAdoLista(DataSet: TDataSet): TADODataSet;
      function AdoHoras_Valores(DataSet: TDataSet): integer;
      function AdoHoras_SemanaAnteriorNovo(DataSet: TDataSet): integer;
      function AdoPegAssociadoNovo(tcod: String; tadmi: TDateTime): Boolean;
      function AdoZere_Horas_Valores(DataSet: TDataSet): integer;
      function AdoZere_Horas_ExcetoSemanaAnterior(DataSet: TDataSet): integer;
      procedure AdotblAssocCalcFields(DataSet: TDataSet);

      // function Zere_Horas_Valores(DataSet:TDataSet):integer;
      // function Zere_Horas_ExcetoSemanaAnterior(DataSet:TDataSet):integer;
      // procedure tblAssocCalcFields(DataSet: TDataSet);
      procedure tblTrabMovBeforePost(DataSet: TDataSet);
      procedure tblTrabMovAfterPost(DataSet: TDataSet);
      procedure tblTrabMovBeforeDelete(DataSet: TDataSet);
      procedure tblTrabMovAfterDelete(DataSet: TDataSet);

  end;

  TRegAssoc = Class(TObject)
    Diarias: Currency;
    Horas50: Currency;
    Horas100: Currency;
    HorasFe: Currency;
    DiariasN: Currency;
    Horas50N: Currency;
    HorasFeN: Currency;

    VlrDiaria: Currency;
    ValorEmp: Currency;
    DIA: array [1 .. 7] of Currency;
    DIA_ANT: array [1 .. 7] of Currency;
    Horas: array [1 .. 7] of Currency;
    DIA_FE: array [1 .. 7] of Currency;
    DIA_FE_ANT: array [1 .. 7] of Currency;
    Compativel: array [1 .. 8] of string;
    // DIA_anterior : array[1..8] of currency;
    FI_1_2_3: integer;
    FI_5_6_7: integer;
    DOMINGO_TRAB: Boolean;
    REMUN: Boolean;
    EmFerias: Boolean;
    DomingoTrab_Anterior: Boolean;
    FI_Anterior: Boolean;
    CODCAD, NOMECAD, SETOR: string;
    SALBASE: double;
    ADMI, ULT_ATUAL: TDateTime;
    // BMark : TBytes;
    // ListaReg : TStrings;
  end;
  // function Horas_SemanaAnteriorNovo(DataSet: TDataSet):integer;

  // function Horas_Valores(DataSet:TDataSet):integer;

var
  dmAdoTrab: TdmAdoTrab;

implementation

uses u_dmado, u_dmadofinan;
{ %CLASSGROUP 'System.Classes.TPersistent' }

{$R *.dfm}

function TdmAdoTrab.ConstruaAdoLista(DataSet: TDataSet): TADODataSet;
var
  i: integer;
begin
  adoLista := TADODataSet.Create(self);

  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'CODCAD';
      DataType := ftString;
      Size := 4;
    end;

  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'NOMECAD';
      DataType := ftString;
      Size := 40;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftString;
      Size := 2;
    end;

  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'SALBASE';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'ADMI';
      DataType := ftDate;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'ULT_ATUAL';
      DataType := ftDate;
    end;

  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'Diarias';
      DataType := ftBCD;
    end;

  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'Horas50';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'Horas100';
      DataType := ftBCD;

    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'HorasFe';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DiariasN';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'HorasN';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'Horas50N';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'HorasFeN';
      DataType := ftBCD;
    end;

  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'VlrDiaria';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'ValorEmp';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA1';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA2';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA3';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA4';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA5';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA6';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA7';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_ANT1';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_ANT2';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_ANT3';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_ANT4';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_ANT5';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_ANT6';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_ANT7';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'HORAS1';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'HORAS2';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'HORAS3';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'HORAS4';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'HORAS5';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'HORAS6';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'HORAS7';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_FE1';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_FE2';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_FE3';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_FE4';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_FE5';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_FE6';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_FE7';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_FE_ANT1';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_FE_ANT2';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_FE_ANT3';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_FE_ANT4';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_FE_ANT5';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_FE_ANT6';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA_FE_ANT7';
      DataType := ftBCD;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'COMPATIVEL1';
      DataType := ftString;
      Size := 1;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'COMPATIVEL2';
      DataType := ftString;
      Size := 1;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'COMPATIVEL3';
      DataType := ftString;
      Size := 1;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'COMPATIVEL4';
      DataType := ftString;
      Size := 1;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'COMPATIVEL5';
      DataType := ftString;
      Size := 1;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'COMPATIVEL6';
      DataType := ftString;
      Size := 1;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'COMPATIVEL7';
      DataType := ftString;
      Size := 1;
    end;

  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'FI_1_2_3';
      DataType := ftInteger;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'FI_5_6_7';
      DataType := ftInteger;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DOMINGO_TRAB';
      DataType := ftBoolean;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'DOMINGOTRAB_ANTERIOR';
      DataType := ftBoolean;
    end;

  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'REMUN';
      DataType := ftBoolean;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'EMFERIAS';
      DataType := ftBoolean;
    end;
  with adoLista.FieldDefs.AddFieldDef do
    begin
      Name := 'FI_ANTERIOR';
      DataType := ftBoolean;
    end;

  adoLista.CreateDataSet;

  result := adoLista;

end;

procedure TdmAdoTrab.DataModuleCreate(Sender: TObject);
begin

  adoLista := ConstruaAdoLista(nil);
 // ListaAssociado := TStringList.Create;
  ListaCodigo := TStringList.Create;
  oTrabCad := TADOFiltroEspecial.Create(self);

  oTrabMov := TADOFiltroEspecial.Create(self);
  oTrabNoturno := TADOFiltroEspecial.Create(self);
  oTrabTarefa := TADOFiltroEspecial.Create(self);




  try
  ADOdsCLTCAD := DevolveQuery('Select * from cltcad where id = null',
    DmAdoFinan.PATH_TRABALHO, '', ADOdsCLTCAD);
  except
    Application.Terminate;
     exit;
  end;

  with oTrabCad do
    begin
      oTable := ADOdsCLTCAD;
      oTable.Name := 'TABTRABCAD';
      dsTrabCad.DataSet := oTable;
     // oTable.OnCalcFields := AdotblAssocCalcFields;
    end;

  with oTrabMov do
    begin
      oTable := ADOdsCltPonto;
      oTable.Name := 'TABTRABMOV';
      dsTrabMov.DataSet := oTable;
      oTable.BeforePost := tblTrabMovBeforePost;
      oTable.AfterPost := tblTrabMovAfterPost;
      oTable.BeforeDelete := tblTrabMovBeforeDelete;
      oTable.AfterDelete := tblTrabMovAfterDelete;

    end;

  with oTrabNoturno do
    begin
      oTable := ADOdsPontoN;
      oTable.Name := 'TABTRABNOTURNO';
      dsTrabNoturno.DataSet := oTable;
      oTable.BeforePost := tblTrabMovBeforePost;
      oTable.AfterPost := tblTrabMovAfterPost;
      oTable.BeforeDelete := tblTrabMovBeforeDelete;
      oTable.AfterDelete := tblTrabMovAfterDelete;

    end;

  with oTrabTarefa do
    begin
      oTable := ADOdsPontoTar;
      oTable.Name := 'TABTRABTAREFA';

      dsTrabTarefa.DataSet := oTable;

      oTable.BeforePost := tblTrabMovBeforePost;
      oTable.AfterPost := tblTrabMovAfterPost;
      oTable.BeforeDelete := tblTrabMovBeforeDelete;
      oTable.AfterDelete := tblTrabMovAfterDelete;
    end;

end;

procedure TdmAdoTrab.DataModuleDestroy(Sender: TObject);
begin
  //ListaAssociado.Destroy;
  adoLista.Destroy;
  ListaCodigo.Destroy;
  oTrabCad.Destroy;
  oTrabMov.Destroy;
  oTrabNoturno.Destroy;
  oTrabTarefa.Destroy;
end;

procedure TdmAdoTrab.tblTrabMovAfterDelete(DataSet: TDataSet);
var
  oFiltro: TADOFiltroEspecial;
begin
  //
  // atualização
  if UPPERCASE(DataSet.Name) = UPPERCASE('TabTrabMov') then
    oFiltro := oTrabMov
  else if UPPERCASE(DataSet.Name) = UPPERCASE('TabTrabNoturno') then
    oFiltro := oTrabNoturno
  else

    if UPPERCASE(DataSet.Name) = UPPERCASE('TabTrabTarefa') then
    oFiltro := oTrabTarefa
  else
    exit;
  // Verificar

  AtualizeTotaisCad('', oFiltro);
  oFiltro.DbGrid.SetFocus;

end;

procedure TdmAdoTrab.tblTrabMovBeforeDelete(DataSet: TDataSet);
var
  str, nometabela: string;
  tid: string;

begin
  if MessageDlg('Confirma Exclusao?', mtConfirmation, [mbYes, mbNo], 0) = mrNo
  then
    begin
      DataSet.Cancel;
      Abort;
      exit;
    end;
  if UPPERCASE(DataSet.Name) = 'TABTRABCAD' then
    nometabela := 'CLTCAD.DBF'
  else
    nometabela := 'CLTPONTO.DBF';

  str := ConstruaDelete((DataSet as TCustomADODataSet), nometabela, 'ID');
  if str <> '' then
    begin
      try
        tid := DataSet.FieldByName('ID').asString;
        GenericoAdoEdite(str, DmAdoFinan.PATH_TRABALHO);
        adoGeralMov.Filter := 'ID = ' + tid;
        adoGeralMov.Filtered := true;
        if not adoGeralMov.Eof then
          adoGeralMov.Delete;
      except
        ShowMessage('Problemas ao deletar :' + nometabela)
      end;
    end;
end;

procedure TdmAdoTrab.tblTrabMovAfterPost(DataSet: TDataSet);

var
  oFiltro: TADOFiltroEspecial;
begin
  with DataSet as TADODataSet do
    begin

      if Name = UPPERCASE('TabTrabMov') then
        oFiltro := oTrabMov
      else if Name = UPPERCASE('TabTrabNoturno') then
        oFiltro := oTrabNoturno
      else

        if Name = UPPERCASE('TabTrabTarefa') then
        oFiltro := oTrabTarefa
      else
        exit;

    end;
  AtualizeTotaisCad('', oFiltro);
end;

procedure TdmAdoTrab.tblTrabMovBeforePost(DataSet: TDataSet);
var
  ind: integer;
  oListaReg: TRegAssoc;
  str: string;
  nometabela: string;
  tid, tnreg: integer;
  arrayjson: TJSonArray;
  i: integer;
begin
  with DataSet do
    begin
      if FieldByName('CODSER').isNull or FieldByName('FAZMOV').isNull or
        FieldByName('NUM_MOD').isNull then
        begin
          ShowMessage('Dados Incompletos');
          Abort;
          exit;
        end;

      if (UPPERCASE(Name) = 'TABTRABMOV') or (UPPERCASE(Name) = 'TABTRABNOTURNO')
      then
        begin
          if FieldByName('DIA1').isNull and FieldByName('DIA2').isNull and
            FieldByName('DIA3').isNull and FieldByName('DIA4').isNull and
            FieldByName('DIA5').isNull and FieldByName('DIA6').isNull and
            FieldByName('DIA7').isNull and FieldByName('QUANT').isNull then
            begin
              ShowMessage('Dados Incompletos');
              Abort;
              exit;
            end;
        end;
      if UPPERCASE(Name) = 'TABTRABNOTURNO' then
        begin
          if ((FieldByName('NOTURNO').isNull) or
            (trim(FieldByName('NOTURNO').asString) = '')) then
            begin
              FieldByName('NOTURNO').asString := 'X';
            end;
        end;

      if UPPERCASE(Name) = 'TABTRABTAREFA' then
        begin
          if (FieldByName('VALOR').asFloat = 0) then
            begin
              ShowMessage('Dados Incompletos');
              Abort;
              exit;
            end;
        end;

    end;

  if MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0) = mrNo
  then
    begin
      DataSet.Cancel;
      Abort;
    end;
  // pegue
  if UPPERCASE(DataSet.Name) = 'TABTRABCAD' then
    nometabela := 'CLTCAD.DBF'
  else
    nometabela := 'CLTPONTO.DBF';

  if DataSet.State in [dsInsert] then
    begin
      try
        // nometabela := copy(UPPERCASE(DataSet.Name),1);
       // tid := 1;
        tnreg := 1;
        str := 'Select MAX(NREG)  from CLTPONTO';
        arrayjson := GenericoPesquisaCampo(str, DmAdoFinan.PATH_TRABALHO);
        if (arrayjson.Size > 0) then
          begin
           // tid := strtoint(arrayjson.Get(0).Value) + 1;
            tnreg := strtoint(arrayjson.Get(0).Value) + 1;
          end;
        if tnreg <> 0 then
          with DataSet do
            FieldByName('NREG').asInteger := tnreg;
       // if tid <> 0 then
        //  with DataSet do
         //   FieldByName('ID').asInteger := tid;
        with DataSet do
          begin
            FieldByName('TRAB').asString := oTrabCad.oTable.FieldByName
              ('CODCAD').asString;
            if ((UPPERCASE(Name) = 'TABTRABMOV') or
              (UPPERCASE(Name) = 'TABTRABNOTURNO')) then
              FieldByName('TIPOMOV').asString := 'D'
            else if UPPERCASE(Name) = 'TABTRABTAREFA' then
              FieldByName('TIPOMOV').asString := 'E'
            else
              ShowMessage('Erro no Tipomov');
            FieldByName('DATA').asDateTime := trunc(DataSemana);
            FieldByName('SETOR').asString :=
              copy(FieldByName('FAZMOV').asString, 1, 2);
            // SetorAtualDAta(FieldbyName('FAZMOV').asString,FieldbyName('DATA').asDateTime);
          end;
      except
        DataSet.Cancel;
        Abort;
      end;
    end;

  if (DataSet is TCustomADODataSet) then
    begin
      str := '';
      if DataSet.State in [dsInsert] then
        begin
         // str := ConstruaInclusao((DataSet as TCustomADODataSet), nometabela);
         // GenericoAdoEdite(str, DmAdoFinan.PATH_TRABALHO);
          adoGeralMov.Filter := '';
          adoGeralMov.Filtered := false;
          // adoGeralMov.Recordset.A;
          try
            adoGeralMov.Insert;
            for i := 0 to DataSet.FieldCount - 1 do
              begin
                if UPPERCASE(DataSet.Fields[i].DisplayName) = 'NOTURNO' then
                  continue;
                adoGeralMov.FieldByName(DataSet.Fields[i].DisplayName).Value :=
                  DataSet.Fields[i].Value;
              end;
            adoGeralMov.Post;
          except
            ShowMessage('Erro');
          end;
        end
      else if DataSet.State in [dsEdit] then
        begin
          //str := ConstruaAlteracao((DataSet as TCustomADODataSet),
           // nometabela, 'ID');
         // GenericoAdoEdite(str, DmAdoFinan.PATH_TRABALHO);
          adoGeralMov.Filter := 'ID = ' + DataSet.FieldByName('ID').asString;
          adoGeralMov.Filtered := true;
          if adoGeralMov.RecordCount > 0 then
            begin
              adoGeralMov.Edit;
              for i := 0 to DataSet.FieldCount - 1 do
                begin
                  adoGeralMov.FieldByName(DataSet.Fields[i].DisplayName).Value
                    := DataSet.Fields[i].Value;
                end;
              adoGeralMov.Post;
            end;
          adoGeralMov.Filter := '';
        end;
        GraveRegistro(DataSet,dmadofinan.PATH_TRABALHO,nometabela);
    end;

end;

{
  procedure TdmAdoTrab.tblAssocCalcFields(DataSet: TDataSet);
  var
  ind,i : integer;
  begin
  with DataSet as TAdoDataSet do
  begin
  try
  ind := ListaAssociado.IndexOf(FieldbyName('CODCAD').asString);
  if ind = -1 then
  begin
  edit;
  FieldbyName('Diarias').asCurrency := 0;
  FieldbyName('Horas50').asCurrency := 0;
  FieldbyName('Horas100').asCurrency := 0;
  FieldbyName('DiariasN').asCurrency := 0;
  FieldbyName('HorasFE').asCurrency := 0;
  FieldbyName('ValorEmp').asCurrency := 0;
  FieldbyName('Critica').asString := '';
  post;
  end
  else
  begin
  edit;
  for i := 5 to 7 do
  if (TRegAssoc(ListaAssociado.Objects[ind]).dia_Ant[i] < 8) and
  (TRegAssoc(ListaAssociado.Objects[ind]).DIA_FE_ANT[i] < 8) and
  (not( TRegAssoc(ListaAssociado.Objects[ind]).ADMI > ((DataSemana - 7) + (i-1)) )) then
  TRegAssoc(ListaAssociado.Objects[ind]).FI_Anterior := true;
  // end;
  FieldbyName('Diarias').asCurrency :=  TRegAssoc(ListaAssociado.Objects[ind]).diarias;
  FieldbyName('Horas50').asCurrency :=  TRegAssoc(ListaAssociado.Objects[ind]).Horas50;
  FieldbyName('Horas100').asCurrency := TRegAssoc(ListaAssociado.Objects[ind]).Horas100;
  FieldbyName('HorasFE').asCurrency :=  TRegAssoc(ListaAssociado.Objects[ind]).HorasFe;
  FieldbyName('DiariasN').asCurrency :=  TRegAssoc(ListaAssociado.Objects[ind]).DiariasN;
  FieldbyName('ValorEmp').asCurrency := TRegAssoc(ListaAssociado.Objects[ind]).ValorEmp;
  if (TRegAssoc(ListaAssociado.Objects[ind]).DOMINGO_TRAB and
  TRegAssoc(ListaAssociado.Objects[ind]).DomingoTrab_Anterior) then
  FieldbyName('Critica').asString := 'Domingo Trab.Seguido';
  if TRegAssoc(ListaAssociado.Objects[ind]).REMUN and
  TRegAssoc(ListaAssociado.Objects[ind]).FI_Anterior then
  FieldbyName('Critica').asString := 'Remunerado Com FI Anterior';
  if (TRegAssoc(ListaAssociado.Objects[ind]).REMUN and
  (TRegAssoc(ListaAssociado.Objects[ind]).FI_1_2_3 > 0)) then
  FieldbyName('Critica').asString := 'Remunerado Com FI';
  for i := 1 to 7 do
  begin
  if (TRegAssoc(ListaAssociado.Objects[ind]).Horas[i] > 2) then
  FieldbyName('Critica').asString := 'Horas Extras > 2 ';
  end;
  // quinta e sexta testa
  if TRegAssoc(ListaAssociado.Objects[ind]).REMUN then
  begin
  for i := 1 to 2 do
  begin
  if (TRegAssoc(ListaAssociado.Objects[ind]).Dia[i] < 8) and
  (TRegAssoc(ListaAssociado.Objects[ind]).DIA_FE[i] < 8) and
  (not(TRegAssoc(ListaAssociado.Objects[ind]).ADMI > (DataSemana + (i-1))))  then
  FieldbyName('Critica').asString := 'Remunerado Indevido';
  end;  // sabado
  if (TRegAssoc(ListaAssociado.Objects[ind]).Dia[3] < 4) and
  (TRegAssoc(ListaAssociado.Objects[ind]).DIA_FE[i] < 8)
  and  (not( TRegAssoc(ListaAssociado.Objects[ind]).ADMI > (DataSemana + (i-1)))) then
  FieldbyName('Critica').asString := 'Remunerado Indevido';
  end;
  for i := 1 to 7 do
  begin
  if i <> 4 then
  begin
  if (TRegAssoc(ListaAssociado.Objects[ind]).Dia[i] > 8) then
  FieldbyName('Critica').asString := 'Horas Normais Excedentes ';
  end
  else
  begin
  if not TRegAssoc(ListaAssociado.Objects[ind]).REMUN then
  begin
  if  (TRegAssoc(ListaAssociado.Objects[ind]).Dia[i] > 8) then
  FieldbyName('Critica').asString := 'Horas Normais Excedentes ';
  end
  else
  begin
  if  (TRegAssoc(ListaAssociado.Objects[ind]).Dia[i] > 16) then
  FieldbyName('Critica').asString := 'Horas Normais Excedentes ';
  end
  end;
  end;
  for i := 1 to 7 do
  begin
  if i = 3 then
  begin
  if (TRegAssoc(ListaAssociado.Objects[ind]).horas[i] > 0) and (TRegAssoc(ListaAssociado.Objects[ind]).dia[i] < (8/2)) then
  FieldbyName('Critica').asString := 'Dia Incompl. + Extra? ';
  end
  else
  if (TRegAssoc(ListaAssociado.Objects[ind]).horas[i] > 0) and (TRegAssoc(ListaAssociado.Objects[ind]).dia[i] < 8) then
  FieldbyName('Critica').asString := 'Dia Incompl. + Extra? ';
  end;
  post;
  end;

  except
  raise
  end;
  end;

  end;


}

function TdmAdoTrab.AdoPegAssociadoNovo(tcod: String; tadmi: TDateTime)
  : Boolean;
var
  ind, i: integer;
  // oListaReg : TregAssoc;
begin
  with adoLista do
    begin
      Insert;
      FieldByName('ADMI').asDateTime := tadmi;
      FieldByName('CODCAD').asString := tcod;
      Post;
    end;
end;

function TdmAdoTrab.AdoHoras_SemanaAnteriorNovo(DataSet: TDataSet): integer;
var
  DIA: array [5 .. 7] of Currency;
  ind, i, ind_tab: integer;
  campo, DIA_ANT, DIA_FE_ANT: string;
  oCodigo: TCLTCodigo;
  tret: Boolean;
  oListaReg: TRegAssoc;
begin

  tret := false;
  with DataSet do
    begin

      adoLista.Filter := 'CODCAD = ''' + FieldByName('TRAB').asString + '''';
      adoLista.Filtered := true;
      if adoLista.RecordCount = 0 then
        begin
          dmAdoTrab.AdoPegAssociadoNovo(FieldByName('TRAB').asString,
            FieldByName('ADMI').asDateTime);
          adoLista.Filter := 'CODCAD = ''' + FieldByName('TRAB')
            .asString + '''';
          adoLista.Filtered := true;
          if adoLista.RecordCount = 0 then
            begin
              ShowMessage('Erro Inclusao AdoLista :' + FieldByName('TRAB')
                .asString);
              exit;
            end;
        end;
      adoLista.Edit;
      IF (FieldByName('DIA5').asString = 'FI') or
        (FieldByName('DIA6').asString = 'FI') or
        (FieldByName('DIA7').asString = 'FI') then
        adoLista.FieldByName('FI_ANTERIOR').AsBoolean := true;
      IF (trim(FieldByName('DIA4').asString) = 'X') then
        adoLista.FieldByName('DomingoTrab_Anterior').AsBoolean := true;
      // EC 141/2026: sabado (DIA3) da semana anterior tambem e DSR a partir de 16/12/2026
      IF (trim(FieldByName('DIA3').asString) = 'X') and SegundoDSRAtivo(DataSemana - 5) then
        adoLista.FieldByName('DomingoTrab_Anterior').AsBoolean := true;

      if FieldByName('TIPOMOV').asString = 'D' then
        begin
          for i := 5 to 7 do
            begin
              campo := 'DIA' + inttostr(i);
              // horas := 'HORAS'+inttostr(i);
              // dia_fe := 'DIA_FE'+inttostr(i);
              DIA_ANT := 'DIA_ANT' + inttostr(i);
              DIA_FE_ANT := 'DIA_FE_ANT' + inttostr(i);
              // COMPATIVEL := 'COMPATIVEL'+inttostr(i);

              if FieldByName(campo).isNull then
                begin
                  continue;
                end;
              ind_tab := dmAdoTrab.ListaCodigo.IndexOf
                (FieldByName(campo).asString);
              if ind_tab = -1 then
                begin
                  ShowMessage('SemanaAnterior.Tabela de Codigo Incoerente :' +
                    FieldByName(campo).asString);
                  continue;
                end;
              oCodigo := TCLTCodigo(dmAdoTrab.ListaCodigo.Objects[ind_tab]);

              if oCodigo.Diarias > 0 then
                begin
                  adoLista.FieldByName(DIA_ANT).asFloat :=
                    adoLista.FieldByName(DIA_ANT).asFloat + oCodigo.Diarias;
                end
              else
                begin
                  if (trim(oCodigo.INDCod) <> '') then
                    adoLista.FieldByName(DIA_FE_ANT).asFloat := 8;
                end;

            end;

        end;
      adoLista.Post;
    end;
end;

function TdmAdoTrab.AdoHoras_Valores(DataSet: TDataSet): integer;
var
  // oListaReg : TRegAssoc;
  oCodigo: TCLTCodigo;
  ind, i, ind_tab: integer;
  campo, Horas, DIA_FE, Compativel: string;
begin
  with DataSet do
    begin
      // ind := dmadotrab.ListaAssociado.IndexOf(FieldbyName('TRAB').asString);
      adoLista.Filter := 'CODCAD = ''' + FieldByName('TRAB').asString + '''';
      adoLista.Filtered := true;
      if adoLista.RecordCount = 0 then
        begin
          dmAdoTrab.AdoPegAssociadoNovo(FieldByName('TRAB').asString,
            FieldByName('ADMI').asDateTime);
          adoLista.Filter := 'CODCAD = ''' + FieldByName('TRAB')
            .asString + '''';
          adoLista.Filtered := true;
          if adoLista.RecordCount = 0 then
            begin
              ShowMessage('Erro Inclusao AdoLista :' + FieldByName('TRAB')
                .asString);
              exit;

            end;
        end;
      // oListaReg := TRegAssoc(dmadotrab.ListaAssociado.objects[ind]);
      adoLista.Edit;
      if FieldByName('TIPOMOV').asString = 'D' then
        begin

          for i := 1 to 7 do
            begin
              campo := 'DIA' + inttostr(i);
              Horas := 'HORAS' + inttostr(i);
              DIA_FE := 'DIA_FE' + inttostr(i);
              // dia_ANT := 'DIA_ANT'+inttostr(i);
              // DIA_FE_ANT := 'DIA_FE_ANT'+inttostr(i);
              Compativel := 'COMPATIVEL' + inttostr(i);
              if FieldByName(campo).isNull or
                (trim(FieldByName(campo).asString) = '') then
                continue;
              ind_tab := dmAdoTrab.ListaCodigo.IndexOf
                (FieldByName(campo).asString);
              if ind_tab = -1 then
                begin
                  ShowMessage('Tabela de Codigo Incoerente :' +
                    FieldByName(campo).asString);
                  continue;
                end;
              oCodigo := TCLTCodigo(dmAdoTrab.ListaCodigo.Objects[ind_tab]);

              if oCodigo.Diarias > 0 then
                begin
                  if FieldByName('NOTURNO').asString <> 'X' then
                    begin
                      adoLista.FieldByName('Diarias').asFloat :=
                        adoLista.FieldByName('Diarias').asFloat +
                        (oCodigo.Diarias / 8);
                      adoLista.FieldByName(campo).asFloat :=
                        adoLista.FieldByName(campo).asFloat + oCodigo.Diarias;
                    end
                  else
                    begin
                      adoLista.FieldByName('DiariasN').asFloat :=
                        adoLista.FieldByName('DiariasN').asFloat +
                        (oCodigo.Diarias / 8);
                      adoLista.FieldByName(campo).asFloat :=
                        adoLista.FieldByName(campo).asFloat + oCodigo.Diarias;
                    end;
                end
              else
                begin
                  if (trim(oCodigo.INDCod) <> '') then
                    adoLista.FieldByName(DIA_FE).asFloat := 8;
                end;
              if oCodigo.Horas50 > 0 then
                begin
                  adoLista.FieldByName('Horas50').asFloat :=
                    adoLista.FieldByName('Horas50').asFloat + oCodigo.Horas50;
                  adoLista.FieldByName(Horas).asFloat :=
                    adoLista.FieldByName(Horas).asFloat + oCodigo.Horas50;
                end;
              { if oCodigo.Horas100 > 0 then
                begin
                adoLista.FieldByName('Horas100 := adoLista.FieldByName('Horas100 + oCodigo.Horas100;
                adoLista.FieldByName('Horas[i]  := adoLista.FieldByName('Horas[i] + oCodigo.Horas100;
                end; }
              if oCodigo.HorasFe > 0 then
                begin
                  if (i = 4) then
                    adoLista.FieldByName('Horas100').asFloat :=
                      adoLista.FieldByName('Horas100').asFloat + oCodigo.HorasFe
                  else
                    adoLista.FieldByName('HorasFE').asFloat :=
                      adoLista.FieldByName('HorasFE').asFloat + oCodigo.HorasFe;
                end;
              if oCodigo.Compati = 'N' then
                adoLista.FieldByName(Compativel).asString := oCodigo.Compati;
              if oCodigo.INDCod = 'FI' then
                If (campo = 'DIA1') or (campo = 'DIA2') or (campo = 'DIA3') then
                  adoLista.FieldByName('FI_1_2_3').asInteger :=
                    adoLista.FieldByName('FI_1_2_3').asInteger + 1
                else
                  adoLista.FieldByName('FI_5_6_7').asInteger :=
                    adoLista.FieldByName('FI_5_6_7').asInteger + 1;
              // EC 141/2026: sabado (DIA3) passa a ser DSR a partir de 16/12/2026
              if ((campo = 'DIA4') or ((campo = 'DIA3') and SegundoDSRAtivo(DataSemana + 2))) and (trim(oCodigo.INDCod) = 'R') then
                adoLista.FieldByName('REMUN').AsBoolean := true;
              if ((campo = 'DIA4') or ((campo = 'DIA3') and SegundoDSRAtivo(DataSemana + 2))) and (trim(oCodigo.INDCod) = 'X') then
                adoLista.FieldByName('DOMINGO_TRAB').AsBoolean := true;
            end;
        end
      else if FieldByName('TIPOMOV').asString = 'E' then
        begin
          adoLista.FieldByName('ValorEmp').asFloat :=
            adoLista.FieldByName('ValorEmp').asFloat + FieldByName('VALOR')
            .asCurrency;

        end;
        adoLista.Post;
    end;

end;

function TdmAdoTrab.AdoZere_Horas_Valores(DataSet: TDataSet): integer;
var
  // oListaReg : TRegAssoc;
  ind, i, ind_tab: integer;
  campo: string;
begin
  with DataSet as TADODataSet do
    begin
      adoLista.Filter := 'CODCAD = ''' + FieldByName('TRAB').asString + '''';
      adoLista.Filtered := true;
      if adoLista.RecordCount = 0 then
        begin
          dmAdoTrab.AdoPegAssociadoNovo(FieldByName('TRAB').asString,
            FieldByName('ADMI').asDateTime);
          adoLista.Filter := 'CODCAD = ''' + FieldByName('TRAB')
            .asString + '''';
          adoLista.Filtered := true;
          if adoLista.RecordCount = 0 then
            begin
              ShowMessage('Erro Inclusao AdoLista :' + FieldByName('TRAB')
                .asString);
              exit;

            end;

        end;
      adoLista.Edit;
      adoLista.FieldByName('Diarias').asFloat := 0;
      adoLista.FieldByName('Horas50').asFloat := 0;
      adoLista.FieldByName('Horas100').asFloat := 0;
      adoLista.FieldByName('HorasFE').asFloat := 0;
      adoLista.FieldByName('DiariasN').asFloat := 0;
      adoLista.FieldByName('ValorEmp').asFloat := 0;
      for i := 1 to 7 do
        begin
          campo := 'DIA' + inttostr(i);
          adoLista.FieldByName(campo).asFloat := 0;
        end;
      for i := 1 to 7 do
        begin
          campo := 'DIA_ANT' + inttostr(i);
          adoLista.FieldByName(campo).asFloat := 0;
        end;

      for i := 1 to 7 do
        begin
          campo := 'DIA_FE_ANT' + inttostr(i);
          adoLista.FieldByName(campo).asFloat := 0;
        end;
      for i := 1 to 7 do
        begin
          campo := 'DIA_FE' + inttostr(i);
          adoLista.FieldByName(campo).asFloat := 0;
        end;
      for i := 1 to 7 do
        begin
          campo := 'HORAS' + inttostr(i);
          adoLista.FieldByName(campo).asFloat := 0;
        end;
      for i := 1 to 7 do
        begin
          campo := 'COMPATIVEL' + inttostr(i);
          adoLista.FieldByName(campo).asString := '';
        end;

      adoLista.FieldByName('FI_1_2_3').asInteger := 0;
      adoLista.FieldByName('FI_5_6_7').asInteger := 0;
      adoLista.FieldByName('DOMINGO_TRAB').AsBoolean := false;
      adoLista.FieldByName('REMUN').AsBoolean := false;
      adoLista.FieldByName('EmFerias').AsBoolean := false;
      // end
      // else if Name = 'TabTrabTarefa' then
      adoLista.FieldByName('ValorEmp').asFloat := 0;
      adoLista.Post;
    end;

end;

function TdmAdoTrab.AdoZere_Horas_ExcetoSemanaAnterior
  (DataSet: TDataSet): integer;
var
  // oListaReg : TRegAssoc;
  ind, i, ind_tab: integer;
  campo: string;
begin
  with DataSet as TADODataSet do
    begin
      adoLista.Filter := 'CODCAD = ''' + FieldByName('TRAB').asString + '''';
      adoLista.Filtered := true;
      if adoLista.RecordCount = 0 then
        begin
          dmAdoTrab.AdoPegAssociadoNovo(FieldByName('TRAB').asString,
            oTrabCad.oTable.FieldByName('ADMI').asDateTime);
          adoLista.Filter := 'CODCAD = ''' + FieldByName('TRAB')
            .asString + '''';
          adoLista.Filtered := true;
          if adoLista.RecordCount = 0 then
            begin
              ShowMessage('Erro Inclusao AdoLista :' + FieldByName('TRAB')
                .asString);
              exit;

            end;
        end;
      adoLista.Edit;
      adoLista.FieldByName('Diarias').asFloat := 0;
      adoLista.FieldByName('Horas50').asFloat := 0;
      adoLista.FieldByName('Horas100').asFloat := 0;
      adoLista.FieldByName('HorasFE').asFloat := 0;
      adoLista.FieldByName('DiariasN').asFloat := 0;
      adoLista.FieldByName('ValorEmp').asFloat := 0;
      for i := 1 to 7 do
        begin
          campo := 'DIA' + inttostr(i);
          adoLista.FieldByName(campo).asFloat := 0;
        end;
      { for i := 1 to 7 do
        begin
        campo := 'DIA_ANT'+inttostr(i);
        adoLista.FieldByName(campo).asFloat := 0;
        end;

        for i := 1 to 7 do
        begin
        campo := 'DIA_FE_ANT'+inttostr(i);
        adoLista.FieldByName(campo).asFloat := 0;
        end; }
      for i := 1 to 7 do
        begin
          campo := 'DIA_FE' + inttostr(i);
          adoLista.FieldByName(campo).asFloat := 0;
        end;
      for i := 1 to 7 do
        begin
          campo := 'HORAS' + inttostr(i);
          adoLista.FieldByName(campo).asFloat := 0;
        end;
      for i := 1 to 7 do
        begin
          campo := 'COMPATIVEL' + inttostr(i);
          adoLista.FieldByName(campo).asString := '';
        end;

      adoLista.FieldByName('FI_1_2_3').asInteger := 0;
      adoLista.FieldByName('FI_5_6_7').asInteger := 0;
      adoLista.FieldByName('DOMINGO_TRAB').AsBoolean := false;
      adoLista.FieldByName('REMUN').AsBoolean := false;
      adoLista.FieldByName('EmFerias').AsBoolean := false;
      // end
      // else if Name = 'TabTrabTarefa' then
      adoLista.FieldByName('ValorEmp').asFloat := 0;
      adoLista.Post;
    end;

end;

procedure TdmAdoTrab.AdotblAssocCalcFields(DataSet: TDataSet);
var
  ind, i: integer;
  DIA_ANT, DIA_FE_ANT, Horas, DIA, DIA_FE: string;
begin

  with DataSet as TADODataSet do
    begin
      try
        adoLista.Filter := 'CODCAD = ''' + FieldByName('CODCAD').asString + '''';
        adoLista.Filtered := true;
        if adoLista.RecordCount = 0 then
          begin
            Edit;
            FieldByName('Diarias').asCurrency := 0;
            FieldByName('Horas50').asCurrency := 0;
            FieldByName('Horas100').asCurrency := 0;
            FieldByName('DiariasN').asCurrency := 0;
            FieldByName('HorasFE').asCurrency := 0;
            FieldByName('ValorEmp').asCurrency := 0;
            FieldByName('Critica').asString := '';
            Post;
          end
        else
          begin
            Edit;

            try
            for i := 5 to 7 do
              begin
                DIA_ANT := 'DIA_ANT' + inttostr(i);
                DIA_FE_ANT := 'DIA_FE_ANT' + inttostr(i);

                if (adoLista.FieldByName(DIA_ANT).asFloat < 8) and
                  (adoLista.FieldByName(DIA_FE_ANT).asFloat < 8) and
                  (not(adoLista.FieldByName('ADMI').asDateTime >
                  ((DataSemana - 7) + (i - 1)))) then
                  begin
                     adolista.Edit;
                     adolista.FieldByName('FI_Anterior').AsBoolean := true;
                     adolista.Post;
                  end;
              end;
            FieldByName('Critica').asString := '';
            FieldByName('Diarias').asCurrency := adoLista.FieldByName('diarias')
              .asCurrency;
            FieldByName('Horas50').asCurrency := adoLista.FieldByName('Horas50')
              .asCurrency;
            FieldByName('Horas100').asCurrency :=
              adoLista.FieldByName('Horas100').asCurrency;
            FieldByName('HorasFE').asCurrency := adoLista.FieldByName('HorasFe')
              .asCurrency;
            FieldByName('DiariasN').asCurrency :=
              adoLista.FieldByName('DiariasN').asCurrency;
            FieldByName('ValorEmp').asCurrency :=
              adoLista.FieldByName('ValorEmp').asCurrency;
            if (adoLista.FieldByName('DOMINGO_TRAB').AsBoolean and
              adoLista.FieldByName('DomingoTrab_Anterior').AsBoolean) then
              FieldByName('Critica').asString := 'Domingo Trab.Seguido';
            if adoLista.FieldByName('REMUN').AsBoolean and
              adoLista.FieldByName('FI_Anterior').AsBoolean then
              FieldByName('Critica').asString := 'Remunerado Com FI Anterior';
            if (adoLista.FieldByName('REMUN').AsBoolean and
              (adoLista.FieldByName('FI_1_2_3').asInteger > 0)) then
              FieldByName('Critica').asString := 'Remunerado Com FI';
            for i := 1 to 7 do
              begin
                Horas := 'HORAS' + inttostr(i);
                if (adoLista.FieldByName(Horas).asFloat > 2) then
                  FieldByName('Critica').asString := 'Horas Extras > 2 ';
              end;
            // quinta e sexta testa
            if adoLista.FieldByName('REMUN').AsBoolean then
              begin
                for i := 1 to 2 do
                  begin
                    DIA := 'DIA' + inttostr(i);
                    DIA_FE := 'DIA_FE' + inttostr(i);
                    if (adoLista.FieldByName(DIA).asFloat < 8) and
                      (adoLista.FieldByName(DIA_FE).asFloat < 8) and
                      (not(adoLista.FieldByName('ADMI').asDateTime >
                      (DataSemana + (i - 1)))) then
                      FieldByName('Critica').asString := 'Remunerado Indevido';
                  end; // sabado
                if (adoLista.FieldByName(DIA).asFloat < 4) and
                  (adoLista.FieldByName(DIA_FE).asFloat < 8) and
                  (not(adoLista.FieldByName('ADMI').asDateTime >
                  (DataSemana + (i - 1)))) then
                  FieldByName('Critica').asString := 'Remunerado Indevido';
              end;
            for i := 1 to 7 do
              begin
                DIA := 'DIA' + inttostr(i);
                if i <> 4 then
                  begin
                    if (adoLista.FieldByName(DIA).asFloat > 8) then
                      FieldByName('Critica').asString :=
                        'Horas Normais Excedentes ';
                  end
                else
                  begin
                    if not adoLista.FieldByName('REMUN').AsBoolean then
                      begin
                        if (adoLista.FieldByName(DIA).asFloat > 8) then
                          FieldByName('Critica').asString :=
                            'Horas Normais Excedentes ';
                      end
                    else
                      begin
                        if (adoLista.FieldByName(DIA).asFloat > 16) then
                          FieldByName('Critica').asString :=
                            'Horas Normais Excedentes ';
                      end
                  end;
              end;
            for i := 1 to 7 do
              begin
                DIA := 'DIA' + inttostr(i);
                Horas := 'HORAS' + inttostr(i);
                if i = 3 then
                  begin
                    if (adoLista.FieldByName(Horas).asFloat > 0) and
                      (adoLista.FieldByName(DIA).asFloat < (8 / 2)) then
                      FieldByName('Critica').asString :=
                        'Dia Incompl. + Extra? ';
                  end
                else if (adoLista.FieldByName(Horas).asFloat > 0) and
                  (adoLista.FieldByName(DIA).asFloat < 8) then
                  FieldByName('Critica').asString := 'Dia Incompl. + Extra? ';
              end;
            except
              Post;
            end;
            Post;
          end;

      except
        raise
      end;
    end;

end;

function TdmAdoTrab.AtualizeTotaisCad(tcodcad: String;
  oFiltro: TADOFiltroEspecial): Boolean;
var
  fatores: Array [0 .. 5] of Currency;
  i, ind: integer;
  BMark: TBookMark;
  tret: Boolean;
begin
  fatores[0] := oTrabCad.oTable.FieldByName('Diarias').asCurrency;
  fatores[1] := oTrabCad.oTable.FieldByName('Horas50').asCurrency;
  fatores[2] := oTrabCad.oTable.FieldByName('Horas100').asCurrency;
  fatores[3] := oTrabCad.oTable.FieldByName('HorasFE').asCurrency;
  fatores[4] := oTrabCad.oTable.FieldByName('DiariasN').asCurrency;
  fatores[5] := oTrabCad.oTable.FieldByName('ValorEmp').asCurrency;
  AdoZere_Horas_ExcetoSemanaAnterior(oFiltro.oTable);
  // ind := ListaAssociado.IndexOf(otrabcad.oTable.FieldByName('CODCAD').asString);
  // PegSemanaAnterior(ind);

  with oFiltro.oTable do
    begin
      BMark := GetBookMark;
      DisableControls;
      First;
      while not Eof do
        begin
          AdoHoras_Valores(oFiltro.oTable);
          next;
        end;
      GotoBookMark(BMark);
      FreeBookMark(BMark);
      EnableControls;
    end;
  with oTrabCad do
    begin
      DmadoTRab.AdotblAssocCalcFields(oTrabCad.otable);
      fatores[0] := oTrabCad.oTable.FieldByName('Diarias').asCurrency -
        fatores[0];
      fatores[1] := oTrabCad.oTable.FieldByName('Horas50').asCurrency -
        fatores[1];
      fatores[2] := oTrabCad.oTable.FieldByName('Horas100').asCurrency -
        fatores[2];
      fatores[3] := oTrabCad.oTable.FieldByName('HorasFE').asCurrency -
        fatores[3];
      fatores[4] := oTrabCad.oTable.FieldByName('DiariasN').asCurrency -
        fatores[4];
      fatores[5] := oTrabCad.oTable.FieldByName('ValorEmp').asCurrency -
        fatores[5];
      ind := -1;
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          begin
            ind := ind + 1;
            Campos.Total[i] := Campos.Total[i] + fatores[ind];
            if sbTotalGeral <> nil then
              Campos.TotalGeral[i] := Campos.TotalGeral[i] + fatores[ind];
          end;

      oTrabCad.DbGrid.Refresh;
      oTrabCad.ColocaTotal;
    end;


  tret := true;

end;

{
  function TdmAdoTrab.Zere_Horas_ExcetoSemanaAnterior(DataSet: TDataSet): integer;
  var
  oListaReg : TRegAssoc;
  ind, i , ind_tab: integer;
  campo : string;

  begin
  with DataSet as TAdoDataSet do
  begin
  ind := ListaAssociado.IndexOf(FieldbyName('CODCAD').asString);
  if ind = -1 then
  ind := PegAssociadoNovo(FieldbyName('CODCAD').asString,FieldbyName('ADMI').asDateTime);

  oListaReg := TRegAssoc(ListaAssociado.objects[ind]);
  oListaReg.Diarias := 0;
  oListaReg.Horas50 := 0;
  oListaReg.Horas100 := 0;
  oListaReg.HorasFE := 0;
  oListaReg.DiariasN := 0;
  oListaReg.ValorEmp := 0;

  for i := 1 to 7 do
  oListaReg.DIA[i] := 0;
  for i := 1 to 7 do
  oListaReg.DIA_FE[i] := 0;

  for i := 1 to 7 do
  oListaReg.HORAS[i] := 0;
  for i := 1 to 7 do
  oListaReg.Compativel[i] := '';
  oListaReg.FI_1_2_3 := 0;
  oListaReg.FI_5_6_7 :=0 ;
  oListaReg.DOMINGO_TRAB := false;
  oListaReg.REMUN    := False;
  oListaReg.EmFerias    := False;
  //  end
  //  else if Name = 'TabTrabTarefa' then
  olistaREg.ValorEmp  := 0;
  end;

  end;


  function TdmAdoTrab.Zere_Horas_Valores(DataSet: TDataSet): integer;

  var
  oListaReg : TRegAssoc;
  ind, i , ind_tab: integer;
  campo : string;
  begin
  with DataSet as TAdoDataSet do
  begin
  ind := ListaAssociado.IndexOf(FieldbyName('CODCAD').asString);
  if ind = -1 then
  ind := PegAssociadoNovo(FieldbyName('CODCAD').asString,FieldbyName('ADMI').asDateTime);
  oListaReg := TRegAssoc(ListaAssociado.objects[ind]);
  //    if (Name = 'TabTrabMov') or (Name = 'TabTrabNoturno')then
  //    begin
  oListaReg.Diarias := 0;
  oListaReg.Horas50 := 0;
  oListaReg.Horas100 := 0;
  oListaReg.HorasFE := 0;
  oListaReg.DiariasN := 0;
  oListaReg.ValorEmp := 0;

  for i := 1 to 7 do
  oListaReg.DIA[i] := 0;
  for i := 1 to 7 do
  oListaReg.DIA_ANT[i] := 0;

  for i := 1 to 7 do
  oListaReg.DIA_FE_ANT[i] := 0;
  for i := 1 to 7 do
  oListaReg.DIA_FE[i] := 0;

  for i := 1 to 7 do
  oListaReg.HORAS[i] := 0;
  for i := 1 to 7 do
  oListaReg.Compativel[i] := '';
  oListaReg.FI_1_2_3 := 0;
  oListaReg.FI_5_6_7 :=0 ;
  oListaReg.DOMINGO_TRAB := false;
  oListaReg.REMUN    := False;
  oListaReg.EmFerias    := False;
  //  end
  //  else if Name = 'TabTrabTarefa' then
  olistaREg.ValorEmp  := 0;
  end;

  end;

  function Horas_Valores(DataSet: TDataSet): integer;
  var
  oListaReg : TRegAssoc;
  oCodigo : TCLTCodigo;
  ind, i , ind_tab: integer;
  campo : string;
  begin
  with DataSet do
  begin
  ind := dmadotrab.ListaAssociado.IndexOf(FieldbyName('TRAB').asString);
  if ind = -1 then
  ind := dmadotrab.PegAssociadoNovo(FieldbyName('TRAB').asString,FieldByName('ADMI').AsDateTime);
  oListaReg := TRegAssoc(dmadotrab.ListaAssociado.objects[ind]);

  if FieldbyName('TIPOMOV').asString = 'D' then
  begin
  for i := 1 to 7 do
  begin
  campo := 'DIA'+inttostr(i);
  if fieldbyName(campo).isnull or (trim(fieldbyName(campo).asstring) = '') then
  continue;
  ind_tab := dmadotrab.ListaCodigo.IndexOf(fieldbyName(campo).asString);
  if ind_tab = -1 then
  begin
  ShowMessage('Tabela de Codigo Incoerente :'+fieldbyName(campo).asString);
  continue;
  end;
  oCodigo := TCLTCodigo(dmadotrab.ListaCodigo.Objects[ind_tab]);

  if oCodigo.Diarias > 0 then
  begin
  if   fieldbyname('NOTURNO').asstring <> 'X'  then
  begin
  oListaReg.Diarias := oListaReg.Diarias + (oCodigo.Diarias/8);
  oListaReg.DIA[i]  := oListaReg.DIA[i] + oCodigo.Diarias;
  end
  else
  begin
  oListaReg.DiariasN := oListaReg.DiariasN + (oCodigo.Diarias/8);
  oListaReg.DIA[i]  := oListaReg.DIA[i] + oCodigo.Diarias;
  end;
  end
  else
  begin
  if ( trim(oCodigo.INDCod) <> '')   then
  TRegAssoc(dmadotrab.ListaAssociado.Objects[ind]).DIA_FE[i]  := 8;
  end;
  if oCodigo.Horas50 > 0 then
  begin
  oListaReg.Horas50 := oListaReg.Horas50 + oCodigo.Horas50;
  oListaReg.Horas[i]  := oListaReg.Horas[i] + oCodigo.Horas50;
  end;
  if oCodigo.HorasFE > 0 then
  begin
  if ( i = 4)  then
  oListaReg.Horas100 := oListaReg.Horas100 + oCodigo.HorasFE
  else
  oListaReg.HorasFE := oListaReg.HorasFE + oCodigo.HorasFE;
  end;
  if oCodigo.Compati = 'N' then
  oListaReg.Compativel[i] := oCodigo.Compati;
  if oCodigo.INDCod = 'FI' then
  If (campo = 'DIA1') or (campo = 'DIA2') or (campo = 'DIA3') then
  oListaReg.FI_1_2_3 := oListaReg.FI_1_2_3 + 1
  else
  oListaReg.FI_5_6_7 := oListaReg.FI_5_6_7 + 1;
  if (campo = 'DIA4') and (trim(oCodigo.INDCod) = 'R') then
  oListaReg.REMUN := true;
  if (campo = 'DIA4') and (trim(oCodigo.INDCod) = 'X') then
  oListaReg.DOMINGO_TRAB := true;
  end;
  end
  else
  if FieldbyName('TIPOMOV').asString = 'E' then
  oListaReg.ValorEmp := oListaReg.ValorEmp + FieldbyName('VALOR').asCurrency;

  end;


  end;




  function TdmAdoTrab.PegAssociadoNovo(tcod: String;tadmi:TdateTime): integer;
  var
  ind, i : integer;
  oListaReg : TregAssoc;
  begin
  ind := ListaAssociado.IndexOf(tcod);
  if ind = -1 then
  begin
  oListaReg := TRegAssoc.Create;
  oListaReg.Diarias := 0;
  oListaReg.Horas50 := 0;
  oListaReg.Horas100 := 0;
  oListaReg.HorasFE := 0;
  olistaREg.VlrDiaria := 0;
  olistaREg.ValorEmp  := 0;
  for i := 1 to 7 do
  oListaReg.DIA[i] := 0;
  for i := 1 to 7 do
  oListaReg.DIA_ANT[i] := 0;

  for i := 1 to 7 do
  oListaReg.DIA_FE_ANT[i] := 0;
  for i := 1 to 7 do
  oListaReg.DIA_FE[i] := 0;

  for i := 1 to 7 do
  oListaReg.Horas[i] := 0;
  for i := 1 to 7 do
  oListaReg.Compativel[i] := '';
  olistaREg.DomingoTrab_Anterior := false;
  olistaREg.FI_Anterior := false;
  olistaREg.EmFerias := false;
  olistaREg.ADMI :=  tadmi;

  ListaAssociado.AddObject(tcod,oListaReg);
  ind := ListaAssociado.IndexOf(tcod);
  end;
  result := ind;


  end;

}
{procedure TdmAdoTrab.PegSemanaAnterior(ttrab:string);
var
  tblSemanaAnterior: TADODataSet;
  str: string;
begin

  tblSemanaAnterior := TADODataSet.Create(self);
  str := 'SELECT data, cltponto.setor, fazmov, trab, tipomov, num_mod, codser,'
    + ' quant, semana, valor, bl, ok, diaria, dia1, dia2, dia3, dia4, dia5, dia6, dia7, dta_ini,'
    + ' dta_fim, obs, noturno,cltcad.admi  from cltponto,cltcad where ' +
    '(TRAB = ''' + ttrab + ''') AND  (trab = cltcad.CODCAD) ' +
    ' AND DATA = CTOD(''' + formatdateTime('mm/dd/yyyy', (DataSemana - 7)
    ) + ''') ';                                           //ListaAssociado[ind] no lugar de ttrab
  tblSemanaAnterior := DevolveQuery(str, DmAdoFinan.PATH_TRABALHO, '',
    tblSemanaAnterior);

  with tblSemanaAnterior do
    begin
      First;
      while not(Eof = true) do
        begin
          AdoHoras_SemanaAnteriorNovo(tblSemanaAnterior);
          Next;
        end;
      Destroy;
    end;
end;
 }
{

  function Horas_SemanaAnteriorNovo(DataSet: TDataSet):integer;
  var
  DIA : array[5..7] of currency;
  ind,i ,ind_tab: integer;
  campo : string;
  oCodigo : TCLTCodigo;
  tret : boolean;
  oListaReg : TRegAssoc;
  begin
  tret := false;
  with DataSet do
  begin
  ind := dmadotrab.ListaAssociado.IndexOf(FieldbyName('TRAB').asString);
  if ind = -1 then
  begin
  ind := dmadotrab.PegAssociadoNovo(FieldbyName('TRAB').asString,FieldByName('ADMI').asDateTime);
  end;
  oListaReg := TRegAssoc(dmadotrab.ListaAssociado.objects[ind]);

  IF (FieldbyName('DIA5').asString = 'FI') or (FieldbyName('DIA6').asString = 'FI')  or
  (FieldbyName('DIA7').asString = 'FI')  then
  TRegAssoc(dmadotrab.ListaAssociado.Objects[ind]).FI_Anterior := true;
  IF (trim(FieldbyName('DIA4').asString) = 'X') then
  TRegAssoc(dmadotrab.ListaAssociado.Objects[ind]).DomingoTrab_Anterior := true;

  if FieldbyName('TIPOMOV').asString = 'D' then
  begin

  for i := 5 to 7 do
  begin
  campo := 'DIA'+inttostr(i);
  if fieldbyName(campo).isnull then
  begin
  continue;
  end;
  ind_tab := dmadotrab.ListaCodigo.IndexOf(fieldbyName(campo).asString);
  if ind_tab = -1 then
  begin
  ShowMessage('SemanaAnterior.Tabela de Codigo Incoerente :'+fieldbyName(campo).asString);
  continue;
  end;
  oCodigo := TCLTCodigo(dmadotrab.ListaCodigo.Objects[ind_tab]);

  if oCodigo.Diarias > 0 then
  begin
  TRegAssoc(dmadotrab.ListaAssociado.Objects[ind]).DIA_ANT[i]  := TRegAssoc(dmadotrab.ListaAssociado.Objects[ind]).DIA_ANT[i] + oCodigo.Diarias;
  end
  else
  begin
  //  if (oCodigo.INDCod = 'FE') then
  //     TRegAssoc(ListaAssociado.Objects[ind]).EmFerias := true;
  if (trim(oCodigo.INDCod) <> '')   then
  TRegAssoc(dmadotrab.ListaAssociado.Objects[ind]).DIA_FE_ANT[i]  := 8;
  end;

  end;
  end;
  end;
  end;

}

{ function TFrmFiltroTrab.InclusaoNoBrowse(DataSet:TDataSet): TList;
  var
  Bmark : TBookMark;
  oFiltro : TAdoFiltro;
  i : integer;
  tret : boolean;
  onovoDados : TListaNovos;
  begin
  result := Tlist.Create;
  with Dataset as TTable1 do
  begin
  DisableControls;
  BMark := GetBookMark;
  end;
  oFiltro := TFiltro.Create(self);
  with oFiltro do
  begin
  oTable.Name := 'TabTrabCad';
  oTable.Aclone(TTable1(tblTrabCad));
  ListRecord.Clear;
  normal := false;
  end;

  with tblTRabCad do
  begin
  if active = false then active := true;
  if indexname <> 'ICLTC2' then
  begin   //
  indexname := 'ICLTC2';
  IndexDefs.Update;
  end;
  first;
  while not(Eof = true)  do
  begin
  if ListaAssociado.IndexOf(FieldbyName('CODCAD').asString) <> -1 then
  begin
  next;
  continue;
  end;
  if not fieldbyName('DEMI').isNull then
  if (fieldbyName('DEMI').asDateTime <= dtdata1.date) then
  begin
  next;
  continue;
  end;
  if not fieldbyName('PRAZO').isNull then
  if fieldbyName('PRAZO').asDateTime < dtdata1.date then
  begin
  next;
  continue;
  end;
  if not fieldbyName('ADMI').isNull then
  if fieldbyName('ADMI').asDateTime > (dtdata1.date + 6) then
  begin
  next;
  continue;
  end;
  tret := true;
  if oPesquisa.Pagina['Cadastro'] <> nil then
  with oPesquisa.Pagina['Cadastro']   do
  begin
  for i := 0 to NumLinhas - 1 do
  begin
  if checked[i] and (variavel[i,0] <> '') then
  begin
  if funcao[i] <> nil then
  tret := ffuncao_filtro(Funcao[i])(oPesquisa.Pagina['Cadastro'],i,tblTRabCad)
  else
  tret := TesteIgualdade(variavel[i,0],Campo[i],tblTRabCad);
  end;
  if tret = false then break;
  end;
  end;
  if tret = false then
  begin
  next;
  continue;
  end;
  oFiltro.ListRecord.Add(pointer(recno));
  next;
  end;
  end;

  if oFiltro.ListRecord.count > 0 then
  begin
  onovoDados := TListaNovos.Create(self);
  onovoDados.cabecalhos.add('Lista de Trabalhadores');
  onovoDados.cabecalhos.add('Codigo');
  onovoDados.cabecalhos.add('Nome');
  onovoDados.cabecalhos.add('Setor');
  onovoDados.campos.Add('CODCAD');
  onovoDados.campos.Add('NomeCAD');
  onovoDados.campos.Add('SETOR');
  result := onovodados.PegDadoFiltro(oFiltro);
  onovoDados.Destroy;
  end
  else
  ShowMessage('Inexiste novos Trabalhadores para inclusao');

  with Dataset as TTable1 do
  begin
  EnableControls;
  GotoBookMark(BMark);
  FreeBookMark(BMark);
  end;
  oFiltro.Destroy;

  end;



  Function TFrmFiltroTrab.PegDadoFiltro(var oFiltro:TFiltro):TList;
  var
  //objReg : TObjReg;
  tRecno : LongInt;
  ent_sai, i : integer;

  Form : TForm;
  oDbGrid : TDbGrid;
  oDataSource : TDataSource;
  Inicio : TPoint;
  velhocursor : TCursor;
  begin
  result := TList.Create;
  result.Clear;
  if oFiltro.ListRecord.Count < 1 then exit;
  inicio := self.ClientOrigin; // o parent é tabshet
  oDataSource := TDataSource.Create(self);
  Application.CreateForm(TFrmPadraoOk,Form);
  with Form do
  begin
  Align := alnone;
  ClientWidth := 450;
  ClientHeight := 320;
  Left := inicio.x + 50;
  Top  := inicio.y+ 50;
  end;

  oDataSource.DataSet := oFiltro.oTable;

  oDBGrid := TDBGrid.Create(self);
  oDbGrid.Parent := form;

  with oDbGrid do
  begin
  width := Form.ClientWidth - 50;
  Height := Form.ClientHeight - 100;
  Align := alTop;
  Left := 0;
  DataSource := oDataSource;
  taborder := 0;
  readonly := true;
  end;
  oDbGrid.Options := oDbGrid.Options + [dgMultiSelect,dgRowSelect] - [dgTabs];
  ofiltro.DbGrid := oDbGrid;
  oDBGrid.SelectedRows.Clear;

  oFiltro.Campos.AddValores('CODCAD','Codigo',6,false,0);
  oFiltro.Campos.AddValores('NOMECAD','Descritivo' ,50,false,0);
  oFiltro.Campos.AddValores('SETOR','Setor' ,6,false,0);


  //form.onActivate := FormActivate;

  with oFiltro do
  begin
  if oTable.active = false then oTable.active := true;
  normal := false;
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
  //  oDataSource.DataSet := oFiltro.oTable;

  oFiltro.ConfigureDBGrid;
  with oDBGrid do
  begin
  Left :=  ((oDBGrid.parent.width - width) div 2) - 1;
  end;

  if Form.ShowModal = mrOK then
  begin
  with oDBGrid.DataSource.DataSet do
  for i:= 0 to odbGrid.SelectedRows.Count - 1 do
  begin
  GotoBookmark(pointer(oDBGrid.SelectedRows.Items[i]));
  result.Add(Pointer(odbGrid.DataSource.DataSet.recno));
  end;
  end
  else
  result.Clear;
  oDataSource.Destroy;
  oDBGrid.Destroy;
  Form.Destroy;

  //finally
  //Screen.Cursor := VelhoCursor;
  end;

}

{
  function TdmAdoTrab.PegAssociado(tcod: String): integer;
  var
  ind, i : integer;
  oListaReg : TregAssoc;
  begin
  ind := ListaAssociado.IndexOf(tcod);
  if ind = -1 then
  begin
  oListaReg := TRegAssoc.Create;
  oListaReg.Diarias := 0;
  oListaReg.Horas50 := 0;
  oListaReg.Horas100 := 0;
  oListaReg.HorasFE := 0;
  olistaREg.VlrDiaria := 0;
  olistaREg.ValorEmp  := 0;
  for i := 1 to 7 do
  oListaReg.DIA[i] := 0;
  for i := 1 to 7 do
  oListaReg.Horas[i] := 0;
  for i := 1 to 7 do
  oListaReg.Compativel[i] := '';
  olistaREg.DomingoTrab_Anterior := false;
  olistaREg.FI_Anterior := false;

  ListaAssociado.AddObject(tcod,oListaReg);
  ind := ListaAssociado.IndexOf(tcod);
  PegSemanaAnterior(ind);
  end;
  result := ind;


  end; }

end.

{
  thread in Delphi
  http://delphi.about.com/od/kbthread/a/query_threading.htm

  ordenar por coluna
  http://delphi.about.com/od/usedbvcl/l/aa042203a.htm
  procedure TForm1.DBGrid1TitleClick(Column: TColumn);
  {$J+
  const PreviousColumnIndex : integer = -1;
  {$J-
  begin
  if DBGrid1.DataSource.DataSet is TCustomADODataSet then
  with TCustomADODataSet(DBGrid1.DataSource.DataSet) do
  begin
  try
  DBGrid1.Columns[PreviousColumnIndex].title.Font.Style :=
  DBGrid1.Columns[PreviousColumnIndex].title.Font.Style - [fsBold];
  except
  end;

  Column.title.Font.Style :=
  Column.title.Font.Style + [fsBold];
  PreviousColumnIndex := Column.Index;

  if (Pos(Column.Field.FieldName, Sort) = 1)
  and (Pos(' DESC', Sort)= 0) then
  Sort := Column.Field.FieldName + ' DESC'
  else
  Sort := Column.Field.FieldName + ' ASC';
  end;
  end;

}
