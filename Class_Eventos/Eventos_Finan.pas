unit Eventos_Finan;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, ComCtrls, ExtCtrls, Db, DBctrls, DBGrids, System.JSon, funcoes_obj,
  variants, ntableAdo, funcoes_estoque,
  ADODB, criteriaclass, OleDB, funcoes_uti, Datasnap.Provider,
  Datasnap.DBClient, estoque_atualiza, funcoes_ClassApi,
  Data.DBXDataSnap, //IndyPeerImpl,
  Data.DBXCommon, Data.SqlExpr, DBXJSON;

{
  This is the difference between a "procedure" and a "procedure of object"

  The OnClick is defined as a TNotifyEvent:

  type TNotifyEvent = procedure(Sender: TObject) of object;
  You cannot assign a procedure to the OnClick as it is the wrong type. It needs to be a procedure of object.
}
type
  TFinancMethodo = class
  public
    class procedure tblMovFinBeforePost(DataSet: TDataSet);
    class procedure tblMovFinAfterCancel(DataSet: TDataSet);
    class procedure tblMovFinBeforeCancel(DataSet: TDataSet);
    class procedure tblMovFinBeforeDelete(DataSet: TDataSet);
    class procedure tblCtaCentroBeforePost(DataSet: TDataSet);
    class procedure tblCtaCentroBeforeDelete(DataSet: TDataSet);
    class procedure tblMestreMovFinOnNewRecord(DataSet: TDataSet);
    class procedure tblDet2MovFinOnNewRecord(DataSet: TDataSet);
    class procedure tblDet1MovFinOnNewRecord(DataSet: TDataSet);
    class procedure tblDetCentroOnNewRecord(DataSet: TDataSet);
    class procedure tblDetEstOnNewRecord(DataSet: TDataSet);
    class procedure tblCentroDBCRBeforeDelete(DataSet: TDataSet);
    class procedure tblCentroDBCRBeforePost(DataSet: TDataSet);
    class procedure tblVendasBeforePost(DataSet: TDataSet);
    class procedure tblVendasonNewRecord(DataSet: TDataSet);
    class procedure MovestAfterPost(DataSet: TDataSet);
  end;

  TFinancFiltro = class
  public
    class procedure FiltrosDetalhes(DataSet: TDataSet);
    class procedure DiversosFiltros(DataSet: TDataSet);
    class procedure VerifiqueEdicao(DataSet: TDataSet);
    // beforeScrool do meSTRE
    class procedure FiltroCentros(DataSet: TDataSet); //
    class function FiltrosDetalhesMandamNoMestre(detal1, detal2, centro: string;
      DataSet: TDataSet): boolean;
    class procedure FiltroMestre(tdata1, tdata2: TDateTime);
    class procedure FiltroFinan(tdata1, tdata2: TDateTime);
    class procedure FiltroDbCR(tdata1, tdata2: TDateTime);

  end;

    EAlgumaExcecao = class(Exception);


function DesfazVinculoPGRC(DataSet: TDataSet): boolean;
function DesfazVinculoCentros(DataSet: TDataSet): boolean;

function Trig_INC_PgRC(DataSet: TDataSet): boolean;
// function RunThread(SqlParam: TStrings; oListAdoData: TList;
// oSqlString: TStrings; ouddiretorio: TStrings): TFinanThread;
function Pre_Inc_Mestre(DataSet: TDataSet): boolean;
function Pre_Inc_Det1(DataSet: TDataSet): boolean;
function Pre_Inc_Det2(DataSet: TDataSet): boolean;
function Pre_Inc_Finan(DataSet: TDataSet): boolean;
function Trig_EXC_PgRC(DataSet: TDataSet): boolean;
function Peg_MovEst(tmestre: integer): boolean;
function Peg_CtaCentro(tmestre: integer): boolean;

function EstaVinculado(DataSet: TDataSet): boolean;
// cme dos produtos comprados almoxarifado
// procedure PonhaCustoMedio(DataSet: TDataSet);

function ConstruaTabelaVirtual(DataSet: TDataSet; adoCriado: TadoDataset)
  : TadoDataset;
function CopiaDados(origem: TadoDataset; destino: TadoDataset): TadoDataset;

implementation

uses adoParsept, MetodoExposto, funcoes_server, u_dmadofinan;

function ConstruaTabelaVirtual(DataSet: TDataSet; adoCriado: TadoDataset)
  : TadoDataset;
var
  i: integer;
begin

  // adoAtividade := TADODataSet.Create(self);
  adoCriado.Recordset := nil;
  adoCriado.FieldDefs.Clear;
  adoCriado.Fields.Clear;
  for i := 0 to DataSet.FieldDefs.Count - 1 do
  begin
    adoCriado.FieldDefs.Add(DataSet.FieldDefs[i].Name,
      DataSet.FieldDefs[i].DataType, DataSet.FieldDefs[i].Size);

  end;
  // acrescentei ID para permitir a exclusao...
  adoCriado.CreateDataSet;
  result := adoCriado;
end;

function CopiaDados(origem: TadoDataset; destino: TadoDataset): TadoDataset;
var
  i: integer;
begin
  // destino.Recordset := nil;
  // destino.CreateDataSet;
  // while (destino.RecordCount > 0) do
  // destino.Delete;
  while not origem.eof do
  begin
    destino.Insert;
    for i := 0 to origem.FieldCount - 1 do
    begin
      if (destino.FieldDefs.IndexOf(origem.Fields[i].DisplayName) < 0) then
        continue;
      if (origem.Fields[i].FieldKind = fkdata) then
      begin
        if (origem.Fields[i].DataType = ftString) then
          destino.FieldByName(origem.Fields[i].DisplayName).asString :=
            origem.Fields[i].asString
        else
          destino.FieldByName(origem.Fields[i].DisplayName).Value :=
            origem.Fields[i].Value;
      end;
    end;
    destino.Post;
    origem.Next;
  end;
  result := destino;
end;

class procedure TFinancMethodo.MovestAfterPost(DataSet: TDataSet);
var
  oestoqueatual: TAtualizaEstoqueServer;
  bMark: TBytes;
  SQLString, str, mov_id: string;
  velhoCursor: TCursor;
  oAtualEstoque: TAtualizaEstoque;
begin
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  oestoqueatual := TAtualizaEstoqueServer.Create(nil);
  try
    oAtualEstoque := TAtualizaEstoque.Create(nil);
    oAtualEstoque.AtualizeItem(DataSet.FieldByName('COD').asString,
      DataSet.FieldByName('DATA').asDatetime, Date(), 0);
    //
    // oestoqueatual.Jato_AtualizePeriodo(DataSet.FieldByName('DATA').AsDateTime, Date(),
    // dmadofinan.UD_MAPCLIENTE,2,DataSet.FieldByName('COD').AsString); // Jato_AtualizeItem
  except
  end;

  mov_id := dmadoFinan.oMEstre.oTable.FieldByName('MOV_ID').asString;
  if (mov_id = '') then
    mov_id := 'null';
  dmadoFinan.oDetalheEst.oTable.DisableControls;
  SQLString := ' (MOV_ID = ' + mov_id + ') ';
  str := 'SElect * from MOVEST where ' + SQLString + ' order by data';
  dmadoFinan.oDetalheEst.oTable := DevolveQuery(str, dmadoFinan.PATH_ESCRITOR,
    '', dmadoFinan.oDetalheEst.oTable);
  dmadoFinan.oDetalheEst.oTable.EnableControls;
  Screen.Cursor := velhoCursor;
end;

class procedure TFinancMethodo.tblCtaCentroBeforePost(DataSet: TDataSet);
var
  serverclass: TServerMethods1Client;
  jsonarray: TJsonArray;
  str: string;
begin
  with dmadoFinan do
  begin
    if (not DesligueConfirma) then
    begin
      with DataSet do
      begin
        if Name = 'DMOVEST' then
        begin
          if (FieldByName('DEPOSITO').asString = '') or
            (FieldByName('SETOR').asString = '') then
          begin
            ShowMessage('Preencha. Campos Incompletos');
            Abort;
          end;
        end
        else if Name = 'DCTACENTR' then
        begin
          if (FieldByName('CODSER').asString = '') or
            (FieldByName('NUM_MOD').asString = '') or
            (FieldByName('SETOR').asString = '') or
            (FieldByName('GLEBA').asString = '') or
            (FieldByName('ICODSER').asString = '') then
          begin
            ShowMessage('Preencha. Campos Incompletos');
            Abort;
          end;
        end;
      end;
      if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
        = mrYes) then
      begin
        DataSet.Cancel;
        Abort;
      end;
    end;
    if (oMEstre.oTable.eof and oMEstre.oTable.Bof) then
    begin
      Abort;
    end;
    if DataSet.State in [dsInsert, dsEdit] then
      with DataSet do
      begin

        if (FieldByName('VALOR').asFloat = 0) then
        begin
          ShowMessage('Valor Nao Pode Ser Nulo');
          DataSet.Cancel;
          Abort;
        end;
        if FieldByName('DOC').asString = '' then
          FieldByName('DOC').asString := oMEstre.oTable.FieldByName
            ('DOC_FISC').asString;
        if DataSet.State in [dsInsert] then
          FieldByName('MOV_ID').AsInteger := oMEstre.oTable.FieldByName
            ('MOV_ID').AsInteger;
        if Name = 'DCTACENTR' then
        begin
          if (FieldByName('DATA').asDatetime = DataVazia()) then
            FieldByName('DATA').asDatetime := oMEstre.oTable.FieldByName('DATA')
              .asDatetime;
          if TipoConta = 2 then
            FieldByName('DBCR').asString := 'C'
          else
            FieldByName('DBCR').asString := 'D';
        end
        else if Name = 'DMOVEST' then
        begin
          FieldByName('FORN').asString := oMEstre.oTable.FieldByName
            ('EMISSOR').asString;
          // irá depender de um decisão se permite ou não que a data de entrada seja diferente da n.f.
          if (FieldByName('DATAC').asDatetime <> DataVazia()) then
            FieldByName('DATA').asDatetime := FieldByName('DATAC').asDatetime
          else
            FieldByName('DATA').asDatetime := oMEstre.oTable.FieldByName('DATA')
              .asDatetime;

          if DataSet.State in [dsInsert] then
          begin
            FieldByName('TIPO').asString := 'E';

          end;
          // PonhaCustoMedio(DataSet);

        end;
        // inclusao e alteração no servidor..
        GraveRegistro(DataSet, dmadoFinan.PATH_ESCRITOR, Copy(DataSet.Name, 2));
      end;
  end;
end;

class procedure TFinancMethodo.tblVendasBeforePost(DataSet: TDataSet);
  function UltimoContrato(tsafra, tprod: string): string;
  var
    serverclass: TServerMethods1Client;

    arrayjson: TJsonArray;
    str: string;
    tcod: string;

  begin
    with dmadoFinan do
    begin
      str := 'SELECT MAX(CONT) FROM VENDAS WHERE (SAFRA = ''' + tsafra +
        ''') AND (PROD = ''' + tprod + ''')';

      if (dmadoFinan.UD_APIMODO) then
      begin

        arrayjson := API_SingleLineValues(str, 1);
        tcod := '  1';
        if (arrayjson.Size > 0) then
        begin
          tcod := arrayjson.Get(0).Value;

        {  try
            tcod := inttostr(StrtoInt(trim(tcod)) + 1);
            tcod := Complete(trim(tcod), 3);
          except
            tcod := '  1';
          end;}
          if not((tcod = '') or (tcod = 'null')) then
          begin
            tcod := inttostr(StrtoInt(trim(tcod)) + 1);
            tcod := Complete(trim(tcod), 3);
          end
          else
              tcod := '  1';

        end;
      end
      else
      begin

        //if (not SQLConnection1.Connected) then
         // SQLConnection1.Connected := true;
        //serverclass := TServerMethods1Client.Create
          //(SQLConnection1.DBXConnection);
        arrayjson := GenericoPesquisaCampo(str, dmadoFinan.PATH_ESCRITOR);

        tcod := '  1';
        if (arrayjson.Size > 0) then
        begin
          tcod := arrayjson.Get(0).Value;
          if (tcod <> '') then
          begin
            tcod := inttostr(StrtoInt(trim(tcod)) + 1);
            tcod := Complete(trim(tcod), 3);
          end
          else
            tcod := '  1';
        end;
      end;
      result := tcod;

    end;

  end;

var
  serverclass: TServerMethods1Client;
  jsonarray: TJsonArray;
  str: string;
begin
  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;
  with dmadoFinan do
  begin
    if (oMEstre.oTable.eof and oMEstre.oTable.Bof) then
    begin
      Abort;
    end;
    if DataSet.State in [dsInsert, dsEdit] then
      with DataSet do
      begin
        if (FieldByName('VALOR').asFloat = 0) then
        begin
          ShowMessage('Valor Nao Pode Ser Nulo');
          DataSet.Cancel;
          Abort;
        end;
        if (FieldByName('QUANT').asFloat = 0) then
        begin
          ShowMessage('Quantidade Nao Pode Ser Nulo');
          DataSet.Cancel;
          Abort;
        end;
        FieldByName('DOC').asString := oMEstre.oTable.FieldByName
          ('DOC_FISC').asString;
        FieldByName('DATA').asDatetime := oMEstre.oTable.FieldByName('DATA')
          .asDatetime;
        // FieldbyName('FIRMA').asString := oMestre.oTable.FieldbyName('EMISSOR').asString;
        if DataSet.State in [dsInsert] then
          FieldByName('MOV_ID').AsInteger := oMEstre.oTable.FieldByName
            ('MOV_ID').AsInteger;
        if (FieldByName('CONT').asString = '') then
          FieldByName('CONT').asString :=
            UltimoContrato(FieldByName('SAFRA').asString,
            FieldByName('PROD').asString);
        if (FieldByName('CONT').asString = '') then
        begin
          ShowMessage('Ordem não Numerada.Cancelado');
          DataSet.Cancel;
          Abort;
        end;
        FieldByName('PRECO').asFloat :=
          ptRound((FieldByName('VALOR').asFloat / FieldByName('QUANT')
          .asFloat), 4);

        if DataSet.State in [dsInsert] then
        begin

          if (dmadoFinan.UD_APIMODO) then
          begin
            jsonarray := API_SingleLineValues
              ('SELECT MAX(OUTRO_ID),MAX(VENDAS_ID) FROM VENDAS', 1);
            if (jsonarray.Size > 0) then
            begin
              FieldByName('OUTRO_ID').AsInteger :=
                StrtoInt(jsonarray.Get(0).Value) + 1;
              FieldByName('VENDAS_ID').AsInteger :=
                StrtoInt(jsonarray.Get(1).Value) + 1;
            end
            else
            begin
              FieldByName('OUTRO_ID').AsInteger := 1;
              FieldByName('VENDAS_ID').AsInteger := 1;
            end;

          end
          else
          begin
            if (not SQLConnection1.Connected) then
              SQLConnection1.Connected := true;
            serverclass := TServerMethods1Client.Create
              (SQLConnection1.DBXConnection);
            jsonarray := serverclass.MaxIds(dmadoFinan.UD_SERVER +
              PATH_ESCRITOR, 'SELECT MAX(OUTRO_ID) FROM VENDAS', '');

            if (jsonarray.Size > 0) then
            begin
              FieldByName('OUTRO_ID').AsInteger :=
                StrtoInt(jsonarray.Get(0).Value) + 1;
            end
            else
            begin
              FieldByName('OUTRO_ID').AsInteger := 1;
            end;

          end;
        end;

        GraveRegistro(DataSet, dmadoFinan.PATH_ESCRITOR, Copy(DataSet.Name, 2));
      end;

  end;

end;

class procedure TFinancMethodo.tblVendasonNewRecord(DataSet: TDataSet);
begin
  with dmadoFinan do
  begin

    DataSet.FieldByName('SAFRA').asString :=
      FormatDateTime('yyyy', oMEstre.oTable.FieldByName('DATA').asDatetime);
    DataSet.FieldByName('FIRMA').asString := oMEstre.oTable.FieldByName
      ('EMISSOR').asString;
  end;
end;

class procedure TFinancMethodo.tblCtaCentroBeforeDelete(DataSet: TDataSet);
var
  servrclass: TServerMethods1Client;
  jsonarray: TJsonArray;
  str: string;
  tdatamovest: Tdate;
  codmovest: string;
  oestoqueatual: TAtualizaEstoqueServer;
  oquery: TadoDataset;
begin
  with dmadoFinan do
  begin
    if (not DesligueConfirma) then
    begin
      if not(MessageDlg('Confirma Exclusão?', mtConfirmation, [mbYes, mbNo], 0)
        = mrYes) then
      begin
        Abort;
      end;
    end;
    if DataSet.Name = 'DCTACENTR' then
    begin
      FuncaoSub(oDetalheCentro.Campos, DataSet, false);
      oDetalheCentro.ColocaTotal;
    end;
    if DataSet.Name = 'DMOVEST' then
    begin
      FuncaoSub(oDetalheEst.Campos, DataSet, false);
      oDetalheEst.ColocaTotal;
      tdatamovest := DataSet.FieldByName('DATA').asDatetime;
      codmovest := DataSet.FieldByName('COD').asString;
    end;
    if uppercase(DataSet.Name) = 'DVENDAS' then
    begin
      FuncaoSub(oVendas.Campos, DataSet, false);
      oVendas.ColocaTotal;
    end;
    DeleteRegistro(DataSet, dmadoFinan.PATH_ESCRITOR, Copy(DataSet.Name, 2));
    if DataSet.Name = 'DMOVEST' then
    begin
      str := 'SELECT  MAX(data) as ultimacompra ' + // cod, deposito, setor,
        ' FROM MOVEST WHERE (tipo = ''E'') AND (tipo2 = '''') AND ' + ' (COD = '
        + QuotedStr(DataSet.FieldByName('COD').asString) + ') AND ' +
        ' (data < ctod(' + QuotedStr(FormatDateTime('mm/dd/yyyy',
        tdatamovest)) + ')) ';
      oquery := TadoDataset.Create(nil);
      oquery := DevolveQuery(str, dmadoFinan.PATH_TRABALHO, '', oquery);
      if (oquery.RecordCount > 0) then
      begin
        tdatamovest := oquery.FieldByName('ultimacompra').asDatetime;
      end;
      oquery.Destroy;
      oestoqueatual := TAtualizaEstoqueServer.Create(nil);
      try
        oestoqueatual.Jato_AtualizePeriodo(tdatamovest, Date(),
          dmadoFinan.UD_MAPCLIENTE, 0, codmovest); // Jato_AtualizeItem
      except
      end;
    end;

  end;
end;

class procedure TFinancMethodo.tblCentroDBCRBeforePost(DataSet: TDataSet);
var
  serverclass: TServerMethods1Client;
  jsonarray: TJsonArray;
  str: string;
begin
  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;
  if DataSet.State in [dsInsert] then
  begin
    if uppercase(DataSet.Name) = 'BCTACENTR' then
      DataSet.FieldByName('DBCR').asString := 'D'
    else
      DataSet.FieldByName('DBCR').asString := 'C';
  end;
  GraveRegistro(DataSet, dmadoFinan.PATH_ESCRITOR, Copy(DataSet.Name, 2));

end;

class procedure TFinancMethodo.tblCentroDBCRBeforeDelete(DataSet: TDataSet);
var
  serverclass: TServerMethods1Client;
  jsonarray: TJsonArray;
  str: string;

begin
  with dmadoFinan do
  begin
    if not(MessageDlg('Confirma Exclusão?', mtConfirmation, [mbYes, mbNo], 0)
      = mrYes) then
    begin
      // DataSet.Cancel;
      Abort;
    end;
    if uppercase(DataSet.Name) = 'BCTACENTR' then
    begin
      FuncaoSub(oDebito.Campos, DataSet, false);
      oDebito.ColocaTotal;
    end;
    if uppercase(DataSet.Name) = 'RCTACENTR' then
    begin
      FuncaoSub(oCredito.Campos, DataSet, false);
      oCredito.ColocaTotal;
    end;
    DeleteRegistro(DataSet, dmadoFinan.PATH_ESCRITOR, Copy(DataSet.Name, 2));
  end;
end;

class procedure TFinancMethodo.tblMovFinBeforePost(DataSet: TDataSet);
var
  AdoCommand: TAdoCommand;
  serverclass: TServerMethods1Client;
  str: string;
  arayvalue: TJsonValue;
begin
  // with Dmadofinan do
  // begin
  if (not dmadoFinan.DesligueConfirma) then
    if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
      = mrYes) then
    begin
      DataSet.Cancel;
      Abort;
    end;
  if not Trig_INC_PgRC(DataSet) then
    Abort;
  if (DataSet as TDataSet).Name = 'MMOV_PGRC' then
    if not Pre_Inc_Mestre(DataSet) then
      Abort;
  if (DataSet as TDataSet).Name = 'DMOV_FIN' then
    if not Pre_Inc_Det1(DataSet) then
      Abort;
  if (DataSet as TDataSet).Name = 'DMOV_APRO' then
    if not Pre_Inc_Det2(DataSet) then
      Abort;

  if ((DataSet as TDataSet).Name = 'RMOV_FIN') or
    ((DataSet as TDataSet).Name = 'PMOV_FIN') then
    if not Pre_Inc_Finan(DataSet) then
      Abort;

  // end;
  GraveRegistro(DataSet, dmadoFinan.PATH_ESCRITOR, Copy(DataSet.Name, 2));
end;

class procedure TFinancMethodo.tblMovFinBeforeDelete(DataSet: TDataSet);
var
  serverclass: TServerMethods1Client;
  jsonarray: TJsonArray;
  str: string;
  mov_id: integer;
  qrENF: TadoDataset;
begin
  mov_id := 0;
  with dmadoFinan do
  begin
    if (not DesligueConfirma) then
      if not(MessageDlg('Confirma Exclusão?', mtConfirmation, [mbYes, mbNo], 0)
        = mrYes) then
      begin
        Abort;
      end;

    if (DataSet).Name = 'MMOV_PGRC' then
    begin
      if not Trig_EXC_PgRC(DataSet) then
        Abort;
      mov_id := DataSet.FieldByName('MOV_ID').AsInteger;
      FuncaoSub(oMEstre.Campos, DataSet, false);
      oMEstre.ColocaTotal;
    end
    else if DataSet.Name = 'DMOV_FIN' then
    begin
      FuncaoSub(oDetalhe1.Campos, DataSet, true);
      oDetalhe1.ColocaTotal;
    end
    else if DataSet.Name = 'DMOV_APRO' then
    begin
      FuncaoSub(ODetalhe2.Campos, DataSet, true);
      ODetalhe2.ColocaTotal;
    end
    else if DataSet.Name = 'RMOV_FIN' then
    begin
      FuncaoSub(oReceber.Campos, DataSet, true);
      oReceber.ColocaTotal;
    end
    else if DataSet.Name = 'PMOV_FIN' then
    begin
      FuncaoSub(oPagar.Campos, DataSet, true);
      oPagar.ColocaTotal;
    end;

    DeleteRegistro(DataSet, dmadoFinan.PATH_ESCRITOR, Copy(DataSet.Name, 2));
    if (mov_id <> 0) then
    begin
      qrENF := TadoDataset.Create(nil);
      qrENF := DevolveQuery('SELECT * FROM NF_REFER where mov_id = ' +
        inttostr(mov_id), dmadoFinan.PATH_ESCRITOR, '', qrENF);
      if qrENF.RecordCount > 0 then
      begin
        DeleteRegistro(qrENF, dmadoFinan.PATH_ESCRITOR, 'NF_REFER');
      end;
      qrENF.Destroy;
    end;

  end;
end;

class procedure TFinancMethodo.tblMovFinAfterCancel(DataSet: TDataSet);
begin
  with dmadoFinan do
  begin
    if DataSet.Name = 'MMOV_PGRC' then
    begin
      FuncaoSoma(oMEstre.Campos, DataSet, false);
      exit;
    end;

    if (DataSet).Name = 'DMOV_FIN' then
    begin
      FuncaoSoma(oDetalhe1.Campos, DataSet, true);
      exit;
    end;
    if (DataSet).Name = 'DMOV_APRO' then
    begin
      FuncaoSoma(ODetalhe2.Campos, DataSet, true);
      exit;
    end;
    if (DataSet).Name = 'DCTACENTR' then
    begin
      FuncaoSoma(oDetalheCentro.Campos, DataSet, true);
      exit;
    end;
    if (DataSet).Name = 'DMOVEST' then
    begin
      FuncaoSoma(oDetalheEst.Campos, DataSet, true);
      exit;
    end;
    if (DataSet).Name = 'RMOV_FIN' then
    begin
      FuncaoSoma(oReceber.Campos, DataSet, true);
      exit;
    end;
    if (DataSet).Name = 'PMOV_FIN' then
    begin
      FuncaoSoma(oPagar.Campos, DataSet, true);
      exit;
    end;
    if (DataSet).Name = 'BCTACENTR' then
    begin
      FuncaoSoma(oDebito.Campos, DataSet, true);
      exit;
    end;
    if (DataSet).Name = 'RCTACENTR' then
    begin
      FuncaoSoma(oCredito.Campos, DataSet, true);
      exit;
    end;
    if uppercase((DataSet).Name) = 'DVENDAS' then
    begin
      FuncaoSoma(oVendas.Campos, DataSet, true);
      exit;
    end;

  end;
end;

class procedure TFinancMethodo.tblMovFinBeforeCancel(DataSet: TDataSet);
begin
  with dmadoFinan do
  begin
    if DataSet.State in [dsInsert] then
      (DataSet).AfterCancel := nil
    else
      (DataSet).AfterCancel := tblMovFinAfterCancel;
    if (DataSet).Name = 'MMOV_PGRC' then
      FuncaoSub(oMEstre.Campos, DataSet, false);
    if (DataSet).Name = 'DMOV_FIN' then
      FuncaoSub(oDetalhe1.Campos, DataSet, true);
    if (DataSet).Name = 'DMOV_APRO' then
      FuncaoSub(ODetalhe2.Campos, DataSet, true);
    if (DataSet).Name = 'DCTACENTR' then
      FuncaoSub(oDetalheCentro.Campos, DataSet, true);
    if (DataSet).Name = 'DMOVEST' then
      FuncaoSub(oDetalheEst.Campos, DataSet, true);
    if (DataSet).Name = 'RMOV_FIN' then
      FuncaoSub(oReceber.Campos, DataSet, true);
    if (DataSet).Name = 'PMOV_FIN' then
      FuncaoSub(oPagar.Campos, DataSet, true);
    if (DataSet).Name = 'BCTACENTR' then
      FuncaoSub(oDebito.Campos, DataSet, true);
    if (DataSet).Name = 'RCTACENTR' then
      FuncaoSub(oCredito.Campos, DataSet, true);
    if uppercase((DataSet).Name) = 'DVENDAS' then
    begin
      FuncaoSub(oVendas.Campos, DataSet, true);
      exit;
    end;
  end;

end;

class procedure TFinancMethodo.tblMestreMovFinOnNewRecord(DataSet: TDataSet);
begin
  with DataSet do
  begin
    FieldByName('DATA').asDatetime := Date();
  end;
end;

class procedure TFinancMethodo.tblDet2MovFinOnNewRecord(DataSet: TDataSet);
begin
  with DataSet do
  begin
    FieldByName('DATA').asDatetime := dmadoFinan.oMEstre.oTable.FieldByName
      ('DATA').asDatetime;
  end;
end;

class procedure TFinancMethodo.tblDet1MovFinOnNewRecord(DataSet: TDataSet);
begin
  with DataSet do
  begin
    if dmadoFinan.TipoConta = 1 then
    begin
      FieldByName('FORN').asString :=
        Ache_Descricao(dmadoFinan.oMEstre.oTable.FieldByName('EMISSOR')
        .asString);
      FieldByName('CREDITO').asString := '00';
    end
    else
    begin
      FieldByName('DEBITO').asString := '00';
    end;
  end;
end;

class procedure TFinancMethodo.tblDetCentroOnNewRecord(DataSet: TDataSet);
begin
  with DataSet do
  begin
    FieldByName('DATA').asDatetime := dmadoFinan.oMEstre.oTable.FieldByName
      ('DATA').asDatetime;
  end;
end;

class procedure TFinancMethodo.tblDetEstOnNewRecord(DataSet: TDataSet);
begin
  with DataSet do
  begin
    FieldByName('DATAC').asDatetime := dmadoFinan.oMEstre.oTable.FieldByName
      ('DATA').asDatetime;
  end;
end;

/// /////////////////Filtros
///
///

class procedure TFinancFiltro.DiversosFiltros(DataSet: TDataSet);
var
  tmestre: integer;
begin

  tmestre := DataSet.FieldByName('MOV_ID').AsInteger;
  FiltrosDetalhes(DataSet);
  FiltroCentros(DataSet);
end;

class procedure TFinancFiltro.FiltrosDetalhes(DataSet: TDataSet);
var
  i: integer;
  sqlperiodo, str, datastring, SQLString: string;
  mov_id: string;
begin
  with dmadoFinan do
  begin
    with oDetalhe1 do
    begin
      oTable.DisableControls;
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          Campos.Total[i] := 0;
    end;
    with ODetalhe2 do
    begin
      oTable.DisableControls;
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          Campos.Total[i] := 0;
    end;

    sqlperiodo := '';

    mov_id := DataSet.FieldByName('MOV_ID').asString;
    if (mov_id = '') then
      mov_id := 'null';

    SQLString := ' (OUTRO_ID = ' + mov_id + ') '; // + ' AND '+sqlperiodo;
    if (dmadoFinan.UD_APIMODO) then
    begin
      datastring := oPesquisa.Criterio['DETALHE1'].dumpAdoFilter;
      if (datastring <> '') then
        datastring := oPesquisa.Criterio['DETALHE1'].Rever_Or(SQLString,
          datastring)
      else
        datastring := SQLString;
      oDetalhe1.oTable.Filter := datastring;
      oDetalhe1.oTable.Filtered := true;
      datastring := oPesquisa.Criterio['DETALHE2'].dumpAdoFilter;
      if (datastring <> '') then
        datastring := oPesquisa.Criterio['DETALHE2'].Rever_Or(SQLString,
          datastring)
      else
        datastring := SQLString;

      ODetalhe2.oTable.Filter := datastring;
      ODetalhe2.oTable.Filtered := true;

    end
    else
    begin
      datastring := oPesquisa.Criterio['DETALHE1'].dump;
      if (datastring <> '') then
        SQLString := SQLString + ' AND ' + datastring;
      str := 'SElect * from mov_fin where ' + SQLString + ' order by data';
      oDetalhe1.oTable := DevolveQuery(str, dmadoFinan.PATH_ESCRITOR, 'IFIN6',
        oDetalhe1.oTable);

      SQLString := ' (OUTRO_ID = ' + mov_id + ') ';
      // + ' AND '+sqlperiodo;;

      datastring := oPesquisa.Criterio['DETALHE2'].dump;
      if (datastring <> '') then
        SQLString := SQLString + ' AND ' + datastring;
      str := 'SElect * from mov_apro where ' + SQLString + ' order by data';
      ODetalhe2.oTable := DevolveQuery(str, dmadoFinan.PATH_ESCRITOR, 'IAPRO6',
        ODetalhe2.oTable);
    end;
    with oDetalhe1 do
    begin
      oTable.First;
      while not oTable.eof do
      begin
        FuncaoSoma(Campos, oTable, false);
        oTable.Next;
      end;
      oTable.First;
      oTable.EnableControls;
      ColocaTotal;
    end;
    with ODetalhe2 do
    begin
      oTable.First;
      while not oTable.eof do
      begin
        FuncaoSoma(Campos, oTable, false);
        oTable.Next;
      end;
      oTable.First;
      oTable.EnableControls;
      ColocaTotal;

    end;

  end;

end;

class function TFinancFiltro.FiltrosDetalhesMandamNoMestre(detal1, detal2,
  centro: string; DataSet: TDataSet): boolean;
var
  mov_id, SQLString, str: string;
  ClassTeste: TServerMethods1Client;
  jsonclass: ClassAdoParse;
  arrayjson, arrayrecords: TJsonArray;
  oList: TList;
  oString: TStrings;
  i: integer;
begin
  result := false;
  mov_id := DataSet.FieldByName('MOV_ID').asString;
  if (mov_id = '') then
    mov_id := 'null';
  if (dmadoFinan.UD_APIMODO) then
  begin
    with dmadoFinan do
    begin
      if (detal1 <> '') then
      begin
        SQLString := ' (OUTRO_ID = ' + mov_id + ') ';
        // + ' AND '+sqlperiodo;
        SQLString := oPesquisa.Criterio['DETALHE1'].Rever_Or(SQLString, centro);

        dmadoFinan.oDetalhe1.oTable.DisableControls;
        // anterior := dmadofinan.oDetalhe1.oTable.Filter;
        // filtrado := dmadofinan.oDetalhe1.oTable.Filtered;
        dmadoFinan.oDetalhe1.oTable.Filter := SQLString;
        dmadoFinan.oDetalhe1.oTable.Filtered := true;
        if (dmadoFinan.oDetalhe1.oTable.RecordCount > 0) then
          result := true;
        // dmadofinan.oDetalhe1.oTable.Filter := anterior;
        // dmadofinan.oDetalhe1.oTable.Filtered := filtrado;
        dmadoFinan.oDetalhe1.oTable.EnableControls;
        if result then
          exit;
      end;
      if (detal2 <> '') then
      begin
        SQLString := ' (OUTRO_ID = ' + mov_id + ') ';
        // + ' AND '+sqlperiodo;
        SQLString := oPesquisa.Criterio['DETALHE2'].Rever_Or(SQLString, centro);

        dmadoFinan.oDetalhe1.oTable.DisableControls;
        // anterior := dmadofinan.ODetalhe2.oTable.Filter;
        // filtrado := dmadofinan.ODetalhe2.oTable.Filtered;
        dmadoFinan.ODetalhe2.oTable.Filter := SQLString;
        dmadoFinan.ODetalhe2.oTable.Filtered := true;
        if (dmadoFinan.ODetalhe2.oTable.RecordCount > 0) then
          result := true;
        // dmadofinan.ODetalhe2.oTable.Filter := anterior;
        // dmadofinan.ODetalhe2.oTable.Filtered := filtrado;
        dmadoFinan.ODetalhe2.oTable.EnableControls;
        if result then
          exit;
      end;
      if (centro <> '') then
      begin
        SQLString := ' (MOV_ID = ' + mov_id + ') '; // + ' AND '+sqlperiodo;
        SQLString := oPesquisa.Criterio['DETALHECENTRO']
          .Rever_Or(SQLString, centro);
        dmadoFinan.oDetalheCentro.oTable.DisableControls;
        // anterior := dmadofinan.oDetalheCentro.oTable.Filter;
        // filtrado := dmadofinan.oDetalheCentro.oTable.Filtered;
        dmadoFinan.oDetalheCentro.oTable.Filter := SQLString;
        dmadoFinan.oDetalheCentro.oTable.Filtered := true;
        if (dmadoFinan.oDetalheCentro.oTable.RecordCount > 0) then
          result := true;
        // dmadofinan.oDetalheCentro.oTable.Filter := anterior;
        // dmadofinan.oDetalheCentro.oTable.Filtered := filtrado;
        dmadoFinan.oDetalheCentro.oTable.EnableControls;
        if result then
          exit;
      end;

    end;
  end
  else
  begin

    with dmadoFinan do
    begin
      if (detal1 <> '') then
      begin
        SQLString := ' (OUTRO_ID = ' + mov_id + ') ';
        // + ' AND '+sqlperiodo;
        SQLString := SQLString + ' AND ' + detal1;
        ClassTeste := TServerMethods1Client.Create
          (SQLConnection1.DBXConnection);
        jsonclass := ClassAdoParse.Create;
        str := 'SElect * from mov_fin where ' + SQLString + ' order by data';
        arrayjson := ClassTeste.AdoQuery(UD_SERVER + PATH_ESCRITOR,
          str, 'IFIN6');
        arrayrecords := TJsonArray(arrayjson.Get(1));
        if (arrayrecords.Size > 0) then
          result := true;
      end;
      if result then
        exit;
      if (detal2 <> '') then
      begin
        SQLString := ' (OUTRO_ID = ' + mov_id + ') ';
        // + ' AND '+sqlperiodo;
        SQLString := SQLString + ' AND ' + detal2;
        ClassTeste := TServerMethods1Client.Create
          (SQLConnection1.DBXConnection);
        jsonclass := ClassAdoParse.Create;
        str := 'SElect * from mov_apro where ' + SQLString + ' order by data';
        arrayjson := ClassTeste.AdoQuery(UD_SERVER + PATH_ESCRITOR, str,
          'IAPRO6');
        arrayrecords := TJsonArray(arrayjson.Get(1));
        if (arrayrecords.Size > 0) then
          result := true;
      end;
      if result then
        exit;
      if (centro <> '') then
      begin
        SQLString := ' (MOV_ID = ' + mov_id + ') '; // + ' AND '+sqlperiodo;
        SQLString := SQLString + ' AND ' + centro;
        ClassTeste := TServerMethods1Client.Create
          (SQLConnection1.DBXConnection);
        jsonclass := ClassAdoParse.Create;
        str := 'SElect * from CTACENTR where ' + SQLString + ' order by data';
        arrayjson := ClassTeste.AdoQuery(UD_SERVER + PATH_ESCRITOR, str,
          'ICTAC4');
        arrayrecords := TJsonArray(arrayjson.Get(1));
        if (arrayrecords.Size > 0) then
          result := true;
      end;

    end;
  end;
end;

class procedure TFinancFiltro.FiltroCentros(DataSet: TDataSet);
var
  i: integer;
  str, datastring, SQLString: string;
  sqlperiodo: string;
  mov_id: string;
begin
  with dmadoFinan do
  begin
    sqlperiodo := '';
    // ' (DATA >= CTOD('''+Formatdatetime('mm/dd/yyyy',inicio) +''') ) ';

    with oDetalheCentro do
    begin
      oTable.DisableControls;
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          Campos.Total[i] := 0;
    end;

    with oDetalheEst do
    begin
      oTable.DisableControls;
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          Campos.Total[i] := 0;
    end;

    with oVendas do
    begin
      oTable.DisableControls;
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          Campos.Total[i] := 0;
    end;

    mov_id := DataSet.FieldByName('MOV_ID').asString;
    if (mov_id = '') then
      mov_id := 'null';

    SQLString := ' (MOV_ID = ' + mov_id + ') ';

    if (dmadoFinan.UD_APIMODO) then
    begin
      datastring := oPesquisa.Criterio['DETALHECENTRO'].dumpAdoFilter;
      if (datastring <> '') then
      begin
        datastring := oPesquisa.Criterio['DETALHECENTRO'].Rever_Or(SQLString,
          datastring);
         SQLString := SQLString + ' AND ' + datastring;
      end
      else
        datastring := SQLString;

      oDetalheCentro.oTable.Filter := datastring;
      oDetalheCentro.oTable.Filtered := true;

    end
    else
    begin
      datastring := oPesquisa.Criterio['DETALHECENTRO'].dump;
      if (datastring <> '') then
        SQLString := SQLString + ' AND ' + datastring;
      str := 'SElect * from ctaCentr where ' + SQLString + ' order by data';
      oDetalheCentro.oTable := DevolveQuery(str, dmadoFinan.PATH_ESCRITOR, '',
        oDetalheCentro.oTable);
    end;

    with oDetalheCentro do
    begin
      oTable.First;
      while not oTable.eof do
      begin
        FuncaoSoma(Campos, oTable, false);
        oTable.Next;
      end;
      oTable.First;
      oTable.EnableControls;
    end;

    if (dmadoFinan.UD_APIMODO) then
    begin
      SQLString := ' (MOV_ID = ' + mov_id + ') ';
      if (TipoConta = 1) then // compras
      begin

        oDetalheEst.oTable.Filtered := false;
        oDetalheEst.oTable.Filter := SQLString;
        oDetalheEst.oTable.Filtered := true;
        with oDetalheEst do
        begin
          oTable.First;
          while not oTable.eof do
          begin
            FuncaoSoma(Campos, oTable, false);
            oTable.Next;
          end;
          oTable.First;
          oTable.EnableControls;
          dsEst.DataSet := oTable;
        end;
      end
      else
      begin
        oVendas.oTable.Filtered := false;
        oVendas.oTable.Filter := SQLString;
        oVendas.oTable.Filtered := true;
        with oVendas do
        begin
          oTable.First;
          while not oTable.eof do
          begin
            FuncaoSoma(Campos, oTable, false);
            oTable.Next;
          end;
          oTable.First;
          oTable.EnableControls;
          dsVendas.DataSet := oTable;
        end;
      end;
    end
    else
    begin

      if (TipoConta = 1) then // compras
      begin
      //  mov_id := mov_id+'.0000';
        SQLString := ' (MOV_ID = ' + mov_id + ')) ';
        str := 'SElect * from MOVEST where ' + SQLString + ' order by data';
        oDetalheEst.oTable := DevolveQuery(str, dmadoFinan.PATH_ESCRITOR, '',
          oDetalheEst.oTable);
        with oDetalheEst do
        begin
          oTable.First;
          while not oTable.eof do
          begin
            FuncaoSoma(Campos, oTable, false);
            oTable.Next;
          end;
          oTable.First;
          oTable.EnableControls;
        end;
      end
      else
      begin
        SQLString := ' (MOV_ID = ' + mov_id + ') ';
        str := 'SElect * from VENDAS where ' + SQLString + ' order by data';
        oVendas.oTable := DevolveQuery(str, dmadoFinan.PATH_ESCRITOR, '',
          oVendas.oTable);
        with oVendas do
        begin
          oTable.First;
          while not oTable.eof do
          begin
            FuncaoSoma(Campos, oTable, false);
            oTable.Next;
          end;
          oTable.First;
          oTable.EnableControls;
        end;
      end;
    end;
    // coloque os totais
    with oDetalheCentro do
      if not(oTable.ControlsDisabled) then
        ColocaTotal;
    if TipoConta = 1 then
    begin
      with oDetalheEst do
        if not(oTable.ControlsDisabled) then
          ColocaTotal
    end
    else
      with oVendas do
        if not(oTable.ControlsDisabled) then
          ColocaTotal;
  end;
end;

class procedure TFinancFiltro.VerifiqueEdicao(DataSet: TDataSet);
begin
  with dmadoFinan do
  begin
    if (oDetalhe1.oTable.State in [dsInsert, dsEdit]) or
      (ODetalhe2.oTable.State in [dsInsert, dsEdit]) or
      (oDetalheCentro.oTable.State in [dsInsert, dsEdit]) or
      (oDetalheEst.oTable.State in [dsInsert, dsEdit]) then
    begin
      if (oDetalhe1.oTable.State in [dsInsert, dsEdit]) then
      begin
        oDetalhe1.oTable.Post;
        exit;
      end;
      if (ODetalhe2.oTable.State in [dsInsert, dsEdit]) then
      begin
        ODetalhe2.oTable.Post;
        exit;
      end;
      Abort;
    end;
  end;
end;

class procedure TFinancFiltro.FiltroMestre(tdata1, tdata2: TDateTime);
var
  tmestre: integer;
  i, j: integer;
  tret, tret1, tret2, tret3: boolean;
  tipo, str, datastring, SQLString: string;
  ClassTeste: TServerMethods1Client;
  jsonclass: ClassAdoParse; // .Create;
  arrayjson: TJsonArray;
  condicao_mestre_detalhe: string;
  detal1, detal2, detalcentro: String;
  _beforedelete, _afterdelete: TDataSetNotifyEvent;
  oJson: TJsonArray;
  listTable: TList;

begin


  try



  with dmadoFinan do
  begin
    with oMEstre do
    begin
      oTable.DisableControls;
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          Campos.Total[i] := 0;
    end;

    // rotinas para testar filtros detalhes que "mandam " no mestre
    if (dmadoFinan.UD_APIMODO) then
    begin
      detal1 := oPesquisa.Criterio['Detalhe1'].dumpAdoFilter;
      detal2 := oPesquisa.Criterio['Detalhe2'].dumpAdoFilter; // <> '' then
      detalcentro := oPesquisa.Criterio['DetalheCentro'].dumpAdoFilter;
      // <> '' then
    end
    else
    begin
      detal1 := oPesquisa.Criterio['Detalhe1'].dump;
      detal2 := oPesquisa.Criterio['Detalhe2'].dump; // <> '' then
      detalcentro := oPesquisa.Criterio['DetalheCentro'].dump; // <> '' then
    end;

    tret := false;
    if (detal1 <> '') or (detal2 <> '') or (detalcentro <> '') then
      tret := true;
    if tret then
    begin
      if Assigned(oMEstre.oTable.BeforeDelete) then
      begin
        _beforedelete := oMEstre.oTable.BeforeDelete;
        oMEstre.oTable.BeforeDelete := nil;
      end
      else
        _beforedelete := nil;
      if Assigned(oMEstre.oTable.AfterDelete) then
      begin
        _afterdelete := oMEstre.oTable.AfterDelete;
        oMEstre.oTable.AfterDelete := nil;
      end
      else
        _afterdelete := nil;
    end;

    if (tdata2 = null) or (tdata2 < tdata1) then
      tdata2 := tdata1;

    inicio := tdata1;
    fim := tdata2;

    if (dmadoFinan.UD_APIMODO) then
    begin
      if (iniciocopia <> tdata1) or (fimcopia <> tdata2) or
        (TipoConta <> tipocontalocal) then
      begin
        tipocontalocal := TipoConta;
        iniciocopia := tdata1;
        fimcopia := tdata2;
        listTable := TList.Create;
        tipo := 'P';
        if (TipoConta = 2) then
          tipo := 'R';

        listTable.Add(oMEstre.oTable); // mov_pgrc
        listTable.Add(dmadoFinan.oDetalhe1.oTable); // mov_fin
        listTable.Add(dmadoFinan.ODetalhe2.oTable); // mov_apro
        listTable.Add(dmadoFinan.oDetalheCentro.oTable); // cta_centro
        listTable.Add(dmadoFinan.oDetalheEst.oTable); // movest
        listTable.Add(dmadoFinan.oVendas.oTable); // Vendas

        oJson := TJsonArray.Create;
        oJson.Add('Inicio=' + FormatDateTime('yyyy-mm-dd', inicio));
        oJson.Add('Fim=' + FormatDateTime('yyyy-mm-dd', fim));
        oJson.Add('TIPO=' + tipo);
        oJson.Add('sp_numero=218');




        listTable := Devolve_SP_MULTI(oJson, listTable);
        if (listTable = nil) then
        begin

         // ShowMessage('Erro No Acesso ao Servidor');
          raise EAlgumaExcecao.Create('Erro No Acesso ao Servidor') ;

        end;

        oMEstre.oTable := TadoDataset(listTable[0]);
        dmadoFinan.oDetalhe1.oTable := TadoDataset(listTable[1]);
        dmadoFinan.ODetalhe2.oTable := TadoDataset(listTable[2]);
        dmadoFinan.oDetalheCentro.oTable := TadoDataset(listTable[3]);
        dmadoFinan.oDetalheEst.oTable := TadoDataset(listTable[4]);
        dmadoFinan.oVendas.oTable := TadoDataset(listTable[5]);
        MestreCopia := TadoDataset.Create(nil);
        MestreCopia := ConstruaTabelaVirtual(oMEstre.oTable, MestreCopia);
        // CopiaDados(oMEstre.oTable,MestreCopia);
      end
      else
      begin
        if MestreCopia.RecordCount > 0 then
        begin
          oMEstre.oTable := CopiaDados(MestreCopia, oMEstre.oTable);
          MestreCopia.Recordset := nil;
          MestreCopia.CreateDataSet;
        end;
        //
        // devolva a
      end;
    end
    else
    begin
      SQLString := '';
      if (TipoConta = 1) then
        SQLString := ' (DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata1)
          + ''') ) AND (DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata2)
          + ''') ) ' + ' AND (TIPO = ''P'') '
      else
        SQLString := ' (DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata1)
          + ''') ) AND (DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata2)
          + ''') ) ' + ' AND (TIPO = ''R'') ';

      datastring := oPesquisa.Criterio['Mestre'].dump;
      if (datastring <> '') then
        SQLString := SQLString + ' AND ' + datastring;

      datastring := '';
      if (TipoConta = 1) then
        datastring := oPesquisa.Criterio['Mestre'].dump_strsql_manual('DEBITO')
      else
        datastring := oPesquisa.Criterio['Mestre'].dump_strsql_manual
          ('CREDITO');
      if (datastring <> '') then
        SQLString := SQLString + ' AND ' + datastring;

      str := 'SElect * from mov_pgrc where ' + SQLString + ' order by data';
      oMEstre.oTable := DevolveQuery(str, dmadoFinan.PATH_ESCRITOR, 'IPGRC1',
        oMEstre.oTable);

    end;
    oMEstre.oTable.Sort := 'DATA';
    if (dmadoFinan.UD_APIMODO) then
    begin
      datastring := oPesquisa.Criterio['Mestre'].dumpAdoFilter;
      if (datastring <> '') then
      begin
        oMEstre.oTable.Filter := datastring;
        oMEstre.oTable.Filtered := true;
      end
      else
        oMEstre.oTable.Filtered := false;
    end;

    if tret then
    begin
      // força a requisitar no banco de dados nova consulta
      // porque irá deletar registro que não estão no filtro do detalhe
      tipocontalocal := -1;
    end;

    with (oMEstre.oTable as TadoDataset) do
    begin

      while not eof do
      begin
        if tret then
        begin
          if not TFinancFiltro.FiltrosDetalhesMandamNoMestre(detal1, detal2,
            detalcentro, oMEstre.oTable) then
          begin
            if (dmadoFinan.UD_APIMODO) then
            begin
              MestreCopia.AppendRecord([Fields[0].Value, Fields[1].Value,
                Fields[2].Value, Fields[3].Value, Fields[4].Value,
                Fields[5].Value, Fields[6].Value, Fields[7].Value,
                Fields[8].Value, Fields[9].Value, Fields[10].Value,
                Fields[11].Value, Fields[12].Value, Fields[13].Value,
                Fields[14].Value, Fields[15].Value, Fields[16].Value,
                Fields[17].Value, Fields[18].Value, Fields[19].Value,
                Fields[20].Value, Fields[21].Value, Fields[22].Value,
                Fields[23].Value, Fields[24].Value, Fields[25].Value,
                Fields[26].Value, Fields[27].Value]);
            end;
            delete;
            continue;
          end;
        end;
        FuncaoSoma(oMEstre.Campos, oMEstre.oTable, false);
        Next;
      end;
      if tret then
      begin
        if Assigned(_beforedelete) then
          oMEstre.oTable.BeforeDelete := _beforedelete;
        if Assigned(_afterdelete) then
          oMEstre.oTable.AfterDelete := _afterdelete;
      end;

      EnableControls;
    end;
    oMEstre.ColocaTotal;

  end;

  except
     raise;

  end;



end;

class procedure TFinancFiltro.FiltroFinan(tdata1, tdata2: TDateTime);

var
  tmestre: integer;

  i, j: integer;
  tret, tret1, tret2: boolean;
  bMark: TBookMark;
  datastring, SQLString: string;
  AdoSoma: TadoDataset;
  str, strsum, strgroup: string;
begin
  with dmadoFinan do
  begin
    with oReceber do
    begin
      oTable.DisableControls;
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          Campos.Total[i] := 0;
    end;

    with oPagar do
    begin
      oTable.DisableControls;
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          Campos.Total[i] := 0;
    end;

    if (tdata2 = null) or (tdata2 < tdata1) then
      tdata2 := tdata1;
    SQLString := '';

    SQLString := ' (DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata1) +
      ''') ) AND (DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata2) +
      ''') ) ' + ' AND (TP_FIN = .t.)  AND (TIPO = ''R'') ';

    datastring := oPesqFin.Criterio['Geral'].dump;
    if (datastring <> '') then
      SQLString := SQLString + ' AND ' + datastring;

    datastring := '';

    datastring := oPesqFin.Criterio['Geral'].dump_strsql_manual('DEBITO');
    if (datastring <> '') then
      SQLString := SQLString + ' AND ' + datastring;

    oReceber.oTable := DevolveQuery('SElect * from mov_fin where ' + SQLString +
      ' order by data ', dmadoFinan.PATH_ESCRITOR, 'IFIN1', oReceber.oTable);

    AdoSoma := TadoDataset.Create(nil);
    strsum := '';
    with oReceber do
      for i := 0 to Campos.Count - 1 do
      begin
        if Campos.Soma[i] then
        begin
          if trim(strsum) <> '' then
            strsum := strsum + ', ';
          strsum := strsum + ' SUM(' + Campos.Strings[i] + ') AS ' +
            Campos.Strings[i] + ' ';
        end;
      end;
    AdoSoma := DevolveQuery('SElect ' + strsum + 'from mov_fin where ' +
      SQLString, dmadoFinan.PATH_ESCRITOR, '', AdoSoma);

    with (AdoSoma as TadoDataset) do
    begin

      while not(eof = true) do
      begin
        with oReceber do
          for i := 0 to Campos.Count - 1 do
          begin
            if Campos.Soma[i] then
              Campos.Total[i] := Campos.Total[i] +
                FieldByName(Campos.Strings[i]).asFloat;
          end;
        Next;
      end;

    end;

    SQLString := '';

    datastring := oPesqFin.Criterio['Geral'].dump;
    SQLString := ' (DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata1) +
      ''') ) AND (DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata2) +
      ''') ) ' + 'AND (TP_FIN = .t.)  AND (TIPO = ''P'') ';
    if (datastring <> '') then
      SQLString := SQLString + ' AND ' + datastring;

    datastring := '';
    datastring := oPesqFin.Criterio['Geral'].dump_strsql_manual('CREDITO');
    if (datastring <> '') then
      SQLString := SQLString + ' AND ' + datastring;

    oPagar.oTable := DevolveQuery('SElect * from mov_fin where ' + SQLString +
      ' order by data ', dmadoFinan.PATH_ESCRITOR, 'IFIN1', oPagar.oTable);

    strsum := '';
    with oPagar do
      for i := 0 to Campos.Count - 1 do
      begin
        if Campos.Soma[i] then
        begin
          if trim(strsum) <> '' then
            strsum := strsum + ', ';
          strsum := strsum + ' SUM(' + Campos.Strings[i] + ') AS ' +
            Campos.Strings[i] + ' ';
        end;
      end;
    AdoSoma := DevolveQuery('SElect ' + strsum + 'from mov_fin where ' +
      SQLString, dmadoFinan.PATH_ESCRITOR, '', AdoSoma);

    with (AdoSoma as TadoDataset) do
    begin

      while not(eof = true) do
      begin
        with oPagar do
          for i := 0 to Campos.Count - 1 do
          begin
            if Campos.Soma[i] then
              Campos.Total[i] := Campos.Total[i] +
                FieldByName(Campos.Strings[i]).asFloat;
          end;
        Next;
      end;

    end;

    (oReceber.oTable as TadoDataset).EnableControls;
    (oPagar.oTable as TadoDataset).EnableControls;
    oReceber.ColocaTotal;
    oPagar.ColocaTotal;
  end;
end;

class procedure TFinancFiltro.FiltroDbCR(tdata1, tdata2: TDateTime);

var
  tmestre: integer;

  i, j: integer;
  tret, tret1, tret2: boolean;
  // bMark :TBookMark;
  str, datastring, sqlstring_cr, sqlstring_db: string;
  // ClassTeste : TServerMethods1Client;
  // jsonclass : ClassAdoParse;//.Create;
  // arrayjson : TJSonArray;
  condicao_mestre_detalhe: string;

begin
  with dmadoFinan do
  begin
    with oCredito do
    begin
      oTable.DisableControls;
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          Campos.Total[i] := 0;
    end;

    with oDebito do
    begin
      oTable.DisableControls;
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          Campos.Total[i] := 0;
    end;
    if (tdata2 = null) or (tdata2 < tdata1) then
      tdata2 := tdata1;

    sqlstring_cr := ' (DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata1) +
      ''') ) AND (DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata2) +
      ''') ) ' + ' AND (DBCR = ''C'') ';

    sqlstring_db := ' (DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata1) +
      ''') ) AND (DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata2) +
      ''') ) ' + ' AND (DBCR = ''D'') ';

    datastring := oPesqDbCr.Criterio['Geral'].dump;
    if (datastring <> '') then
    begin
      sqlstring_cr := sqlstring_cr + ' AND ' + datastring;
      sqlstring_db := sqlstring_db + ' AND ' + datastring;
    end;

    str := 'SElect * from ctacentr where ' + sqlstring_db + ' order by data';
    oDebito.oTable := DevolveQuery(str, dmadoFinan.PATH_ESCRITOR, '',
      oDebito.oTable);

    str := 'SElect * from ctacentr where ' + sqlstring_cr + ' order by data';
    oCredito.oTable := DevolveQuery(str, dmadoFinan.PATH_ESCRITOR, '',
      oCredito.oTable);

    with oDebito.oTable do
    begin

      while not(eof = true) do
      begin
        FuncaoSoma(oDebito.Campos, oDebito.oTable, false);
        Next;
      end;
    end;
    with oCredito.oTable do
    begin
      while not(eof = true) do
      begin
        FuncaoSoma(oCredito.Campos, oCredito.oTable, false);
        Next;
      end;
    end;

    with oCredito do
    begin
      oTable.First;
      oTable.EnableControls;
    end;
    with oDebito do
    begin
      oTable.First;
      oTable.EnableControls;
    end;

  end;
end;

// funcões trigers
// geral
function Trig_INC_PgRC(DataSet: TDataSet): boolean;
var
  tid, tmov_id: integer;
  ClassTeste: TServerMethods1Client;
  arrayjson: TJsonArray;
  str: string;
  nometabela: string;
begin
  result := true;
  if DataSet.State in [dsInsert] then
  begin
    try
      nometabela := Copy(uppercase(DataSet.Name), 1);
      if uppercase(DataSet.Name) = 'MMOV_PGRC' then
        nometabela := 'MOV_PGRC.DBF'
      else if uppercase(DataSet.Name) = 'DMOV_FIN' then
        nometabela := 'MOV_FIN.DBF'
      else if uppercase(DataSet.Name) = 'RMOV_FIN' then
        nometabela := 'MOV_FIN.DBF'
      else if uppercase(DataSet.Name) = 'PMOV_FIN' then
        nometabela := 'MOV_FIN.DBF'
      else

        if uppercase(DataSet.Name) = 'DMOV_APRO' then
        nometabela := 'MOV_APRO.DBF'
      else
      begin
        result := false;
        exit;
      end;
      str := 'Select MAX(ID),MAX(MOV_ID)  from ' + nometabela;
      tid := 1;
      tmov_id := 1;

      if (not dmadoFinan.UD_APIMODO) then
      begin

        if (not dmadoFinan.SQLConnection1.Connected) then
          dmadoFinan.SQLConnection1.Connected := true;
        ClassTeste := TServerMethods1Client.Create
          (dmadoFinan.SQLConnection1.DBXConnection);
        arrayjson := ClassTeste.PesquisaNomes(dmadoFinan.UD_SERVER +
          dmadoFinan.PATH_ESCRITOR, str, '');
        if (arrayjson.Size > 0) then
        begin
          tid := StrtoInt(arrayjson.Get(0).Value) + 1;
          tmov_id := StrtoInt(arrayjson.Get(1).Value) + 1;
        end;
        if tmov_id <> 0 then
          with DataSet do
            FieldByName('MOV_ID').AsInteger := tmov_id;
        if tid <> 0 then
          with DataSet do
            FieldByName('ID').AsInteger := tid;
      end
      else
      begin
        str := 'Select MAX(MOV_ID)  from ' + nometabela;

        arrayjson := API_SingleLineValues(str, 1);
        if (arrayjson.Size > 0) then
        begin
          // tid := StrtoInt(arrayjson.Get(0).Value) + 1;
          tmov_id := StrtoInt(arrayjson.Get(0).Value) + 1;
        end;

        if tmov_id <> 0 then
          with DataSet do
            FieldByName('MOV_ID').AsInteger := tmov_id;
        // if tid <> 0 then
        // with DataSet do
        // FieldByName('ID').AsInteger := tid;
      end;

    except
      result := false;
    end;
  end;

end;

function Trig_EXC_PgRC(DataSet: TDataSet): boolean;
var
  bMark: TBookMark;
  tindexName: string;
  tativo: boolean;
  tmestre: integer;
begin
  with dmadoFinan do
  begin
    // rever novembro 2012
    result := true;
    // tmestre := DataSet.FieldbyName('MOV_ID').asInteger;
    // if tmestre = 0 then exit;
    result := false;
    if (oDetalhe1.oTable.RecordCount > 0) then
    begin
      ShowMessage('Não Delete! Esse Registro é Mestre no Financeiro');
      result := false;
      exit;
    end;
    if (ODetalhe2.oTable.RecordCount > 0) then
    begin
      ShowMessage('Não Delete! Esse Registro é Mestre no PagarReceber');
      result := false;
      exit;
    end;
    if (oDetalheCentro.oTable.RecordCount > 0) then
    begin
      ShowMessage
        ('Não Delete! Esse Registro é Mestre no Centros de Resultados');
      result := false;
      exit;
    end;
    if (TipoConta = 1) and (oDetalheEst.oTable.RecordCount > 0) then
    begin
      ShowMessage('Não Delete! Esse Registro é Mestre no Estoque');
      result := false;
      exit;
    end;
    if (TipoConta = 2) and (oVendas.oTable.RecordCount > 0) then
    begin
      ShowMessage('Não Delete! Esse Registro é Mestre em Vendas');
      result := false;
      exit;
    end;
    result := true;
  end;
end;

function Pre_Inc_Mestre(DataSet: TDataSet): boolean;
var
  temissor: string;
  bMark: TBytes;
  // pos : Integer;
begin
  with dmadoFinan do
  begin
    result := true;
    if not DataSet.Modified then
      exit;
    if not(DataSet.State in [dsEdit, dsInsert]) then
      exit;
    if TipoConta = 1 then
      temissor := Ache_Emissor(DataSet.FieldByName('CREDITO').asString)
    else
      temissor := Ache_Emissor(DataSet.FieldByName('DEBITO').asString);

    DataSet.FieldByName('EMISSOR').asString := temissor;

    // FuncaoSub(oMestre.Campos,DataSet as TTable1);

    if (DataSet.State in [dsInsert]) then
    begin
      if TipoConta = 1 then
        DataSet.FieldByName('TIPO').asString := 'P'
      else if TipoConta = 2 then
        DataSet.FieldByName('TIPO').asString := 'R';
      exit;
    end;

    if not(oDetalhe1.oTable.eof) then
    begin
      with oDetalhe1.oTable do
      begin
        bMark := GetBookmark;
        BeforePost := nil;
        DisableControls;
        First;
        while not eof do
        begin
          Edit;
          if TipoConta = 1 then
            FieldByName('DEBITO').asString :=
              DataSet.FieldByName('CREDITO').asString
          else
            FieldByName('CREDITO').asString :=
              DataSet.FieldByName('DEBITO').asString;
          FieldByName('DOC_FISC').asString :=
            DataSet.FieldByName('DOC_FISC').asString;
          FieldByName('DATA_EMI').asDatetime := DataSet.FieldByName('DATA_EMI')
            .asDatetime;
          if FieldByName('EMISSOR').asString <> DataSet.FieldByName('EMISSOR').asString
          then
            FieldByName('FORN').asString :=
              Ache_Descricao(DataSet.FieldByName('EMISSOR').asString);
          FieldByName('EMISSOR').asString :=
            DataSet.FieldByName('EMISSOR').asString;

          Post;
          Next;
        end;
        GotoBookMark(bMark);
        FreeBookMark(bMark);
        EnableControls;
        BeforePost := TFinancMethodo.tblMovFinBeforePost;
      end;

    end;
    if not(ODetalhe2.oTable.eof) then
    begin
      with ODetalhe2.oTable do
      begin
        bMark := GetBookmark;
        BeforePost := nil;
        DisableControls;
        First;
        while not eof do
        begin
          Edit;
          FieldByName('DOC_FISC').asString :=
            DataSet.FieldByName('DOC_FISC').asString;
          FieldByName('DATA_EMI').asDatetime := DataSet.FieldByName('DATA_EMI')
            .asDatetime;
          FieldByName('EMISSOR').asString :=
            DataSet.FieldByName('EMISSOR').asString;
          Post;
          Next;
        end;
        GotoBookMark(bMark);
        FreeBookMark(bMark);
        EnableControls;
        BeforePost := TFinancMethodo.tblMovFinBeforePost;
      end;
    end;

    if (TipoConta = 2) then
      if not(oVendas.oTable.eof) then
      begin
        with oVendas.oTable do
        begin
          bMark := GetBookmark;
          BeforePost := nil;
          DisableControls;
          First;
          while not eof do
          begin
            Edit;
            FieldByName('DOC').asString :=
              DataSet.FieldByName('DOC_FISC').asString;
            FieldByName('DATA').asDatetime := DataSet.FieldByName('DATA_EMI')
              .asDatetime;
            FieldByName('FIRMA').asString :=
              DataSet.FieldByName('EMISSOR').asString;
            Post;
            Next;
          end;
          GotoBookMark(bMark);
          FreeBookMark(bMark);
          EnableControls;
          BeforePost := TFinancMethodo.tblVendasBeforePost;
        end;
      end;

  end;
end;

function Pre_Inc_Det1(DataSet: TDataSet): boolean;
var
  tmestre: integer;
begin
  with dmadoFinan do
  begin
    result := true;
    // irá funcionar como no pós
    with DataSet do
    begin
      FieldByName('TP_FIN').asBoolean := true;
      if TipoConta = 1 then
      begin
        FieldByName('TIPO').asString := 'P';
        if FieldByName('HIST').asString = '' then
          FieldByName('HIST').asString := 'PAGAMENTO';
        FieldByName('DEBITO').asString := oMEstre.oTable.FieldByName
          ('CREDITO').asString;
      end
      else
      begin
        FieldByName('TIPO').asString := 'R';
        if FieldByName('HIST').asString = '' then
          FieldByName('HIST').asString := 'RECEBIMENTO';
        FieldByName('CREDITO').asString := oMEstre.oTable.FieldByName
          ('DEBITO').asString;
      end;
      FieldByName('DOC_FISC').asString := oMEstre.oTable.FieldByName
        ('DOC_FISC').asString;
      FieldByName('DATA_EMI').asDatetime := oMEstre.oTable.FieldByName
        ('DATA_EMI').asDatetime;
      FieldByName('EMISSOR').asString := oMEstre.oTable.FieldByName
        ('EMISSOR').asString;
      FieldByName('VENC').asDatetime := FieldByName('DATA').asDatetime;
      tmestre := oMEstre.oTable.FieldByName('MOV_ID').AsInteger;

      FieldByName('OUTRO_ID').AsInteger := tmestre;

    end;

  end;
end;

function Pre_Inc_Det2(DataSet: TDataSet): boolean;
var
  tmestre: integer;
begin
  with dmadoFinan do
  begin
    result := true;
    with DataSet do
    begin
      FieldByName('TP_FIN').asBoolean := false;
      FieldByName('DATA_EMI').asDatetime := oMEstre.oTable.FieldByName
        ('DATA_EMI').asDatetime;
      FieldByName('DOC_FISC').asString := oMEstre.oTable.FieldByName
        ('DOC_FISC').asString;
      FieldByName('EMISSOR').asString := oMEstre.oTable.FieldByName
        ('EMISSOR').asString;
      tmestre := oMEstre.oTable.FieldByName('MOV_ID').AsInteger;
      FieldByName('OUTRO_ID').AsInteger := tmestre;
    end;
  end;
end;

function Pre_Inc_Finan(DataSet: TDataSet): boolean;
var
  tmestre: integer;
begin
  with dmadoFinan do
  begin
    result := true;
    // irá funcionar como no pós
    with DataSet do
    begin
      if DataSet.State in [dsInsert] then
      begin
        FieldByName('TP_FIN').asBoolean := true;
        if DataSet.Name = 'PMOV_FIN' then
        begin
          FieldByName('TIPO').asString := 'P';
        end
        else if DataSet.Name = 'RMOV_FIN' then
        begin
          FieldByName('TIPO').asString := 'R';
        end;
      end;
    end;
  end;
end;

function DesfazVinculoPGRC(DataSet: TDataSet): boolean;
var
  tret: boolean;
begin
  with DataSet do
  begin
    if (dmadoFinan.oMEstre.oTable.FieldByName('MOV_ID').AsInteger = FieldByName
      ('OUTRO_ID').AsInteger) then
    begin
      BeforePost := nil;
      Edit;
      FieldByName('OUTRO_ID').AsInteger := 0;
      GraveRegistro(DataSet, dmadoFinan.PATH_ESCRITOR, Copy(DataSet.Name, 2));
      Post;
      BeforePost := TFinancMethodo.tblMovFinBeforePost;
    end
  end;
end;

function DesfazVinculoCentros(DataSet: TDataSet): boolean;
var
  tret: boolean;
  tBeforePost: TDataSetNotifyEvent;
begin
  with DataSet do
  begin
    if (dmadoFinan.oMEstre.oTable.FieldByName('MOV_ID').AsInteger = FieldByName
      ('MOV_ID').AsInteger) then
    begin
      tBeforePost := BeforePost;
      BeforePost := nil;
      Edit;
      FieldByName('MOV_ID').AsInteger := 0;
      GraveRegistro(DataSet, dmadoFinan.PATH_ESCRITOR, Copy(DataSet.Name, 2));
      Post;
      BeforePost := tBeforePost;
    end
  end;
end;

function EstaVinculado(DataSet: TDataSet): boolean;
begin
  result := true;
  with DataSet do
    if FieldByName('Outro_ID').AsInteger = 0 then
      result := false;

end;

// verifica se existe foreign chave
function Peg_CtaCentro(tmestre: integer): boolean;
var
  ClassTeste: TServerMethods1Client;
  arrayjson: TJsonArray;
  str: string;
begin
  result := false;
  if (not dmadoFinan.SQLConnection1.Connected) then
    dmadoFinan.SQLConnection1.Connected := true;
  ClassTeste := TServerMethods1Client.Create
    (dmadoFinan.SQLConnection1.DBXConnection);
  str := 'Select MOV_ID from CTACENTR where (MOV_ID = ' +
    inttostr(tmestre) + ')';
  arrayjson := ClassTeste.PesquisaNomes(dmadoFinan.UD_SERVER +
    dmadoFinan.PATH_ESCRITOR, str, '');
  if not arrayjson.null then
    result := true;
end;

// verifica se existe foreign chave
function Peg_MovEst(tmestre: integer): boolean;
var
  ClassTeste: TServerMethods1Client;
  arrayjson: TJsonArray;
  str: string;
begin
  result := false;
  if (not dmadoFinan.SQLConnection1.Connected) then
    dmadoFinan.SQLConnection1.Connected := true;
  ClassTeste := TServerMethods1Client.Create
    (dmadoFinan.SQLConnection1.DBXConnection);
  str := 'Select MOV_ID from MOVEST where (MOV_ID = ' + inttostr(tmestre) + ')';
  arrayjson := ClassTeste.PesquisaNomes(dmadoFinan.UD_SERVER +
    dmadoFinan.PATH_ESCRITOR, str, '');
  if not arrayjson.null then
    result := true;
end;

end.
