unit Funcoes_apoio_dmadofinan;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, ComCtrls, ExtCtrls, Db, DBctrls, DBGrids, System.JSon, funcoes_obj,
  variants, ntableAdo,
  ADODB, criteriaclass, OleDB, funcoes_uti, Datasnap.Provider,
  Datasnap.DBClient,
  Data.DBXDataSnap, IndyPeerImpl, Data.DBXCommon, Data.SqlExpr, DBXJSON;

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

implementation

uses adoParsept, MetodoExposto, funcoes_server, u_dmadofinan;

class procedure TFinancMethodo.tblCtaCentroBeforePost(DataSet: TDataSet);
var
  serverclass: TServerMethods1Client;
  jsonarray: TJsonArray;
  str: string;
begin
  with Dmadofinan do
  begin
    if (not DesligueConfirma) then
    begin
      with DataSet do
      begin
        if Name = 'DMOVEST' then
        begin
          if (FieldByName('CODSER').AsString = '') or (FieldByName('NUM_MOD').AsString = '') or
            (FieldByName('SETOR').AsString = '') or (FieldByName('GLEBA').AsString = '') then
          begin
            ShowMessage('Preencha. Campos Incompletos');
            Abort;
          end;
        end
        else if Name = 'DCTACENTR' then
        begin
          if (FieldByName('CODSER').AsString = '') or (FieldByName('NUM_MOD').AsString = '') or
              (FieldByName('SETOR').AsString = '') or (FieldByName('GLEBA').AsString = '')
              or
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
    if (oMestre.oTable.eof and oMestre.oTable.Bof) then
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
        if FieldByName('DOC').AsString = '' then
          FieldByName('DOC').AsString := oMestre.oTable.FieldByName
            ('DOC_FISC').AsString;
        if DataSet.State in [dsInsert] then
          FieldByName('MOV_ID').AsInteger := oMestre.oTable.FieldByName
            ('MOV_ID').AsInteger;
        if Name = 'DCTACENTR' then
        begin
          if (FieldByName('DATA').AsDateTime = DataVazia()) then
            FieldByName('DATA').asDateTime := oMestre.oTable.FieldByName('DATA')
              .asDateTime;
          if TipoConta = 2 then
            FieldByName('DBCR').AsString := 'C'
          else
            FieldByName('DBCR').AsString := 'D';
        end
        else if Name = 'DMOVEST' then
        begin
          FieldByName('FORN').AsString := oMestre.oTable.FieldByName
            ('EMISSOR').AsString;
          // irá depender de um decisão se permite ou não que a data de entrada seja diferente da n.f.
          if (FieldByName('DATAC').asDateTime <> DAtaVazia()) then
             FieldByName('DATA').asDateTime := FieldByName('DATAC').asDateTime
          else
             FieldByName('DATA').asDateTime := oMestre.oTable.FieldByName
            ('DATA').AsDateTime;

          if DataSet.State in [dsInsert] then
          begin
            FieldByName('TIPO').AsString := 'E';
            {try
              if (not SQLConnection1.Connected) then
                SQLConnection1.Connected := true;
              serverclass := TServerMethods1Client.create
                (SQLConnection1.DBXConnection);
              jsonarray := serverclass.MaxIds(Dmadofinan.UD_SERVER +
                PATH_ESCRITOR, 'SELECT MAX(ID),MAX(NUMERO) FROM MOVEST', '');
              FieldByName('ID').AsInteger :=
                StrtoInt(jsonarray.Get(0).Value) + 1;
              FieldByName('NUMERO').AsInteger :=
                StrtoInt(jsonarray.Get(1).Value) + 1;
            except
              ShowMessage('Erro ao incluir Numero');
            end;}
          end;
        end;
        // inclusao e alteração no servidor..
        GraveRegistro(DataSet, Dmadofinan.PATH_ESCRITOR, Copy(DataSet.Name, 2));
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
    with Dmadofinan do
    begin
      if (not SQLConnection1.Connected) then
        SQLConnection1.Connected := true;
      serverclass := TServerMethods1Client.create(SQLConnection1.DBXConnection);
      str := 'SELECT MAX(CONT) FROM VENDAS WHERE (SAFRA = ''' + tsafra +
        ''') AND (PROD = ''' + tprod + ''')';
      arrayjson := GenericoPesquisaCampo(str, Dmadofinan.PATH_ESCRITOR);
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
  with Dmadofinan do
  begin
    if (oMestre.oTable.eof and oMestre.oTable.Bof) then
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
        FieldByName('DOC').AsString := oMestre.oTable.FieldByName
          ('DOC_FISC').AsString;
        FieldByName('DATA').asDateTime := oMestre.oTable.FieldByName('DATA')
          .asDateTime;
        // FieldbyName('FIRMA').asString := oMestre.oTable.FieldbyName('EMISSOR').asString;
        if DataSet.State in [dsInsert] then
          FieldByName('MOV_ID').AsInteger := oMestre.oTable.FieldByName
            ('MOV_ID').AsInteger;
        if (FieldByName('CONT').asString = '') then
          FieldByName('CONT').AsString :=
            UltimoContrato(FieldByName('SAFRA').AsString,
            FieldByName('PROD').AsString);
        if (FieldByName('CONT').asString = '') then
        begin
          ShowMessage('Ordem não Numerada.Cancelado');
          DataSet.Cancel;
          Abort;
        end;
        FieldByName('PRECO').asFloat :=
          ptRound((FieldByName('VALOR').asFloat / FieldByName('QUANT')
          .asFloat), 4);
        if (not SQLConnection1.Connected) then
          SQLConnection1.Connected := true;
        serverclass := TServerMethods1Client.create
          (SQLConnection1.DBXConnection);
        jsonarray := serverclass.MaxIds(Dmadofinan.UD_SERVER + PATH_ESCRITOR,
          'SELECT MAX(ID),MAX(OUTRO_ID) FROM VENDAS', '');
        if (jsonarray.Size > 0) then
        begin
          FieldByName('ID').AsInteger := StrtoInt(jsonarray.Get(0).Value) + 1;
          FieldByName('OUTRO_ID').AsInteger :=
            StrtoInt(jsonarray.Get(1).Value) + 1;
        end
        else
        begin
          FieldByName('ID').AsInteger := 1;
          FieldByName('OUTRO_ID').AsInteger := 1;
        end;
        GraveRegistro(DataSet, Dmadofinan.PATH_ESCRITOR, Copy(DataSet.Name, 2));
      end;

  end;

end;

class procedure TFinancMethodo.tblVendasonNewRecord(DataSet: TDataSet);
var
  tid, tmov_id: integer;
  ClassTeste: TServerMethods1Client;
  arrayjson: TJsonArray;
  str: string;

begin
  with Dmadofinan do
  begin

    DataSet.FieldByName('SAFRA').AsString :=
      Formatdatetime('yyyy', oMestre.oTable.FieldByName('DATA').asDateTime);
    DataSet.FieldByName('FIRMA').AsString := oMestre.oTable.FieldByName
      ('EMISSOR').AsString;
  end;
end;

class procedure TFinancMethodo.tblCtaCentroBeforeDelete(DataSet: TDataSet);
var
  serverclass: TServerMethods1Client;
  jsonarray: TJsonArray;
  str: string;
begin
  with Dmadofinan do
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
    end;
    if uppercase(DataSet.Name) = 'DVENDAS' then
    begin
      FuncaoSub(oVendas.Campos, DataSet, false);
      oVendas.ColocaTotal;
    end;
    DeleteRegistro(DataSet, Dmadofinan.PATH_ESCRITOR, Copy(DataSet.Name, 2));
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
      DataSet.FieldByName('DBCR').AsString := 'D'
    else
      DataSet.FieldByName('DBCR').AsString := 'C';
  end;
  GraveRegistro(DataSet, Dmadofinan.PATH_ESCRITOR, Copy(DataSet.Name, 2));

end;

class procedure TFinancMethodo.tblCentroDBCRBeforeDelete(DataSet: TDataSet);
var
  serverclass: TServerMethods1Client;
  jsonarray: TJsonArray;
  str: string;

begin
  with Dmadofinan do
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
    DeleteRegistro(DataSet, Dmadofinan.PATH_ESCRITOR, Copy(DataSet.Name, 2));
  end;
end;

class procedure TFinancMethodo.tblMovFinBeforePost(DataSet: TDataSet);
var
  AdoCommand: TAdoCommand;
  serverclass: TServerMethods1Client;
  str: string;
  arayvalue: TJsonValue;
begin
//  with Dmadofinan do
 // begin
    if (not Dmadofinan.DesligueConfirma) then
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

  //end;
  GraveRegistro(DataSet, Dmadofinan.PATH_ESCRITOR, Copy(DataSet.Name, 2));
end;

class procedure TFinancMethodo.tblMovFinBeforeDelete(DataSet: TDataSet);
var
  serverclass: TServerMethods1Client;
  jsonarray: TJsonArray;
  str: string;

begin
  with Dmadofinan do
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
      FuncaoSub(oMestre.Campos, DataSet, false);
      oMestre.ColocaTotal;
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
    DeleteRegistro(DataSet, Dmadofinan.PATH_ESCRITOR, Copy(DataSet.Name, 2));
  end;
end;

class procedure TFinancMethodo.tblMovFinAfterCancel(DataSet: TDataSet);
begin
  with Dmadofinan do
  begin
    if DataSet.Name = 'MMOV_PGRC' then
    begin
      FuncaoSoma(oMestre.Campos, DataSet, false);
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
  with Dmadofinan do
  begin
    if DataSet.State in [dsInsert] then
      (DataSet).AfterCancel := nil
    else
      (DataSet).AfterCancel := tblMovFinAfterCancel;
    if (DataSet).Name = 'MMOV_PGRC' then
      FuncaoSub(oMestre.Campos, DataSet, false);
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
    FieldByName('DATA').asDateTime := Date();
  end;
end;

class procedure TFinancMethodo.tblDet2MovFinOnNewRecord(DataSet: TDataSet);
begin
  with DataSet do
  begin
    FieldByName('DATA').asDateTime := Dmadofinan.oMestre.oTable.FieldByName
      ('DATA').asDateTime;
  end;
end;

class procedure TFinancMethodo.tblDet1MovFinOnNewRecord(DataSet: TDataSet);
begin
  with DataSet do
  begin
    if Dmadofinan.TipoConta = 1 then
    begin
      FieldByName('FORN').AsString :=
        Ache_Descricao(Dmadofinan.oMestre.oTable.FieldByName('EMISSOR')
        .AsString);
      FieldByName('CREDITO').AsString := '00';
    end
    else
    begin
      FieldByName('DEBITO').AsString := '00';
    end;
  end;
end;

class procedure TFinancMethodo.tblDetCentroOnNewRecord(DataSet: TDataSet);
begin
  with DataSet do
  begin
    FieldByName('DATA').asDateTime := Dmadofinan.oMestre.oTable.FieldByName
      ('DATA').asDateTime;
  end;
end;

class procedure TFinancMethodo.tblDetEstOnNewRecord(DataSet: TDataSet);
begin
  with DataSet do
  begin
    FieldByName('DATAC').asDateTime := Dmadofinan.oMestre.oTable.FieldByName
      ('DATA').asDateTime;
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
  ClassTeste: TServerMethods1Client;
  jsonclass: ClassAdoParse; // .Create;
  arrayjson: TJsonArray;
  mov_id: string;
begin
  with Dmadofinan do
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
    // ' (DATA >= CTOD('''+Formatdatetime('mm/dd/yyyy',inicio) +''') ) ';

    mov_id := DataSet.FieldByName('MOV_ID').AsString;
    if (mov_id = '') then
      mov_id := 'null';

    SQLString := ' (OUTRO_ID = ' + mov_id + ') '; // + ' AND '+sqlperiodo;
    datastring := oPesquisa.Criterio['DETALHE1'].dump;
    if (datastring <> '') then
      SQLString := SQLString + ' AND ' + datastring;
    str := 'SElect * from mov_fin where ' + SQLString + ' order by data';
    oDetalhe1.oTable := DevolveQuery(str, Dmadofinan.PATH_ESCRITOR, 'IFIN6',
      oDetalhe1.oTable);

    SQLString := ' (OUTRO_ID = ' + mov_id + ') '; // + ' AND '+sqlperiodo;;

    datastring := oPesquisa.Criterio['DETALHE2'].dump;
    if (datastring <> '') then
      SQLString := SQLString + ' AND ' + datastring;
    str := 'SElect * from mov_apro where ' + SQLString + ' order by data';
    ODetalhe2.oTable := DevolveQuery(str, Dmadofinan.PATH_ESCRITOR, 'IAPRO6',
      ODetalhe2.oTable);
    with oDetalhe1 do
    begin
      oTable.First;
      while not oTable.eof do
      begin
        FuncaoSoma(Campos, oTable, false);
        oTable.next;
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
        oTable.next;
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
begin
  with Dmadofinan do
  begin
    result := false;
    mov_id := DataSet.FieldByName('MOV_ID').AsString;
    if (mov_id = '') then
      mov_id := 'null';

    if (detal1 <> '') then
    begin
      SQLString := ' (OUTRO_ID = ' + mov_id + ') '; // + ' AND '+sqlperiodo;
      SQLString := SQLString + ' AND ' + detal1;
      ClassTeste := TServerMethods1Client.create(SQLConnection1.DBXConnection);
      jsonclass := ClassAdoParse.create;
      str := 'SElect * from mov_fin where ' + SQLString + ' order by data';
      arrayjson := ClassTeste.AdoQuery(UD_SERVER + PATH_ESCRITOR, str, 'IFIN6');
      arrayrecords := TJsonArray(arrayjson.Get(1));
      if (arrayrecords.Size > 0) then
        result := true;
    end;
    if result then
      exit;
    if (detal2 <> '') then
    begin
      SQLString := ' (OUTRO_ID = ' + mov_id + ') '; // + ' AND '+sqlperiodo;
      SQLString := SQLString + ' AND ' + detal2;
      ClassTeste := TServerMethods1Client.create(SQLConnection1.DBXConnection);
      jsonclass := ClassAdoParse.create;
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
      ClassTeste := TServerMethods1Client.create(SQLConnection1.DBXConnection);
      jsonclass := ClassAdoParse.create;
      str := 'SElect * from CTACENTR where ' + SQLString + ' order by data';
      arrayjson := ClassTeste.AdoQuery(UD_SERVER + PATH_ESCRITOR, str,
        'ICTAC4');
      arrayrecords := TJsonArray(arrayjson.Get(1));
      if (arrayrecords.Size > 0) then
        result := true;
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
  with Dmadofinan do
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

    mov_id := DataSet.FieldByName('MOV_ID').AsString;
    if (mov_id = '') then
      mov_id := 'null';

    SQLString := ' (MOV_ID = ' + mov_id + ') ';
    datastring := oPesquisa.Criterio['DETALHECENTRO'].dump;
    if (datastring <> '') then
      SQLString := SQLString + ' AND ' + datastring;
    str := 'SElect * from ctaCentr where ' + SQLString + ' order by data';

    oDetalheCentro.oTable := DevolveQuery(str, Dmadofinan.PATH_ESCRITOR, '',
      oDetalheCentro.oTable);

    with oDetalheCentro do
    begin
      oTable.First;
      while not oTable.eof do
      begin
        FuncaoSoma(Campos, oTable, false);
        oTable.next;
      end;
      oTable.First;
      oTable.EnableControls;
    end;

    if (TipoConta = 1) then // compras
    begin
      SQLString := ' (MOV_ID = ' + mov_id + ') ';
      str := 'SElect * from MOVEST where ' + SQLString + ' order by data';
      oDetalheEst.oTable := DevolveQuery(str, Dmadofinan.PATH_ESCRITOR, '',
        oDetalheEst.oTable);
      with oDetalheEst do
      begin
        oTable.First;
        while not oTable.eof do
        begin
          FuncaoSoma(Campos, oTable, false);
          oTable.next;
        end;
        oTable.First;
        oTable.EnableControls;
      end;
    end
    else
    begin
      SQLString := ' (MOV_ID = ' + mov_id + ') ';
      str := 'SElect * from VENDAS where ' + SQLString + ' order by data';
      oVendas.oTable := DevolveQuery(str, Dmadofinan.PATH_ESCRITOR, '',
        oVendas.oTable);
      with oVendas do
      begin
        oTable.First;
        while not oTable.eof do
        begin
          FuncaoSoma(Campos, oTable, false);
          oTable.next;
        end;
        oTable.First;
        oTable.EnableControls;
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
  with Dmadofinan do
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
  str, datastring, SQLString: string;
  ClassTeste: TServerMethods1Client;
  jsonclass: ClassAdoParse; // .Create;
  arrayjson: TJsonArray;
  condicao_mestre_detalhe: string;
  detal1, detal2, detalcentro: String;
  _beforedelete, _afterdelete: TDataSetNotifyEvent;
begin

  with Dmadofinan do
  begin
    with oMestre do
    begin
      oTable.DisableControls;
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          Campos.Total[i] := 0;
    end;

    // rotinas para testar filtros detalhes que "mandam " no mestre
    detal1 := oPesquisa.Criterio['Detalhe1'].dump;
    detal2 := oPesquisa.Criterio['Detalhe2'].dump; // <> '' then
    detalcentro := oPesquisa.Criterio['DetalheCentro'].dump; // <> '' then
    tret := false;
    if (detal1 <> '') or (detal2 <> '') or (detalcentro <> '') then
      tret := true;
    if tret then
    begin
      if Assigned(oMestre.oTable.BeforeDelete) then
      begin
        _beforedelete := oMestre.oTable.BeforeDelete;
        oMestre.oTable.BeforeDelete := nil;
      end
      else
        _beforedelete := nil;
      if Assigned(oMestre.oTable.AfterDelete) then
      begin
        _afterdelete := oMestre.oTable.AfterDelete;
        oMestre.oTable.AfterDelete := nil;
      end
      else
        _afterdelete := nil;
    end;

    if (tdata2 = null) or (tdata2 < tdata1) then
      tdata2 := tdata1;

    inicio := tdata1;
    fim := tdata2;

    SQLString := '';
    if (TipoConta = 1) then
      SQLString := ' (DATA >= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata1) +
        ''') ) AND (DATA <= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata2) +
        ''') ) ' + ' AND (TIPO = ''P'') '
    else
      SQLString := ' (DATA >= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata1) +
        ''') ) AND (DATA <= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata2) +
        ''') ) ' + ' AND (TIPO = ''R'') ';

    datastring := oPesquisa.Criterio['Mestre'].dump;
    if (datastring <> '') then
      SQLString := SQLString + ' AND ' + datastring;

    datastring := '';
    if (TipoConta = 1) then
      datastring := oPesquisa.Criterio['Mestre'].dump_strsql_manual('DEBITO')
    else
      datastring := oPesquisa.Criterio['Mestre'].dump_strsql_manual('CREDITO');
    if (datastring <> '') then
      SQLString := SQLString + ' AND ' + datastring;

    str := 'SElect * from mov_pgrc where ' + SQLString + ' order by data';
    // arrayjson := ClassTeste.AdoQuery(UD_SERVER+PATH_ESCRITOR,str,'IPGRC1');
    // oMestre.oTable := jsonclass.JSontoAdoDataSet(TAdoDAtaSet(OMestre.oTable),arrayjson);

    oMestre.oTable := DevolveQuery(str, Dmadofinan.PATH_ESCRITOR, 'IPGRC1',
      oMestre.oTable);

    with (oMestre.oTable as TADODataSet) do
    begin
      // active := true;
      // first;

      while not eof do
      begin
        if tret then
        begin
          if not TFinancFiltro.FiltrosDetalhesMandamNoMestre(detal1, detal2,
            detalcentro, oMestre.oTable) then
          begin
            delete;
            continue;
          end;
        end;
        FuncaoSoma(oMestre.Campos, oMestre.oTable, false);
        next;
      end;
      if tret then
      begin
        if Assigned(_beforedelete) then
          oMestre.oTable.BeforeDelete := _beforedelete;
        if Assigned(_afterdelete) then
          oMestre.oTable.AfterDelete := _afterdelete;
      end;

      EnableControls;
    end;
    oMestre.ColocaTotal;

  end;
end;

class procedure TFinancFiltro.FiltroFinan(tdata1, tdata2: TDateTime);

var
  tmestre: integer;

  i, j: integer;
  tret, tret1, tret2: boolean;
  bMark: TBookMark;
  datastring, SQLString: string;
  AdoSoma: TADODataSet;
  str, strsum, strgroup: string;
begin
  with Dmadofinan do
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

    SQLString := ' (DATA >= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata1) +
      ''') ) AND (DATA <= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata2) +
      ''') ) ' + ' AND (TP_FIN = .t.)  AND (TIPO = ''R'') ';

    datastring := oPesqFin.Criterio['Geral'].dump;
    if (datastring <> '') then
      SQLString := SQLString + ' AND ' + datastring;

    datastring := '';

    datastring := oPesqFin.Criterio['Geral'].dump_strsql_manual('DEBITO');
    if (datastring <> '') then
      SQLString := SQLString + ' AND ' + datastring;

    oReceber.oTable := DevolveQuery('SElect * from mov_fin where ' + SQLString +
      ' order by data ', Dmadofinan.PATH_ESCRITOR, 'IFIN1', oReceber.oTable);

    AdoSoma := TADODataSet.create(nil);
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
      SQLString, Dmadofinan.PATH_ESCRITOR, '', AdoSoma);

    with (AdoSoma as TADODataSet) do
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
        next;
      end;

    end;

    SQLString := '';

    datastring := oPesqFin.Criterio['Geral'].dump;
    SQLString := ' (DATA >= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata1) +
      ''') ) AND (DATA <= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata2) +
      ''') ) ' + 'AND (TP_FIN = .t.)  AND (TIPO = ''P'') ';
    if (datastring <> '') then
      SQLString := SQLString + ' AND ' + datastring;

    datastring := '';
    datastring := oPesqFin.Criterio['Geral'].dump_strsql_manual('CREDITO');
    if (datastring <> '') then
      SQLString := SQLString + ' AND ' + datastring;

    oPagar.oTable := DevolveQuery('SElect * from mov_fin where ' + SQLString +
      ' order by data ', Dmadofinan.PATH_ESCRITOR, 'IFIN1', oPagar.oTable);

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
      SQLString, Dmadofinan.PATH_ESCRITOR, '', AdoSoma);

    with (AdoSoma as TADODataSet) do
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
        next;
      end;

    end;

    (oReceber.oTable as TADODataSet).EnableControls;
    (oPagar.oTable as TADODataSet).EnableControls;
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
  with Dmadofinan do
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

    sqlstring_cr := ' (DATA >= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata1) +
      ''') ) AND (DATA <= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata2) +
      ''') ) ' + ' AND (DBCR = ''C'') ';

    sqlstring_db := ' (DATA >= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata1) +
      ''') ) AND (DATA <= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata2) +
      ''') ) ' + ' AND (DBCR = ''D'') ';

    datastring := oPesqDbCr.Criterio['Geral'].dump;
    if (datastring <> '') then
    begin
      sqlstring_cr := sqlstring_cr + ' AND ' + datastring;
      sqlstring_db := sqlstring_db + ' AND ' + datastring;
    end;

    str := 'SElect * from ctacentr where ' + sqlstring_db + ' order by data';
    oDebito.oTable := DevolveQuery(str, Dmadofinan.PATH_ESCRITOR, '',
      oDebito.oTable);

    str := 'SElect * from ctacentr where ' + sqlstring_cr + ' order by data';
    oCredito.oTable := DevolveQuery(str, Dmadofinan.PATH_ESCRITOR, '',
      oCredito.oTable);

    with oDebito.oTable do
    begin

      while not(eof = true) do
      begin
        FuncaoSoma(oDebito.Campos, oDebito.oTable, false);
        next;
      end;
    end;
    with oCredito.oTable do
    begin
      while not(eof = true) do
      begin
        FuncaoSoma(oCredito.Campos, oCredito.oTable, false);
        next;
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
      tid := 1;
      tmov_id := 1;
      if (not Dmadofinan.SQLConnection1.Connected) then
        Dmadofinan.SQLConnection1.Connected := true;
      ClassTeste := TServerMethods1Client.create
        (Dmadofinan.SQLConnection1.DBXConnection);
      str := 'Select MAX(ID),MAX(MOV_ID)  from ' + nometabela;
      arrayjson := ClassTeste.PesquisaNomes(Dmadofinan.UD_SERVER +
        Dmadofinan.PATH_ESCRITOR, str, '');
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
  with Dmadofinan do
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
  with Dmadofinan do
  begin
    result := true;
    if not DataSet.Modified then
      exit;
    if not(DataSet.State in [dsEdit, dsInsert]) then
      exit;
    if TipoConta = 1 then
      temissor := Ache_Emissor(DataSet.FieldByName('CREDITO').AsString)
    else
      temissor := Ache_Emissor(DataSet.FieldByName('DEBITO').AsString);

    DataSet.FieldByName('EMISSOR').AsString := temissor;

    // FuncaoSub(oMestre.Campos,DataSet as TTable1);

    if (DataSet.State in [dsInsert]) then
    begin
      if TipoConta = 1 then
        DataSet.FieldByName('TIPO').AsString := 'P'
      else if TipoConta = 2 then
        DataSet.FieldByName('TIPO').AsString := 'R';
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
            FieldByName('DEBITO').AsString :=
              DataSet.FieldByName('CREDITO').AsString
          else
            FieldByName('CREDITO').AsString :=
              DataSet.FieldByName('DEBITO').AsString;
          FieldByName('DOC_FISC').AsString :=
            DataSet.FieldByName('DOC_FISC').AsString;
          FieldByName('DATA_EMI').asDateTime := DataSet.FieldByName('DATA_EMI')
            .asDateTime;
          if FieldByName('EMISSOR').AsString <> DataSet.FieldByName('EMISSOR').AsString
          then
            FieldByName('FORN').AsString :=
              Ache_Descricao(DataSet.FieldByName('EMISSOR').AsString);
          FieldByName('EMISSOR').AsString :=
            DataSet.FieldByName('EMISSOR').AsString;

          Post;
          next;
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
          FieldByName('DOC_FISC').AsString :=
            DataSet.FieldByName('DOC_FISC').AsString;
          FieldByName('DATA_EMI').asDateTime := DataSet.FieldByName('DATA_EMI')
            .asDateTime;
          FieldByName('EMISSOR').AsString :=
            DataSet.FieldByName('EMISSOR').AsString;
          Post;
          next;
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
            FieldByName('DOC').AsString :=
              DataSet.FieldByName('DOC_FISC').AsString;
            FieldByName('DATA').asDateTime := DataSet.FieldByName('DATA_EMI')
              .asDateTime;
            FieldByName('FIRMA').AsString :=
              DataSet.FieldByName('EMISSOR').AsString;
            Post;
            next;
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
  with Dmadofinan do
  begin
    result := true;
    // irá funcionar como no pós
    with DataSet do
    begin
      FieldByName('TP_FIN').asBoolean := true;
      if TipoConta = 1 then
      begin
        FieldByName('TIPO').AsString := 'P';
        if FieldByName('HIST').AsString = '' then
          FieldByName('HIST').AsString := 'PAGAMENTO';
        FieldByName('DEBITO').AsString := oMestre.oTable.FieldByName
          ('CREDITO').AsString;
      end
      else
      begin
        FieldByName('TIPO').AsString := 'R';
        if FieldByName('HIST').AsString = '' then
          FieldByName('HIST').AsString := 'RECEBIMENTO';
        FieldByName('CREDITO').AsString := oMestre.oTable.FieldByName
          ('DEBITO').AsString;
      end;
      FieldByName('DOC_FISC').AsString := oMestre.oTable.FieldByName
        ('DOC_FISC').AsString;
      FieldByName('DATA_EMI').asDateTime := oMestre.oTable.FieldByName
        ('DATA_EMI').asDateTime;
      FieldByName('EMISSOR').AsString := oMestre.oTable.FieldByName
        ('EMISSOR').AsString;
      FieldByName('VENC').asDateTime := FieldByName('DATA').asDateTime;
      tmestre := oMestre.oTable.FieldByName('MOV_ID').AsInteger;

      FieldByName('OUTRO_ID').AsInteger := tmestre;

    end;

  end;
end;

function Pre_Inc_Det2(DataSet: TDataSet): boolean;
var
  tmestre: integer;
begin
  with Dmadofinan do
  begin
    result := true;
    with DataSet do
    begin
      FieldByName('TP_FIN').asBoolean := false;
      FieldByName('DATA_EMI').asDateTime := oMestre.oTable.FieldByName
        ('DATA_EMI').asDateTime;
      FieldByName('DOC_FISC').AsString := oMestre.oTable.FieldByName
        ('DOC_FISC').AsString;
      FieldByName('EMISSOR').AsString := oMestre.oTable.FieldByName
        ('EMISSOR').AsString;
      tmestre := oMestre.oTable.FieldByName('MOV_ID').AsInteger;
      FieldByName('OUTRO_ID').AsInteger := tmestre;
    end;
  end;
end;

function Pre_Inc_Finan(DataSet: TDataSet): boolean;
var
  tmestre: integer;
begin
  with Dmadofinan do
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
          FieldByName('TIPO').AsString := 'P';
        end
        else if DataSet.Name = 'RMOV_FIN' then
        begin
          FieldByName('TIPO').AsString := 'R';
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
    if (Dmadofinan.oMestre.oTable.FieldByName('MOV_ID').AsInteger = FieldByName
      ('OUTRO_ID').AsInteger) then
    begin
      BeforePost := nil;
      Edit;
      FieldByName('OUTRO_ID').AsInteger := 0;
      GraveRegistro(DataSet, Dmadofinan.PATH_ESCRITOR, Copy(DataSet.Name, 2));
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
    if (Dmadofinan.oMestre.oTable.FieldByName('MOV_ID').AsInteger = FieldByName
      ('MOV_ID').AsInteger) then
    begin
      tBeforePost := BeforePost;
      BeforePost := nil;
      Edit;
      FieldByName('MOV_ID').AsInteger := 0;
      GraveRegistro(DataSet, Dmadofinan.PATH_ESCRITOR, Copy(DataSet.Name, 2));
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
  if (not Dmadofinan.SQLConnection1.Connected) then
    Dmadofinan.SQLConnection1.Connected := true;
  ClassTeste := TServerMethods1Client.create
    (Dmadofinan.SQLConnection1.DBXConnection);
  str := 'Select MOV_ID from CTACENTR where (MOV_ID = ' +
    inttostr(tmestre) + ')';
  arrayjson := ClassTeste.PesquisaNomes(Dmadofinan.UD_SERVER +
    Dmadofinan.PATH_ESCRITOR, str, 'ICTAC4');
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
  if (not Dmadofinan.SQLConnection1.Connected) then
    Dmadofinan.SQLConnection1.Connected := true;
  ClassTeste := TServerMethods1Client.create
    (Dmadofinan.SQLConnection1.DBXConnection);
  str := 'Select MOV_ID from MOVEST where (MOV_ID = ' + inttostr(tmestre) + ')';
  arrayjson := ClassTeste.PesquisaNomes(Dmadofinan.UD_SERVER +
    Dmadofinan.PATH_ESCRITOR, str, 'IMES6');
  if not arrayjson.null then
    result := true;
end;

end.
