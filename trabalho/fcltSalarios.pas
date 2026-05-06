unit fcltSalarios;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, adodb, db, funcoes_server,
  funcoes_transf_dbf, funcoes_trab_cliente,
  Vcl.Grids, Vcl.DBGrids, Vcl.ComCtrls, Vcl.Buttons, ntableado,
  funcoes_conversao, JSon, funcoes_uti, eventos_setget_text,funcoes_uti_API;

type
  TfrmSalarios = class(TForm)
    dtData1: TDateTimePicker;
    SpeedButton1: TSpeedButton;
    SpeedButton2: TSpeedButton;
    PageControl1: TPageControl;
    TabSheet1: TTabSheet;
    dbgMestre: TDBGrid;
    dsCad: TDataSource;
    TabSheet2: TTabSheet;
    DBGSalarios: TDBGrid;
    dsSalarios: TDataSource;
    SpeedButton3: TSpeedButton;
    sbRegraveSalarios: TSpeedButton;
    procedure FormCreate(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure PageControl1Change(Sender: TObject);
    procedure SpeedButton2Click(Sender: TObject);
    procedure SpeedButton3Click(Sender: TObject);
    procedure sbRegraveSalariosClick(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
  private
    { Private declarations }
    adosalarios: TadoDataSet;
    adosalariostrab: TadoDataSet;
    adosalmin: TadoDataSet;
    adocltcad,adocltreaj: TadoDataSet;
    oAtualFolha: TAtualizaFolha_Cliente;
    oMestre, oSalarios: TADOFiltroEspecial;
    inicio, fim: tDate;

    function ConstruaTabelaVirtualNova(adocltcad: TadoDataSet): TadoDataSet;

  public
    { Public declarations }
  end;

var
  frmSalarios: TfrmSalarios;

implementation

uses u_dmadofinan;

{$R *.dfm}

procedure TfrmSalarios.FormCreate(Sender: TObject);
begin
  dtData1.Date := Date;
  adosalarios := TadoDataSet.create(SELF);
  adosalmin := TadoDataSet.create(SELF);
  adosalariostrab := TadoDataSet.create(SELF);

  oAtualFolha := TAtualizaFolha_Cliente.create(SELF);
  oAtualFolha.diretoriobase := dmadofinan.PATH_BASICO;
  oAtualFolha.Gera_Arquivo();
  oAtualFolha.Enche_TabCodigo;

  oMestre := TADOFiltroEspecial.create(SELF);
  adocltcad := TadoDataSet.create(SELF);
  oSalarios := TADOFiltroEspecial.create(SELF);
  adocltreaj := TAdoDataset.Create(self);
end;

procedure TfrmSalarios.FormDestroy(Sender: TObject);
begin
  oAtualFolha.Destroy;
  adosalarios.Destroy;
  adosalariostrab.Destroy;
  adosalmin.Destroy;
  oMestre.Destroy;
  osalarios.Destroy;
  adocltreaj.Destroy;
end;

procedure TfrmSalarios.PageControl1Change(Sender: TObject);
var
  i: integer;
  inicioano, fimano: tDate;
  aa, mm, dd: word;
  tsalbaseant: double;
  tdataant: tDate;
  tsalbase: double;
begin
  With (Sender as TPageControl) do
  begin
    if TabIndex = 1 then
    begin
      dsSalarios.DataSet := ConstruaTabelaVirtualNova(adocltcad);

    end;
  end;

end;

procedure TfrmSalarios.sbRegraveSalariosClick(Sender: TObject);
var
  bMark: TBytes;
  adosalgraveTrab, adoSalGeral: TadoDataSet;
  oArray: TJSONArray;
  str: string;
  velhocursor: TCursor;
  nometabela: string;
begin
  if oMestre.oTable.RecordCount = 0 then
  begin
    ShowMessage('Consulte Antes');
    exit;
  end;
  velhocursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  bMark := oMestre.oTable.GetBookmark;
  oMestre.oTable.DisableControls;
  adoSalGeral := TadoDataSet.create(nil);
  adoSalGeral := DevolveQuery('SELECT * FROM SALGERAL where id = null',
    dmadofinan.PATH_TRABALHO, '', adoSalGeral);
  with oMestre.oTable do
  begin
    First;
    while not eof do
    begin
      adosalgraveTrab := ConstruaTabelaVirtualNova(oMestre.oTable);
      oArray := TJSONArray.create;
      while not adosalgraveTrab.eof do
      begin
        adoSalGeral.Insert;
        adoSalGeral.FieldbyName('ID').AsInteger := adoSalGeral.RecordCount + 1;
        adoSalGeral.FieldbyName('TRAB').AsString :=
          oMestre.oTable.FieldbyName('CODIGO').AsString;
        adoSalGeral.FieldbyName('DEMI').AsDatetime :=
          oMestre.oTable.FieldbyName('DEMI').AsDatetime;
        adoSalGeral.FieldbyName('ADMI').AsDatetime :=
          oMestre.oTable.FieldbyName('ADMI').AsDatetime;
        adoSalGeral.FieldbyName('DATA').AsDatetime :=
          adosalgraveTrab.FieldbyName('DATA').AsDatetime;
        adoSalGeral.FieldbyName('VALOR').AsFloat :=
          adosalgraveTrab.FieldbyName('VALOR').AsFloat;
        adoSalGeral.FieldbyName('INICIO').AsDatetime :=
          adosalgraveTrab.FieldbyName('INICIO').AsDatetime;
        adoSalGeral.FieldbyName('FIM').AsDatetime :=
          adosalgraveTrab.FieldbyName('FIM').AsDatetime;

        //adoSalGeral.FieldbyName('REAJUST').AsFloat :=
         // adosalgraveTrab.FieldbyName('REAJ_REAL').AsFloat;
        adoSalGeral.FieldbyName('FATOR').AsFloat :=
          adosalgraveTrab.FieldbyName('FATOR').AsFloat;
        adoSalGeral.POST;
        str := ConstruaInclusao(adoSalGeral, 'SALGERAL');
        oArray.Add(str);
        adosalgraveTrab.Next;
      end;
      if oArray.Count > 0 then
      begin
        try
          GenericoAdoEdite('DELETE FROM SALGERAL WHERE TRAB = ' +
            QUOTEDSTR(oMestre.oTable.FieldbyName('CODIGO').AsString),
            dmadofinan.PATH_TRABALHO);
          GenericoAdoEditeDiversos(oArray, dmadofinan.PATH_TRABALHO);
        except
          ShowMessage('Erro ao gravar');
          Screen.Cursor := velhocursor;
          exit;
        end;
      end;
     // oArray.Free;
      Next;
    end;
    try
      GenericoAdoEdite('UPDATE SALGERAL SET id = recno()',
        dmadofinan.PATH_TRABALHO);
    except

    end;

  end;
  oMestre.oTable.GotoBookmark(bMark);
  oMestre.oTable.EnableControls;
  adoSalGeral.Destroy;

  Screen.Cursor := velhocursor;
end;

procedure TfrmSalarios.SpeedButton1Click(Sender: TObject);
var
  i, j, ind, z: integer;
  strgroup, sqlstring, datastring, str, strreaj, strferias, strcltcad: string;
  adocltferias, adocltdecimo, adocltdecComp13: TadoDataSet;
  fator, tsalbase: double;

  oldcursor: smallint;
  numero_fields: integer;

  aa, mm, dd: word;

begin

 str := 'SELECT  CLTREAJ.* ' + ' FROM   REAJUSTE as CLTREAJ ' +
    ' ORDER BY CLTREAJ.trab, CLTREAJ.data ';
  adocltreaj := TADODataSet.create(SELF);
  adocltreaj := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adocltreaj);


  oAtualFolha.salmin := oAtualFolha.Valor_SalMin(dtData1.Date);

  DecodeDAte(dtData1.Date, aa, mm, dd);
  inicio := EncodeDate(aa - 3, 01, 01);
  fim := dtData1.Date; // EncodeDate(aa, 12, 31);

  oldcursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  try

    adosalmin := DevolveQuery('SELECT * FROM TABSAL ORDER BY DATA',
      dmadofinan.PATH_TRABALHO, '', adosalmin);

  {  adosalarios := DevolveQuery('SELECT * FROM CLTREAJ ORDER BY TRAB,DATA',
      dmadofinan.PATH_TRABALHO, '', adosalarios);
   }

   adosalarios := DevolveQuery('SELECT * FROM SALGERAL WHERE ID = null',
      dmadofinan.PATH_TRABALHO, '', adosalarios);

 {   adosalariostrab.Clone(adosalarios);
    adosalariostrab.Recordset := nil;
    adosalariostrab.Fields.Clear;

    with adosalariostrab.FieldDefs.AddFieldDef do
    begin
      Name := 'SALMin_ANT';
      DataType := ftBCD;
    end;
    with adosalariostrab.FieldDefs.AddFieldDef do
    begin
      Name := 'RESIDUO';
      DataType := ftBCD;
    end;
    with adosalariostrab.FieldDefs.AddFieldDef do
    begin
      Name := 'ATUAR';
      DataType := ftBoolean;
    end;
    with adosalariostrab.FieldDefs.AddFieldDef do
    begin
      Name := 'Min_CALC';
      DataType := ftBCD;
    end;
    with adosalariostrab.FieldDefs.AddFieldDef do
    begin
      Name := 'REAJ_CALC';
      DataType := ftFloat;
    end;
    with adosalariostrab.FieldDefs.AddFieldDef do
    begin
      Name := 'SAL_CALC';
      DataType := ftBCD;
    end;

    adosalariostrab.CreateDataSet;
  }
    strcltcad :=
      'SELECT inscpis ,numero,  substr(GLECAD,1,2) as FAZENDA, nomecad as NOME, admi, demi, codcad as CODIGO, setor, '
      + 'sexo, nasc, cod_admi, carttrab, serie, cartident,  opcao,  cta_fgts, ult_atual, cbo, categoria,'
      + '  dtafgts, mensalista, cpf, ' +
      'estcivil, cor,  ncidade, nuf,  end_rua, end_cid, end_uf, end_cep ,' +
      '  banco1, conta1, agencia1, bcoagcc, banco_ok, salbase,grauinst ' +
      ' FROM   CLTCAD WHERE ' +
      '  ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 8) >= '''
      + formatDateTime('yyyymmdd', inicio) + '''))  AND ' +
      '  ( alltrim(dtos(CLTCAD.prazo)) = '''') AND ' +
      '  (substr(dtos(CLTCAD.admi), 1, 6) <= ''' + formatDateTime('yyyymm',
      fim) + ''') ';

    adocltcad := TadoDataSet.create(SELF);
    adocltcad := DevolveQuery(strcltcad, dmadofinan.PATH_TRABALHO, '',
      adocltcad);
  finally
    Screen.Cursor := oldcursor;

  end;
  with oMestre do
  begin
    oTable := adocltcad;
    dsCad.DataSet := oTable;
  end;

  dbgMestre.Visible := false;
  oMestre.DbGrid := dbgMestre;

  numero_fields := 6;
  with oMestre do
  begin
    Campos.Clear;
    for i := 2 to numero_fields do // adotempo.FieldDefs.Count - 1 do
    begin
      Campos.Add(''); // ('NUMERO','Numero',6,false,0)
      Campos.Total[Campos.Count - 1] := 0;
      Campos.Campo[Campos.Count - 1] := adocltcad.FieldDefs[i].DisplayName;
      Campos.Cabecalho[Campos.Count - 1] :=
        uppercase(adocltcad.FieldDefs[i].DisplayName);
      if adocltcad.FieldDefs[i].Size > 0 then
        Campos.Tamanho[Campos.Count - 1] := adocltcad.FieldDefs[i].Size;
      if (adocltcad.FieldDefs[i].DataType = ftBCD) then
      begin
        if uppercase(adocltcad.FieldDefs[i].DisplayName) = 'NUMERO' then
        begin
          Campos.Soma[Campos.Count - 1] := false;
          Campos.Tamanho[Campos.Count - 1] := 10;
        end
        else
        begin
          Campos.Soma[Campos.Count - 1] := true;
          Campos.Tamanho[Campos.Count - 1] := 12;
        end;
      end
      else
        Campos.Soma[Campos.Count - 1] := false;
    end;
  end;

  oMestre.DbGrid.DataSource := dsCad;
  oMestre.ConfigureDBGrid;

  if (oMestre.oTable.Fields.FindField('NUMERO') <> nil) then
    with oMestre.oTable.Fields.FindField('NUMERO') as TBCDField do
      DisplayFormat := '#,###,##0';

  // Monte na raça o detalhe

  dbgMestre.Visible := true;

  with oSalarios do
  begin
    oTable := adosalarios;//adosalariostrab;
    dsSalarios.DataSet := oTable;
  end;

  oSalarios.Campos.Clear;
  oSalarios.Campos.AddValores('DATA', 'Data', 10, false, 0);
  oSalarios.Campos.AddValores('VALOR', 'Salario Base', 12, false, 0);
  oSalarios.Campos.AddValores('FATOR', 'Fator', 12, false, 0);
  oSalarios.Campos.AddValores('INICIO', 'Inicio', 10, false, 0);
  oSalarios.Campos.AddValores('FIM', 'Fim', 10, false, 0);
 { oSalarios.Campos.AddValores('VLRSALBASE', 'Salario Base', 12, false, 0);
  oSalarios.Campos.AddValores('REAJ', 'Indice Reaj(%)', 12, false, 0);
  oSalarios.Campos.AddValores('REAJ_CALC', 'Reaj Calc', 12, false, 0);
  oSalarios.Campos.AddValores('REAJ_REAL', 'Reaj Real', 12, false, 0);
  oSalarios.Campos.AddValores('FATOR_REAL', 'Fator', 12, false, 0);
  oSalarios.Campos.AddValores('PERCCONF', '%CONF', 12, false, 0);
  oSalarios.Campos.AddValores('SAL_CALC', 'salario Calc', 12, false, 0);
  oSalarios.Campos.AddValores('RESIDUO', 'RESIDUO', 12, false, 0);
  oSalarios.Campos.AddValores('MIN_CALC', 'MINIMO calc', 6, false, 0);
  oSalarios.Campos.AddValores('VLRSALMIN', 'Salario Minimo', 12, false, 0);

  oSalarios.Campos.AddValores('SALMIN_ANT', 'SM Anterior', 12, false, 0);

  oSalarios.Campos.AddValores('ATUAR', 'ATUAR', 6, false, 0);
  }
  DBGSalarios.Visible := false;
  oSalarios.DbGrid := DBGSalarios;

  oSalarios.DbGrid.DataSource := dsSalarios;
  oSalarios.ConfigureDBGrid;
 { if (oSalarios.oTable.Fields.FindField('REAJ') <> nil) then
    with oSalarios.oTable.Fields.FindField('REAJ') as TBCDField do
      DisplayFormat := '##,##0.00000';
  if (oSalarios.oTable.Fields.FindField('REAJ_CALC') <> nil) then
    with oSalarios.oTable.Fields.FindField('REAJ_CALC') as TFloatField do
      DisplayFormat := '##,##0.00000';
  if (oSalarios.oTable.Fields.FindField('REAJ_real') <> nil) then
    with oSalarios.oTable.Fields.FindField('REAJ_real') as TFloatField do
      DisplayFormat := '##,##0.000000';
  }
  if (oSalarios.oTable.Fields.FindField('VALOR') <> nil) then
    with oSalarios.oTable.Fields.FindField('VALOR') as TBCDField do
      DisplayFormat := '#,###,##0.00';

  if (oSalarios.oTable.Fields.FindField('FATOR') <> nil) then
    with oSalarios.oTable.Fields.FindField('FATOR') as TBCDField do
      DisplayFormat := '###0.0000';

  DBGSalarios.Visible := true;

end;



function TfrmSalarios.ConstruaTabelaVirtualNova(adocltCad: TadoDataSet)
  : TadoDataSet;

var
  i: integer;
  str: string;
  salmin, tsal, tperc_confianca, salmin_calc, residuo, fator,
    tperc_reaj: Double;
  dircampotrabalho: string;
  adoSalGeral: TADODataSet;
  ttrab: string;
  ultimoajuste: Tdate;
  connstr: string;
  oArray: TJSONArray;
   adoReajTrab: TADODataSet;
  strcltcad: string;
  inicio, fim: Tdate;
 // aa, mm, dd: word;
  vlrsalmin_ant, sinaliza: Double;
begin

  // oAtualFolha.salmin := oAtualFolha.Valor_SalMin(dtData1.Date);

{  DecodeDAte(dtData1.Date, aa, mm, dd);
  inicio := EncodeDate(aa - 3, 01, 01);
  fim := dtData1.Date; // EncodeDate(aa, 12, 31);

{  strcltcad :=
    'SELECT inscpis ,numero,  substr(GLECAD,1,2) as FAZENDA, nomecad as NOME, admi, demi, codcad as CODIGO, setor, '
    + 'sexo, nasc, cod_admi, carttrab, serie, cartident,  opcao,  cta_fgts, ult_atual, cbo, categoria,'
    + '  dtafgts, mensalista, cpf, numero,' +
    'estcivil, cor,  ncidade, nuf,  end_rua, end_cid, end_uf, end_cep ,' +
    '  banco1, conta1, agencia1, bcoagcc, banco_ok, salbase,grauinst ' +
    ' FROM   CLTCAD WHERE ' +
    '  ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 8) >= '''
    + formatDateTime('yyyymmdd', inicio) + '''))  AND ' +
    '  ( alltrim(dtos(CLTCAD.prazo)) = '''') AND ' +
    '  (substr(dtos(CLTCAD.admi), 1, 6) <= ''' + formatDateTime('yyyymm',
    fim) + ''') ';

  adocltcad := TADODataSet.create(SELF);
  adocltcad := DevolveQuery(strcltcad, dmadofinan.PATH_TRABALHO, '', adocltcad);
 }

 { ofolha := TAtualizaFolha_Cliente.create(nil);
  ofolha.diretoriobase := dmadofinan.PATH_BASICO;

  ofolha.Gera_Arquivo;
  }
  {try
    GenericoAdoEdite('DELETE FROM SALGERAL ', dmadofinan.PATH_TRABALHO);

  except
    Showmessage('Erro ao deletar SALGERAL');
  end;
   }
  adoSalGeral := TADODataSet.create(nil);
  adoSalGeral := DevolveQuery('SELECT * FROM SALGERAL where id = null',
    dmadofinan.PATH_TRABALHO, '', adoSalGeral);

  // dircampotrabalho := dmadofinan.UD_MAPCLIENTE + '\DADOS';

  oArray := TJSONArray.create;
  adoReajTrab := TADODataSet.create(nil);


  adoReajTrab.Clone(adocltreaj);
  adoReajTrab.recordset := nil;
  with adoReajTrab.FieldDefs.AddFieldDef do
  begin
    Name := 'SALMIN_ANT';
    DataType := ftBCD;
  end;
  with adoReajTrab.FieldDefs.AddFieldDef do
  begin
    Name := 'SALMIN_ATU';
    DataType := ftBCD;
  end;
  with adoReajTrab.FieldDefs.AddFieldDef do
  begin
    Name := 'NOVO';
    DataType := ftBoolean;
  end;
  adoReajTrab.CreateDataSet;

 // while not adocltcad.eof do
  with adocltcad do
  begin

    // tsalbase := adocltcad.FieldbyName('SALBASE').AsFloat;

    // posiciona salariominimo
    adosalmin.First;
    while (not adosalmin.eof) and (adosalmin.FieldbyName('DATA').AsDatetime <
      adocltcad.FieldbyName('ADMI').AsDatetime) do
    begin
      adosalmin.Next;
    end;
    while (adosalmin.FieldbyName('DATA').AsDatetime > adocltcad.FieldbyName
      ('ADMI').AsDatetime) and (not adosalmin.Bof) do
    begin
      adosalmin.Prior;
    end;

    adocltreaj.Filter := 'TRAB = ''' + adocltcad.FieldbyName('CODIGO')
      .AsString + '''';
    adocltreaj.Filtered := true;

    adoReajTrab.Recordset := nil;
    adoReajTrab.CreateDataSet;

    adocltreaj.First;
    while not adocltreaj.eof do
    begin
      try
        adoReajTrab.Insert;
        for i := 0 to adocltreaj.FieldCount - 1 do
        begin
          if (adoReajTrab.FieldDefs.IndexOf(adocltreaj.Fields[i]
            .DisplayName) < 0) then
            continue;
          if (adocltreaj.FieldDefs[i].DataType = ftBCD) then
          begin
            adoReajTrab.FieldbyName(adocltreaj.Fields[i].DisplayName).AsFloat :=
              adocltreaj.Fields[i].AsFloat;
          end
          else
            adoReajTrab.FieldbyName(adocltreaj.Fields[i].DisplayName).Value :=
              adocltreaj.Fields[i].Value;
        end;
        adoReajTrab.FieldbyName('SALMIN_ATU').AsFloat :=
          oAtualfolha.Valor_SalMin(adocltreaj.FieldbyName('DATA').AsDatetime);

        adoReajTrab.POST;
      except
        Showmessage('Erro Linha 9280 frelcltprod');
      end;
      adocltreaj.Next;
    end;
    // sicroniza tabela reajuste com a do salario minimo
    vlrsalmin_ant := 0;

    while not adosalmin.eof do
    begin
      if (adocltcad.FieldbyName('DEMI').AsDatetime > strtodate('01/01/1900'))
      then
        if (adosalmin.FieldbyName('DATA').AsDatetime > adocltcad.FieldbyName
          ('DEMI').AsDatetime) then
        begin
          break;
        end;
      if (vlrsalmin_ant <> 0) and
        (vlrsalmin_ant = adosalmin.FieldbyName('VALOR').AsFloat) then
      begin
        adosalmin.Next;
        continue;
      end;

      adoReajTrab.Filter := '(DATA >= #' + formatDateTime('dd/mm/yyyy',
        PrimeiroDiaMes(adosalmin.FieldbyName('DATA').AsDatetime)) + '#) AND ' +
        '(DATA <= #' + formatDateTime('dd/mm/yyyy',
        UltimoDiaMes(adosalmin.FieldbyName('DATA').AsDatetime)) + '#) ';
      adoReajTrab.Filtered := true;
      if adoReajTrab.RecordCount = 0 then
      begin
        adoReajTrab.Insert;
        adoReajTrab.FieldbyName('TRAB').AsString :=
          adocltcad.FieldbyName('CODIGO').AsString;
        if (adosalmin.FieldbyName('DATA').AsDatetime < adocltcad.FieldbyName
          ('ADMI').AsDatetime) then
          adoReajTrab.FieldbyName('DATA').AsDatetime :=
            adocltcad.FieldbyName('ADMI').AsDatetime
        else
          adoReajTrab.FieldbyName('DATA').AsDatetime :=
            adosalmin.FieldbyName('DATA').AsDatetime;

        adoReajTrab.FieldbyName('SALMIN_ATU').AsFloat :=
          adosalmin.FieldbyName('VALOR').AsFloat;

        adoReajTrab.FieldbyName('SALMIN_ANT').AsFloat := vlrsalmin_ant;
        adoReajTrab.FieldbyName('NOVO').AsBoolean := true;
        adoReajTrab.POST;
      end
      else
      begin
         adoReajTrab.Edit;
         adoReajTrab.FieldbyName('SALMIN_ATU').AsFloat :=
         adosalmin.FieldbyName('VALOR').AsFloat;
         adoReajTRab.FieldbyName('NOVO').AsBoolean := false;
         adoReajTrab.FieldbyName('SALMIN_ANT').AsFloat := vlrsalmin_ant;
         adoReajTrab.POST;
      end;
      adoReajTrab.Filtered := false;
      vlrsalmin_ant := adosalmin.FieldbyName('VALOR').AsFloat;
      adosalmin.Next;
    end;

    ttrab := adocltcad.FieldbyName('CODIGO').AsString;
    fator := adocltcad.FieldbyName('SALBASE').AsFloat;
    tperc_confianca := 0;
    salmin_calc := 0;
    residuo := 0;
    tsal := 0;

    // acrescente as datas de realuste de mínimo quando não houver sido declarada
    adoReajTrab.Sort := 'DATA';

    adoReajTrab.First;
    inicio := adocltcad.FieldByName('ADMI').AsDateTime;
    if inicio > adoReajTrab.FieldByName('DATA').AsDateTime then
       inicio := adoReajTrab.FieldByName('DATA').AsDateTime;
     sinaliza := 0;
    with adoReajTrab do
    begin
      while not eof do
      begin
        if (FieldbyName('NOVO').AsBoolean = true) and  (salmin_calc <> 0)
             then
        begin
           NExt;
           continue;
        end;

        // alterado para o REAJUSTE.DBF
        tperc_confianca := FieldbyName('PERCCONF').AsFloat;
        if tperc_confianca < 0 then
          tperc_confianca := tperc_confianca * -1;

        tperc_reaj := FieldbyName('REAJ_CALC').AsFloat;
        tperc_reaj := tperc_reaj + tperc_confianca;

        fator := ptRound(fator * (1 + (tperc_reaj / 100)), 4);

        if (FieldbyName('MIN_CALC').AsFloat <> 0) then
        begin
          salmin_calc := FieldbyName('MIN_CALC').AsFloat;
          sinaliza := salmin_calc;
        end;

        if (FieldbyName('MIN_CALC').AsFloat = 0) and
          (FieldbyName('REAJ_CALC').AsFloat = 0) and
          (FieldbyName('PERCCONF').AsFloat = 0) then
        begin
          salmin_calc := 0;
          sinaliza := salmin_calc;
          residuo := 0;
        end;
        if (FieldbyName('RESIDUO').AsFloat <> 0) then
          residuo := FieldbyName('RESIDUO').AsFloat;

        salmin :=  FieldbyName('SALMIN_ATU').AsFloat;//   oAtualfolha.Valor_SalMin(FieldbyName('DATA')
                                                        //    .AsDatetime);
        if (salmin_calc <> 0) then
          tsal := ptRound(fator * salmin_calc, 2)
        else
          tsal := ptRound(fator * salmin, 2);
        tsal := tsal + residuo;

        adoSalGeral.Insert;
        adoSalGeral.FieldbyName('TRAB').AsString := ttrab;
        adoSalGeral.FieldbyName('DATA').AsDatetime := FieldbyName('DATA')
          .AsDatetime;
        adoSalGeral.FieldbyName('VALOR').AsFloat := tsal;
        adoSalGeral.FieldbyName('FATOR').AsFloat := fator;

        //if inicio < adoReajTrab.FieldByName('DATA').AsDateTime then
         //  inicio := adoReajTrab.FieldByName('DATA').AsDateTime;

        //adoSalGeral.FieldbyName('INICIO').AsDatetime := FieldbyName('DATA')
         // .AsDatetime;
       // adoSalGeral.FieldbyName('DEMI').AsDatetime :=
         // adocltcad.FieldbyName('DEMI').AsDatetime;

        adoSalGeral.POST;


        Next;

      end;

    end;
   // adocltcad.Next;
  end;

    adoSalGeral.Sort := 'DATA DESC';
    adoSalGeral.First;
    if True then

    fim := adocltcad.FieldbyName('DEMI').AsDatetime;//DataVAzia;
    while not adoSalGeral.Eof do
    begin
       adoSalGeral.Edit;
       adoSalGeral.FieldbyName('INICIO').AsDateTime := adoSalGeral.FieldbyName('DATA').AsDateTime;
       adoSalGeral.FieldbyName('FIM').AsDateTime := fim;
       adoSalGeral.Post;
         fim := adoSalGeral.FieldbyName('DATA').AsDateTime-1;
       adoSalGeral.Next;
    end;
    adoSalGeral.Sort := 'DATA';
    adoSalGeral.First;



    if (adoSalGeral.Fields.FindField('VALOR') <> nil) then
    with adoSalGeral.Fields.FindField('VALOR') as TBCDField do
      DisplayFormat := '#,###,##0.00';

  if (adoSalGeral.Fields.FindField('FATOR') <> nil) then
    with adoSalGeral.Fields.FindField('FATOR') as TBCDField do
      DisplayFormat := '###0.0000';

 if (adoSalGeral.Fields.FindField('FIM') <> nil) then
    with adoSalGeral.Fields.FindField('FIM') as TDAteTimeField do
         onGetText := TgetSet.GetDataVazia;


  result :=  adoSalGeral;

{  if oArray.Count > 0 then
  begin
    try
      // GenericoAdoEdite('DELETE FROM SALGERAL WHERE TRAB = ' +
      // QUOTEDSTR(oMestre.oTable.FieldbyName('CODIGO').AsString),
      // dmadofinan.PATH_TRABALHO);
      GenericoAdoEditeDiversos(oArray, dmadofinan.PATH_TRABALHO);
    except
      Showmessage('Erro ao gravar');
      // Screen.Cursor := velhocursor;
      exit;
    end;
  end;
  try
    GenericoAdoEdite('UPDATE SALGERAL SET id = recno()',
      dmadofinan.PATH_TRABALHO);
  except

  end;

  DataSource1.DataSet := adoSalGeral;
 }
end;





{function TfrmSalarios.ConstruaTabelaVirtualNova(adogeral: TadoDataSet)
  : TadoDataSet;
var
  i: integer;
  inicioano, fimano: tDate;
  aa, mm, dd: word;
  tsalbaseant: double;
  tdataant: tDate;
  tsalbase: double;
  vlrsalmin_ant: double;
  residuoant: double;
  salminant: double;
  fatorant, fator, reaj_calc: double;
  reaj_real, reaj_min, salmin_ini: double;
  percconf, operc: double;
begin

  adosalarios.Filtered := false;
  adosalarios.Filter := 'TRAB = ''' + adogeral.FieldbyName('CODIGO')
    .AsString + '''';
  adosalarios.Filtered := true;
  adosalarios.First;
  tsalbase := adogeral.FieldbyName('SALBASE').AsFloat;

  // adosalariostrab.Destroy;
  adosalariostrab := TadoDataSet.create(SELF);
  adosalariostrab.Clone(adosalarios);
  adosalariostrab.Recordset := nil;
  adosalariostrab.Fields.Clear;

  with adosalariostrab.FieldDefs.AddFieldDef do
  begin
    Name := 'SALMIN_ANT';
    DataType := ftBCD;
  end;
  with adosalariostrab.FieldDefs.AddFieldDef do
  begin
    Name := 'RESIDUO';
    DataType := ftBCD;
  end;
  with adosalariostrab.FieldDefs.AddFieldDef do
  begin
    Name := 'Atuar';
    DataType := ftBoolean;
  end;
  with adosalariostrab.FieldDefs.AddFieldDef do
  begin
    Name := 'REAJ_CALC';
    DataType := ftFloat;
  end;
  with adosalariostrab.FieldDefs.AddFieldDef do
  begin
    Name := 'Min_CALC';
    DataType := ftBCD;
  end;
  with adosalariostrab.FieldDefs.AddFieldDef do
  begin
    Name := 'SAL_CALC';
    DataType := ftBCD;
  end;
  with adosalariostrab.FieldDefs.AddFieldDef do
  begin
    Name := 'REAJ_MIN';
    DataType := ftBCD;
  end;
  with adosalariostrab.FieldDefs.AddFieldDef do
  begin
    Name := 'REAJ_REAL';
    DataType := ftFloat;
  end;
  with adosalariostrab.FieldDefs.AddFieldDef do
  begin
    Name := 'FATOR_REAL';
    DataType := ftFloat;
  end;

  adosalariostrab.CreateDataSet;

  if (adosalariostrab.Fields.FindField('REAJ') <> nil) then
    with adosalariostrab.Fields.FindField('REAJ') as TBCDField do
      DisplayFormat := '##,##0.00000';
  if (adosalariostrab.Fields.FindField('REAJ_CALC') <> nil) then
    with adosalariostrab.Fields.FindField('REAJ_CALC') as TFloatField do
      DisplayFormat := '##,##0.00000';

  if (adosalariostrab.Fields.FindField('VLRSALBASE') <> nil) then
    with adosalariostrab.Fields.FindField('VLRSALBASE') as TBCDField do
      DisplayFormat := '###,##0.00';
  if (adosalariostrab.Fields.FindField('VLRSALMIN') <> nil) then
    with adosalariostrab.Fields.FindField('VLRSALMIN') as TBCDField do
      DisplayFormat := '###,##0.00';
  if (adosalariostrab.Fields.FindField('SAL_CALC') <> nil) then
    with adosalariostrab.Fields.FindField('SAL_CALC') as TBCDField do
      DisplayFormat := '###,##0.00';
  if (adosalariostrab.Fields.FindField('FATOR_REAL') <> nil) then
    with adosalariostrab.Fields.FindField('FATOR_REAL') as TFloatField do
      DisplayFormat := '##0.000000';
  if (adosalariostrab.Fields.FindField('reaj_REAL') <> nil) then
    with adosalariostrab.Fields.FindField('reaj_REAL') as TFloatField do
      DisplayFormat := '####0.000000';

  //
  adosalmin.First;
  while (not adosalmin.eof) and (adosalmin.FieldbyName('DATA').AsDatetime <
    adogeral.FieldbyName('ADMI').AsDatetime) do
  begin
    adosalmin.Next;
  end;
  while (adosalmin.FieldbyName('DATA').AsDatetime > adogeral.FieldbyName('ADMI')
    .AsDatetime) and (not adosalmin.Bof) do
  begin
    adosalmin.Prior;
  end;

  if adosalarios.RecordCount > 0 then
  begin
    adosalarios.First;
    while not adosalarios.eof do
    begin
      try
        adosalariostrab.Insert;
        for i := 0 to adosalarios.FieldCount - 1 do
        begin
          if (adosalariostrab.FieldDefs.IndexOf(adosalarios.Fields[i]
            .DisplayName) < 0) then
            continue;
          if (adosalarios.FieldDefs[i].DataType = ftBCD) then
          begin
            adosalariostrab.FieldbyName(adosalarios.Fields[i].DisplayName)
              .AsFloat := adosalarios.Fields[i].AsFloat;
          end
          else
            adosalariostrab.FieldbyName(adosalarios.Fields[i].DisplayName).Value
              := adosalarios.Fields[i].Value;
        end;

        adosalariostrab.FieldbyName('VLRSALMIN').AsFloat :=
          oAtualFolha.Valor_SalMin(adosalariostrab.FieldbyName('DATA')
          .AsDatetime);
        adosalariostrab.POST;
      except
        ShowMessage('Erro Linha 9280 frelcltprod');
      end;
      adosalarios.Next;
    end;
  end;
  vlrsalmin_ant := 0;
  while not adosalmin.eof do
  begin

    if (adogeral.FieldbyName('DEMI').AsDatetime > strtodate('01/01/1900')) then
      if (adosalmin.FieldbyName('DATA').AsDatetime > adogeral.FieldbyName
        ('DEMI').AsDatetime) then
      begin
        break;
        // adosalmin.Next;
        // continue;
      end;
    if (vlrsalmin_ant <> 0) and (vlrsalmin_ant = adosalmin.FieldbyName('VALOR')
      .AsFloat) then
    begin
      adosalmin.Next;
      continue;
    end;

    adosalariostrab.Filter := '(DATA >= #' + formatDateTime('dd/mm/yyyy',
      PrimeiroDiaMes(adosalmin.FieldbyName('DATA').AsDatetime)) + '#) AND ' +
      '(DATA <= #' + formatDateTime('dd/mm/yyyy',
      UltimoDiaMes(adosalmin.FieldbyName('DATA').AsDatetime)) + '#) ';
    adosalariostrab.Filtered := true;
    if adosalariostrab.RecordCount < 1 then
    begin
      adosalariostrab.Insert;
      adosalariostrab.FieldbyName('TRAB').AsString :=
        adogeral.FieldbyName('CODIGO').AsString;
      if (adosalmin.FieldbyName('DATA').AsDatetime < adogeral.FieldbyName
        ('ADMI').AsDatetime) then
        adosalariostrab.FieldbyName('DATA').AsDatetime :=
          adogeral.FieldbyName('ADMI').AsDatetime
      else
        adosalariostrab.FieldbyName('DATA').AsDatetime :=
          adosalmin.FieldbyName('DATA').AsDatetime;

      adosalariostrab.FieldbyName('VLRSALMIN').AsFloat :=
        adosalmin.FieldbyName('VALOR').AsFloat;

      adosalariostrab.FieldbyName('SALMIN_ANT').AsFloat := vlrsalmin_ant;

      // adosalariostrab.FieldByName('VLRSALBASE').AsFloat := adosalmin.FieldByName('VALOR').AsFloat;
      adosalariostrab.POST;
    end
    else
    begin
      adosalariostrab.Edit;
      adosalariostrab.FieldbyName('VLRSALMIN').AsFloat :=
        adosalmin.FieldbyName('VALOR').AsFloat;
      adosalariostrab.FieldbyName('SALMIN_ANT').AsFloat := vlrsalmin_ant;
      adosalariostrab.POST;
    end;
    adosalariostrab.Filtered := false;
    vlrsalmin_ant := adosalmin.FieldbyName('VALOR').AsFloat;
    adosalmin.Next;
  end;

  // calcula nas datas dos novos salarios minimos os reajustes de salarios....
  adosalariostrab.Sort := 'DATA';
  adosalariostrab.First;

  while not adosalariostrab.eof do
  begin
    if (adosalariostrab.FieldbyName('REAJ').AsFloat <> 0) or
      (adosalariostrab.FieldbyName('PERCCONF').AsFloat <> 0) then
    begin
      if (adosalariostrab.FieldbyName('REAJ').AsFloat <> 0) then
        tsalbase :=
          ptRound(tsalbase * (1 + (adosalariostrab.FieldbyName('REAJ').AsFloat /
          100)), 4);
      if (adosalariostrab.FieldbyName('PERCCONF').AsFloat <> 0) then
        tsalbase :=
          ptRound(tsalbase * (1 + (adosalariostrab.FieldbyName('PERCCONF')
          .AsFloat / 100)), 4);
    end;

    if (adosalariostrab.FieldbyName('VLRSALBASE').AsFloat = 0) then
    begin
      adosalariostrab.Edit;
      adosalariostrab.FieldbyName('VLRSALBASE').AsFloat :=
        ptRound(tsalbase * adosalariostrab.FieldbyName('VLRSALMIN').AsFloat, 2);
      adosalariostrab.POST;
    end;
    adosalariostrab.Next;
  end;

  // análise de residuos

  adosalariostrab.First;
  tsalbaseant := 0; // adosalariostrab.FieldByName('VLRSALBASE').AsFloat;
  residuoant := 0;
  salminant := 0;
  // tdataant := adosalariostrab.FieldByName('DATA').AsDateTime;
  while not adosalariostrab.eof do
  begin

    if (tsalbaseant <> 0) and
      (abs((adosalariostrab.FieldbyName('VLRSALBASE').AsFloat - tsalbaseant)) <
      0.25) then
    begin
      adosalariostrab.Edit;
      adosalariostrab.FieldbyName('RESIDUO').AsFloat :=
        (adosalariostrab.FieldbyName('VLRSALBASE').AsFloat - tsalbaseant) +
        residuoant;
      if (salminant <> 0) and (adosalariostrab.FieldbyName('SALMIN_ANT')
        .AsFloat = 0) then
      begin
        adosalariostrab.FieldbyName('SALMIN_ANT').AsFloat := salminant;
      end;
      adosalariostrab.FieldbyName('Atuar').AsBoolean := true;
      adosalariostrab.POST;
    end
    else if (adosalariostrab.FieldbyName('REAJ').AsFloat = 0) then
    begin // caso especifico de Domingos
      if (tsalbaseant <> 0) and
        (abs((adosalariostrab.FieldbyName('VLRSALBASE').AsFloat - tsalbaseant))
        < 10) and (formatDateTime('yyyymm', adosalariostrab.FieldbyName('DATA')
        .AsDatetime) = '201103') then
      begin
        adosalariostrab.Edit;
        adosalariostrab.FieldbyName('RESIDUO').AsFloat :=
          (adosalariostrab.FieldbyName('VLRSALBASE').AsFloat - tsalbaseant) +
          residuoant;
        if (salminant <> 0) and (adosalariostrab.FieldbyName('SALMIN_ANT')
          .AsFloat = 0) then
        begin
          adosalariostrab.FieldbyName('SALMIN_ANT').AsFloat := salminant;
        end;
        adosalariostrab.FieldbyName('Atuar').AsBoolean := true;
        adosalariostrab.POST;
      end

    end;

    // tdataant := adosalariostrab.FieldByName('DATA').AsDateTime;
    tsalbaseant := adosalariostrab.FieldbyName('VLRSALBASE').AsFloat;
    residuoant := adosalariostrab.FieldbyName('RESIDUO').AsFloat;
    salminant := adosalariostrab.FieldbyName('SALMIN_ANT').AsFloat;
    adosalariostrab.Next;

  end;

  // determinacao dos novos percentuais e do sala
  adosalariostrab.First;
  tsalbase := adogeral.FieldbyName('SALBASE').AsFloat;
  // adosalariostrab.FieldByName('VLRSALBASE').AsFloat;
  fator := tsalbase;
  fatorant := tsalbase;
  residuoant := 0;

  salminant := 0;
  tsalbaseant := adosalariostrab.FieldbyName('VLRSALBASE').AsFloat;
  reaj_calc := 0;
  // tdataant := adosalariostrab.FieldByName('DATA').AsDateTime;
  percconf := 0;
  while not adosalariostrab.eof do
  begin
    percconf := 0;
    if (adosalariostrab.FieldbyName('PERCCONF').AsFloat <> 0) then
    begin
      percconf := adosalariostrab.FieldbyName('PERCCONF').AsFloat;
    end;
    fator := ptRound(fator * (1 + (adosalariostrab.FieldbyName('REAJ').AsFloat /
      100)), 4);

    if (percconf <> 0) then
    begin
      fator := ptRound(fator * (1 + (percconf / 100)), 4);

    end;
    percconf := 0;

    adosalariostrab.Edit;
    // reaj_calc := 0;
    if (adosalariostrab.FieldbyName('Atuar').AsBoolean = true) then
    begin
      if (salminant <> 0) then
        adosalariostrab.FieldbyName('SALMIN_ANT').AsFloat := salminant;
      adosalariostrab.FieldbyName('MIN_CALC').AsFloat :=
        adosalariostrab.FieldbyName('SALMIN_ANT').AsFloat;
      adosalariostrab.FieldbyName('REAJ_CALC').AsFloat := 0;
    end
    else
    begin
      salminant := adosalariostrab.FieldbyName('VLRSALMIN').AsFloat;
      adosalariostrab.FieldbyName('MIN_CALC').AsFloat :=
        adosalariostrab.FieldbyName('VLRSALMIN').AsFloat;


      if (adosalariostrab.FieldbyName('REAJ').AsFloat <> 0) then
      begin

        if (tsalbase <> fator) then
        begin
          operc := ptRound((((fator / tsalbase) - 1) * 100), 4);
          if (adosalariostrab.FieldbyName('PERCCONF').AsFloat <> 0) then
          begin
            operc := (fator / tsalbase) /
              (1 + (adosalariostrab.FieldbyName('PERCCONF').AsFloat / 100));
            operc := ptRound(((operc - 1) * 100), 4);
          end;

          adosalariostrab.FieldbyName('REAJ_CALC').AsFloat := operc;
        end;
      end;

    end;
    tsalbase :=
      ptRound(tsalbase * (1 + (adosalariostrab.FieldbyName('REAJ_CALC').AsFloat
      / 100)), 4);
    if (adosalariostrab.FieldbyName('PERCCONF').AsFloat <> 0) then
    begin
      tsalbase :=
        ptRound(tsalbase * (1 + (adosalariostrab.FieldbyName('PERCCONF').AsFloat
        / 100)), 4);
    end;

    adosalariostrab.FieldbyName('SAL_CALC').AsFloat :=
      ptRound(tsalbase * adosalariostrab.FieldbyName('MIN_CALC').AsFloat, 2);

    if (adosalariostrab.FieldbyName('MIN_CALC')
      .AsFloat = adosalariostrab.FieldbyName('VLRSALMIN').AsFloat) then
    begin
      adosalariostrab.FieldbyName('MIN_CALC').AsFloat := 0;
    end;

    if ((adosalariostrab.FieldbyName('SAL_CALC').AsFloat +
      adosalariostrab.FieldbyName('RESIDUO').AsFloat) <>
      adosalariostrab.FieldbyName('VLRSALBASE').AsFloat) then
    begin
      residuoant := adosalariostrab.FieldbyName('VLRSALBASE').AsFloat -
        adosalariostrab.FieldbyName('SAL_CALC').AsFloat;
      adosalariostrab.FieldbyName('RESIDUO').AsFloat := residuoant;

    end;

    adosalariostrab.POST;

    adosalariostrab.Next;

  end;
  adosalariostrab.First;

  // reajuste do salario mínimo
  reaj_real := 1;
  reaj_min := 1;
  if adosalariostrab.FieldbyName('MIN_CALC').AsFloat = 0 then
    salmin_ini := adosalariostrab.FieldbyName('VLRSALMIN').AsFloat
  else
    salmin_ini := adosalariostrab.FieldbyName('MIN_CALC').AsFloat;
  while not adosalariostrab.eof do
  begin
    if adosalariostrab.FieldbyName('MIN_CALC').AsFloat = 0 then
    begin
      reaj_min :=
        ptRound((((adosalariostrab.FieldbyName('VLRSALMIN').AsFloat /
        salmin_ini) - 1) * 100), 4);
      // (((adosalariostrab.FieldByName('VLRSALMIN').AsFloat /
      // salmin_ini) - 1) * 100);
      salmin_ini := adosalariostrab.FieldbyName('VLRSALMIN').AsFloat;
    end
    else
    begin
      reaj_min :=
      // (((adosalariostrab.FieldByName('MIN_CALC').AsFloat /
      // salmin_ini) - 1) * 100);
        ptRound((((adosalariostrab.FieldbyName('MIN_CALC').AsFloat / salmin_ini)
        - 1) * 100), 4);
      salmin_ini := adosalariostrab.FieldbyName('MIN_CALC').AsFloat;
    end;
    adosalariostrab.Edit;
    adosalariostrab.FieldbyName('REAJ_MIN').AsFloat := reaj_min;
    adosalariostrab.POST;
    adosalariostrab.Next;
  end;

  // reajuste real

  adosalariostrab.First;
  fator := adogeral.FieldbyName('SALBASE').AsFloat;;
  while not adosalariostrab.eof do
  begin

    reaj_real := 1;
    if adosalariostrab.FieldbyName('REAJ_CALC').AsFloat <> 0 then
    begin
      reaj_real := reaj_real *
        ptRound((1 + (adosalariostrab.FieldbyName('REAJ_CALC').AsFloat /
        100)), 6);

    end;
    if adosalariostrab.FieldbyName('PERCCONF').AsFloat <> 0 then
    begin
      reaj_real := reaj_real *
        ptRound((1 + (adosalariostrab.FieldbyName('PERCCONF').AsFloat /
        100)), 6);

    end;
    if adosalariostrab.FieldbyName('REAJ_MIN').AsFloat <> 0 then
    begin
      reaj_real := reaj_real *
        ptRound((1 + (adosalariostrab.FieldbyName('REAJ_MIN').AsFloat /
        100)), 6);

    end;
    fator := ptRound(fator * reaj_real, 6);
    reaj_real := ptRound(((reaj_real - 1) * 100), 6);

    adosalariostrab.Edit;
    adosalariostrab.FieldbyName('REAJ_REAL').AsFloat := reaj_real;
    adosalariostrab.FieldbyName('FATOR_REAL').AsFloat := fator;
    adosalariostrab.POST;
    adosalariostrab.Next;
  end;

  adosalariostrab.First;
  result := adosalariostrab;

end;
 }
procedure TfrmSalarios.SpeedButton2Click(Sender: TObject);
var
  bMark: TBytes;
  oldcursor: TCursor;
  i: integer;
  adoreajusteTodos, adoCLTREAJ, adonovoreajuste: TadoDataSet;
  contid: integer;
begin

  if not DirectoryExists(dmadofinan.UD_MAPCLIENTE + '\DADOS') then
  begin
    ShowMessage('Para esta operação Preciso de um Diretorio Mapeado Válido ');
    exit;
  end;

  adoreajusteTodos := TadoDataSet.create(SELF);
  adoCLTREAJ := TadoDataSet.create(SELF);

  adoreajusteTodos := DevolveQuery
    ('SELECT TRAB as CODIGO,SALBASE,ADMI,DEMI FROM CLTREAJ,CLTCAD where (trab = codcad) GROUP BY TRAB,SALBASE,ADMI,DEMI ORDER BY TRAB',
    dmadofinan.PATH_TRABALHO, '', adoreajusteTodos);

  adoCLTREAJ := DevolveQuery('SELECT * FROM CLTREAJ WHERE ID = null',
    dmadofinan.PATH_TRABALHO, '', adoCLTREAJ);

  if FileExists(dmadofinan.UD_MAPCLIENTE + '\DADOS\' + 'REAJUSTE.DBF') then
  begin
    if MessageDlg('Tabela REAJUSTE.DBF Será Deletada  ', mtConfirmation, [mbOk],
      0) = mroK then
    begin

      if not DeleteFile(PWideChar(dmadofinan.UD_MAPCLIENTE + '\DADOS\' +
        'REAJUSTE.DBF')) then
      begin
        ShowMessage('Nao Deletei tabela REAJUSTE');
        exit;
      end;

    end
    else
      exit;
  end;


  // adoreajusteTodos

  adonovoreajuste := TadoDataSet.create(SELF);
  adonovoreajuste.Clone(adoCLTREAJ);

  adonovoreajuste.Recordset := nil;
  for i := 0 to adonovoreajuste.FieldDefs.Count - 1 do
  begin
    if (copy(uppercase(adonovoreajuste.FieldDefs[i].Name), 1, 4) = 'REAJ') then
    begin
      adonovoreajuste.FieldDefs[i].DataType := ftFloat;
    end;
  end;

  adonovoreajuste.Fields.Clear;
  with adonovoreajuste.FieldDefs.AddFieldDef do
  begin
    Name := 'RESIDUO';
    DataType := ftBCD;
  end;

  with adonovoreajuste.FieldDefs.AddFieldDef do
  begin
    Name := 'REAJ_CALC';
    DataType := ftBCD;
  end;
  with adonovoreajuste.FieldDefs.AddFieldDef do
  begin
    Name := 'MIN_CALC';
    DataType := ftBCD;
  end;
  with adonovoreajuste.FieldDefs.AddFieldDef do
  begin
    Name := 'SAL_CALC';
    DataType := ftBCD;
  end;

  with adonovoreajuste.FieldDefs.AddFieldDef do
  begin
    Name := 'REAJ_MIN';
    DataType := ftBCD;
  end;
  with adonovoreajuste.FieldDefs.AddFieldDef do
  begin
    Name := 'REAJ_REAL';
    DataType := ftFloat;
  end;

  adonovoreajuste.CreateDataSet;
  CrieTabelaSQL('REAJUSTE.DBF', dmadofinan.PATH_TRABALHO,
    dmadofinan.UD_MAPCLIENTE + '\DADOS', adonovoreajuste);

  if adoreajusteTodos.RecordCount < 1 then
    exit;

  bMark := adocltcad.GetBookmark;
  adoreajusteTodos.First;
  oldcursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  adonovoreajuste := DevolveQuery('SELECT * FROM REAJUSTE WHERE ID = null',
    dmadofinan.PATH_TRABALHO, '', adonovoreajuste);
  contid := 0;
  try
    while not adoreajusteTodos.eof do
    begin
      adoCLTREAJ := ConstruaTabelaVirtualNova(adoreajusteTodos);
      adoCLTREAJ.First;
      while not adoCLTREAJ.eof do
      begin
        try
          adonovoreajuste.Insert;
          for i := 0 to adoCLTREAJ.FieldCount - 1 do
          begin
            if (adonovoreajuste.FieldDefs.IndexOf(adoCLTREAJ.Fields[i]
              .DisplayName) < 0) then
              continue;

            adonovoreajuste.FieldbyName(adoCLTREAJ.Fields[i].DisplayName).Value
              := adoCLTREAJ.Fields[i].Value;
          end;

          GraveRegistro(adonovoreajuste, dmadofinan.PATH_TRABALHO, 'REAJUSTE');
          // alterei categoria para 01 para todos os empregados do cltcad
          adonovoreajuste.POST;
        except
          ShowMessage('Erro Linha 888');
        end;
        adoCLTREAJ.Next;
      end;

      adoreajusteTodos.Next;
    end;

    adosalarios := DevolveQuery('SELECT * FROM CLTREAJ ORDER BY TRAB,DATA',
      dmadofinan.PATH_TRABALHO, '', adosalarios);

  finally
    Screen.Cursor := oldcursor;
  end;

end;

// recalcula old fashion
procedure TfrmSalarios.SpeedButton3Click(Sender: TObject);
var
  bMark: TBytes;
  oldcursor: TCursor;
  i: integer;
  adoreajusteTodos: TadoDataSet;
begin

  if not DirectoryExists(dmadofinan.UD_MAPCLIENTE + '\DADOS') then
  begin
    ShowMessage('Para esta operação Preciso de um Diretorio Mapeado Válido ');
    exit;
  end;

  adoreajusteTodos := TadoDataSet.create(SELF);

  adoreajusteTodos := DevolveQuery
    ('SELECT TRAB as CODIGO,SALBASE,ADMI,DEMI FROM CLTREAJ,CLTCAD where (trab = codcad) GROUP BY TRAB,SALBASE,ADMI,DEMI ORDER BY TRAB',
    dmadofinan.PATH_TRABALHO, '', adoreajusteTodos);
  if adoreajusteTodos.RecordCount < 1 then
    exit;

  // bMark := adocltcad.GetBookmark;
  adoreajusteTodos.First;
  oldcursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  try
    while not adoreajusteTodos.eof do
    begin

      oAtualFolha.ReCalcSalbaseGrave(adoreajusteTodos.FieldbyName('CODIGO')
        .AsString, adoreajusteTodos.FieldbyName('SALBASE').AsFloat,
        adoreajusteTodos.FieldbyName('ADMI').AsDatetime, dtData1.Date);

      adoreajusteTodos.Next;
    end;

    adosalarios := DevolveQuery('SELECT * FROM CLTREAJ ORDER BY TRAB,DATA',
      dmadofinan.PATH_TRABALHO, '', adosalarios);

  finally
    Screen.Cursor := oldcursor;
  end;

end;

end.
