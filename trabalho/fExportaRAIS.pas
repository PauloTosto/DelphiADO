unit fExportaRAIS;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.ExtDlgs, Data.DB, Vcl.OleServer,
  WordXP, Vcl.StdCtrls, Vcl.ExtCtrls, Vcl.Buttons, Vcl.ComCtrls, Vcl.Grids,
  Vcl.DBGrids,
  //dbfuncoes,
  ntableAdo, funcoes_check,
  ADODB, funcoes_server, DBXJSON, funcoes_uti, funcoes_conversao,
  funcoes_trab_cliente, System.DateUtils, ExcelXP,funcoes_excel,eventos_finan;

type
  TfrmRAIS = class(TForm)
    PnGrid: TPanel;
    Periodo2: TDateTimePicker;
    PageControl1: TPageControl;
    tabMestre: TTabSheet;
    DBGMestre: TDBGrid;
    sbmestre: TStatusBar;
    TabDetalhe: TTabSheet;
    DBGDetalhe: TDBGrid;
    TSCCorrente: TTabSheet;
    DBCCorrente: TDBGrid;
    tsdemitidos: TTabSheet;
    ScrollBox1: TScrollBox;
    sbDemitidos: TStatusBar;
    DBDemitidos: TDBGrid;
    tsmovimento: TTabSheet;
    ScrollBox2: TScrollBox;
    sbMovimento: TStatusBar;
    DBGMovimento: TDBGrid;
    Panel1: TPanel;
    spDadosSEFIP: TSpeedButton;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    sbImprime: TSpeedButton;
    SpeedButton1: TSpeedButton;
    sbDiretoria: TSpeedButton;
    dtData1: TDateTimePicker;
    RgOrdem: TRadioGroup;
    Memo1: TMemo;
    Memo10: TMemo;
    dsCad: TDataSource;
    DsDados: TDataSource;
    OpenTextFileDialog1: TOpenTextFileDialog;
    SaveTextFileDialog1: TSaveTextFileDialog;
    dsDemitidos: TDataSource;
    dsMovimento: TDataSource;
    tsRemunera: TTabSheet;
    sbRemunera: TStatusBar;
    DBGRemunera: TDBGrid;
    dsRemunera: TDataSource;
    cbEmpresas: TComboBox;
    Label1: TLabel;
    Button1: TButton;
    SpeedButton2: TSpeedButton;
    SaveDialog1: TSaveDialog;
    ExcelApplication1: TExcelApplication;
    WordApplication1: TWordApplication;
    procedure FormCreate(Sender: TObject);
    procedure sbConsultaClick(Sender: TObject);
    procedure PageControl1Change(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure spDadosSEFIPClick(Sender: TObject);
    procedure Button1Click(Sender: TObject);
    procedure SpeedButton2Click(Sender: TObject);
    private
      { Private declarations }
      inicio, fim: Tdate;
      oPesquisa: TPesquisa;
      oMestre, oDemitidos, oMovimento, oRemuneracao: TADOFiltroEspecial;
      Linhas, LinhasWrite: TStrings;
      adoTempo, adodemitidos, adoremunera, adomovimento,
        adodiretoria: TAdoDataSet;
      oAtualFolha: TAtualizaFolha_Cliente;

      Function DevolveAdoRemunera(): TAdoDataSet;
      function TRansfDemitidos: Boolean;
      function MovimentoTrab: Boolean;// inss
      function ListaRegistros(tarquivo: string; tamlinha: integer): TStrings;
      function WriteLista(Lista: TStrings; tarquivo: string): Boolean;

    public
      { Public declarations }
  end;



const
  tamlin = 551;

var
  frmRAIS: TfrmRAIS;

implementation

uses u_dmadofinan;

{$R *.dfm}

procedure TfrmRAIS.Button1Click(Sender: TObject);
var
  // i, j, ind, z: integer;
  strcltcad: string;

  adocltcad: TAdoDataSet;
  oldcursor: smallint;

  aa, mm, dd: Word;
  i: integer;
  inscricao, prefixoinscricao, pis, grauinst, cor: string;

begin
  //
  DecodeDAte(dtData1.Date, aa, mm, dd);
  inicio := EncodeDate(aa, 01, 01);
  fim := EncodeDate(aa, 12, 31);

  oldcursor := screen.Cursor;
  screen.Cursor := crHourGlass;
  try

    adocltcad := TAdoDataSet.Create(self);

    strcltcad := 'SELECT * ' + ' FROM   CLTCAD WHERE ' +
      '  ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 8) BETWEEN '''
      + FormatDateTime('yyyymmdd', inicio) + ''' AND ''' +
      FormatDateTime('yyyymmdd', fim) + '''))  AND ' +
      '  ( alltrim(dtos(CLTCAD.prazo)) = '''') AND ' +
      '  (substr(dtos(CLTCAD.admi), 1, 6) <= ''' + FormatDateTime('yyyymm',
      fim) + ''') ';

    adocltcad := TAdoDataSet.Create(self);
    adocltcad := DevolveQuery(strcltcad, dmadofinan.PATH_TRABALHO, '',
      adocltcad);

    if (Linhas = nil) then
      begin
        ShowMessage('Falta Dados Cadastro Rais ');
        Exit;
      end;
    if cbEmpresas.ItemIndex < 1 then
      begin
        ShowMessage('Escolha a Empresa Primeiro');
        Exit;
      end;

    for i := 0 to Linhas.Count - 1 do
      begin

        if (copy(Linhas[i], 23, 1) = '1') and
          (trim(cbEmpresas.Items[cbEmpresas.ItemIndex]) = trim(copy(Linhas[i],
          24, 52))) then
          begin // dados do registro 00 Responsável
            inscricao := copy(Linhas[i], 7, 14);
            prefixoinscricao := copy(Linhas[i], 21, 2);

          end;
        if (copy(Linhas[i], 23, 1) = '2') and
          (inscricao = copy(Linhas[i], 7, 14)) then
          begin
            pis := copy(Linhas[i], 24, 11);
            grauinst := copy(Linhas[i], 101, 2);
            cor := copy(Linhas[i], 293, 1);
            adocltcad.Filter := 'INSCPIS = ''' + pis + '''';
            adocltcad.Filtered := true;
            if adocltcad.RecordCount > 0 then
              begin
                adocltcad.Edit;
                if adocltcad.FieldByName('GRAUINST').AsString <> grauinst then
                  adocltcad.FieldByName('GRAUINST').AsString := grauinst;
                if adocltcad.FieldByName('COR').AsString <> cor then
                  adocltcad.FieldByName('COR').AsString := cor;
                GraveRegistro(adocltcad, dmadofinan.PATH_TRABALHO, 'CLTCAD');
                adocltcad.Post;
              end;
          end;
      end;

  finally
    screen.Cursor := oldcursor;
    adocltcad.Destroy;
  end;

end;

function TfrmRAIS.DevolveAdoRemunera: TAdoDataSet;
var
  adoferias, adoSoma, adoPesqFolha: TAdoDataSet;
  i: integer;
  feriasmes: double;
  ttrab, str, strdecimo: string;
  adocltdecimo: TAdoDataSet;

begin

  strdecimo :=
    'SELECT  cltdecim.COD,data, tipo, tipo2, centro, aquis_ini, aquis_fim, ' +
    'salbase, media,vlr,adiant, inss, vlrbase, educ, terc, fgts ' +
    ' FROM    cltdecim ' +
    '  WHERE        (substr(dtos(data), 1, 4) = ''' + FormatDateTime('yyyy',
    dtData1.Date) + ''') ORDER BY cltdecim.COD ';

  adocltdecimo := TAdoDataSet.Create(self);
  adocltdecimo := DevolveQuery(strdecimo, dmadofinan.PATH_TRABALHO, '',
    adocltdecimo);

  str := 'SELECT TRAB as CODIGO ,DATA, SUBSTR(DTOS(data),5,2)+''/''+SUBSTR(DTOS(data),1,4) as AnoMes,'
    + ' SUM(hx) / 8 AS Dias,' + ' SUM(salario) AS salario, SUM(hxa) AS HExt50,'
    + ' SUM(vlr_hxa) AS Vlr_HExt50, SUM(hxs) AS HDom_Fer, SUM(vlr_hxs) ' +
    '  AS vlrDom_Fer, SUM(vlr_hxn) AS adNoturno, SUM(gratif) AS gratif, SUM(salario) + SUM(vlr_hxa) + SUM(vlr_hxs) + SUM(vlr_hxn) + SUM(gratif) AS Bruto '
    + ' FROM  NOVACLTFOLHA as CLTFOLHA ' + ' WHERE        ' +
    '(substr(dtos(data), 1, 6) >= ''' + FormatDateTime('yyyymm', inicio) +
    ''') AND ' + '(substr(dtos(data), 1, 6) <= ''' + FormatDateTime('yyyymm',
    fim) + ''') ' + ' GROUP BY  TRAB,DATA, SUBSTR(DTOS(data),5,2)+''/''+SUBSTR(DTOS(data),1,4)    ORDER BY TRAB,DATA';

  // adoferias := Calcule_VlrFeriasnoPeriodoGozo(inicio.DateTime,
  // fim.DateTime, tcod);

  // adocltdecimo := TAdoDataSet.Create(self);
  adoSoma := TAdoDataSet.Create(self);
  adoSoma := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoSoma);
  adoremunera.Destroy;
  adoremunera := TAdoDataSet.Create(self);
  adoremunera.Clone(adoSoma);
  adoremunera.Recordset := nil;
  adoremunera.Fields.Clear;
  // adoremunera.FieldDefs.Delete(0);

  with adoremunera.FieldDefs.AddFieldDef do
    begin
      Name := 'VlrFerias';
      DataType := ftBCD;
    end;
  with adoremunera.FieldDefs.AddFieldDef do
    begin
      Name := 'VlrAdiant13';
      DataType := ftBCD;
    end;
  with adoremunera.FieldDefs.AddFieldDef do
    begin
      Name := 'DataAdiant13';
      DataType := ftDate;
    end;
  with adoremunera.FieldDefs.AddFieldDef do
    begin
      Name := 'Vlrsaldo13';
      DataType := ftBCD;
    end;
  with adoremunera.FieldDefs.AddFieldDef do
    begin
      Name := 'DataSaldo13';
      DataType := ftDate;
    end;

  with adoremunera.FieldDefs.AddFieldDef do
    begin
      Name := 'Total_Remun';
      DataType := ftBCD;
    end;
  adoremunera.CreateDataSet;

  while not adoSoma.Eof do
    begin
      if ((ttrab = '') or (ttrab <> adoSoma.FieldByName('CODIGO').AsString))
      then
        begin
          ttrab := adoSoma.FieldByName('CODIGO').AsString;
          adoferias := Calcule_VlrFeriasnoPeriodoGozo(inicio, fim,
            adoSoma.FieldByName('CODIGO').AsString);

        end;

      adoremunera.Append;

      for i := 0 to adoSoma.FieldDefs.Count - 1 do
        begin
          adoremunera.FieldByName(adoSoma.FieldDefs[i].Name).Value :=
            adoSoma.FieldByName(adoSoma.FieldDefs[i].Name).Value;
        end;
      adoferias.Filtered := false;
      feriasmes := 0;
      if adoferias.RecordCount > 0 then
        begin
          adoferias.Filter := 'DATA >= #' + FormatDateTime('dd/mm/yyyy',
            PrimeiroDiames(adoSoma.FieldByName('DATA').AsDateTime)) + '#' +
            ' and  DATA <= #' + FormatDateTime('dd/mm/yyyy',
            UltimodiaMes(adoSoma.FieldByName('DATA').AsDateTime)) + '#';
          adoferias.Filtered := true;
          feriasmes := 0;
          while not adoferias.Eof do
            begin
              feriasmes := feriasmes + adoferias.FieldByName
                ('VlrFerias').AsFloat;
              adoferias.Next;
            end;
        end;
      adoremunera.FieldByName('VlrFerias').AsFloat := feriasmes;

      adocltdecimo.Filter := '(COD = ''' + adoSoma.FieldByName('CODIGO')
        .AsString + ''') AND ' + '(DATA >= #' + FormatDateTime('dd/mm/yyyy',
        PrimeiroDiames(adoSoma.FieldByName('DATA').AsDateTime)) + '#) ' +
        ' and  (DATA <= #' + FormatDateTime('dd/mm/yyyy',
        UltimodiaMes(adoSoma.FieldByName('DATA').AsDateTime)) + '#)';
      adocltdecimo.Filtered := true;
      if not adocltdecimo.Eof then
        begin
          while not adocltdecimo.Eof do
            begin
              if adocltdecimo.FieldByName('TIPO').AsString = 'A' then
                begin
                  adoremunera.FieldByName('VlrAdiant13').AsFloat :=
                    adocltdecimo.FieldByName('VLR').AsFloat;
                  adoremunera.FieldByName('DataAdiant13').AsDateTime :=
                    adocltdecimo.FieldByName('DATA').AsDateTime;
                end;
              if adocltdecimo.FieldByName('TIPO').AsString = '' then
                begin
                  adoremunera.FieldByName('VlrSaldo13').AsFloat :=
                    adocltdecimo.FieldByName('VLR').AsFloat -
                    adocltdecimo.FieldByName('ADIANT').AsFloat;
                  adoremunera.FieldByName('Datasaldo13').AsDateTime :=
                    adocltdecimo.FieldByName('DATA').AsDateTime;
                end;
              adocltdecimo.Next;
            end;
        end;

      adoremunera.FieldByName('Total_remun').AsFloat :=
        adoremunera.FieldByName('VlrFerias').AsFloat + adoremunera.FieldByName
        ('VlrAdiant13').AsFloat + adoremunera.FieldByName('VlrSaldo13').AsFloat
        + adoremunera.FieldByName('Bruto').AsFloat;

      adoremunera.Post;
      adoSoma.Next;
    end;

  adoferias.Destroy;
  adoSoma.Destroy;

  result := adoremunera;

end;

procedure TfrmRAIS.FormCreate(Sender: TObject);
begin
  oAtualFolha := TAtualizaFolha_Cliente.Create(self);
  oAtualFolha.diretoriobase := dmadofinan.PATH_BASICO;
  oAtualFolha.Gera_Arquivo();
  oAtualFolha.Enche_TabCodigo;

  adoTempo := TAdoDataSet.Create(self);
  adoremunera := TAdoDataSet.Create(self);
  adodemitidos := TAdoDataSet.Create(self);
  adodiretoria := TAdoDataSet.Create(self);
  adomovimento := TAdoDataSet.Create(self);

  LinhasWrite := TStringList.Create;
  Linhas := TStringList.Create;

  oMestre := TADOFiltroEspecial.Create(self);
  oDemitidos := TADOFiltroEspecial.Create(self);
  oMovimento := TADOFiltroEspecial.Create(self);
  oRemuneracao := TADOFiltroEspecial.Create(self);

  dtData1.Date := UltimodiaMes(Date); // EncodeDate(Ano,Mes,Dia);

  oPesquisa := TPesquisa.Create(self);
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;
  oPesquisa.Top := 0;
  oPesquisa.Align := alclient;
  sbImprime.enabled := false;

end;

procedure TfrmRAIS.PageControl1Change(Sender: TObject);
begin
  With (Sender as TPageControl) do
    begin
      if TabIndex = 2 then
        begin

          { if (adotempo.RecordSet.Eof and adotempo.RecordSet.bof)   then
            begin
            SelectNext(Sender as TWincontrol,true,true);
            exit;
            end; }
          adoremunera.Filtered := false;
          adoremunera.Filter := 'CODIGO = ''' + adoTempo.FieldByName('CODIGO')
            .AsString + '''';
          adoremunera.Filtered := true;
          adoremunera.First;
          dsRemunera.DataSet := adoremunera;

        end;
       if (TabIndex = 0) or (TabIndex = 1) or (TabIndex = 4) or (TabIndex = 5) then
        begin
            speedbutton2.visible := true

        end
        else
           speedbutton2.visible := false;
    end;

end;

procedure TfrmRAIS.sbConsultaClick(Sender: TObject);
var
  i, j, ind, z: integer;
  strgroup, sqlstring, datastring, str, strreaj, strferias, strcltcad: string;
  adocltferias, adocltdecimo, adocltdecComp13: TAdoDataSet;
  fator, tsalbase: double;
  adocltcad: TAdoDataSet;
  oldcursor: smallint;
  numero_fields: integer;

  aa, mm, dd: Word;

begin

  oAtualFolha.salmin := oAtualFolha.Valor_SalMin(dtData1.Date);
  oAtualFolha.FGTS := oAtualFolha.Valor_TaxaFgts(dtData1.Date);

  DecodeDAte(dtData1.Date, aa, mm, dd);
  inicio := EncodeDate(aa, 01, 01);
  fim := EncodeDate(aa, 12, 31);

  // Criar uma tabela temporária...
  { if (Linhas.Count < 1) then
    begin
    ShowMessage('Diretoria e Outros Não Serao Listados');
    end;
  }
  oldcursor := screen.Cursor;
  screen.Cursor := crHourGlass;
  try
    adoTempo := TAdoDataSet.Create(self);
    adoremunera := DevolveAdoRemunera;

    adocltcad := TAdoDataSet.Create(self);
    adodiretoria := TAdoDataSet.Create(self);

    strcltcad :=
      'SELECT inscpis ,numero,  substr(GLECAD,1,2) as FAZENDA, nomecad as NOME, admi, demi, codcad as CODIGO, setor, '
      + 'sexo, nasc, cod_admi, carttrab, serie, cartident,  opcao,  cta_fgts, ult_atual, cbo, categoria,'
      + '  dtafgts, mensalista, cpf, ' +
      'estcivil, cor,  ncidade, nuf,  end_rua, end_cid, end_uf, end_cep ,' +
      '  banco1, conta1, agencia1, bcoagcc, banco_ok, salbase,grauinst ' +
      ' FROM   CLTCAD WHERE ' +
      '  ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 8) >= '''
      + FormatDateTime('yyyymmdd', inicio) + '''))  AND ' +
      '  ( alltrim(dtos(CLTCAD.prazo)) = '''') AND ' +
      '  (substr(dtos(CLTCAD.admi), 1, 6) <= ''' + FormatDateTime('yyyymm',
      fim) + ''') ';

    adocltcad := TAdoDataSet.Create(self);
    adocltcad := DevolveQuery(strcltcad, dmadofinan.PATH_TRABALHO, '',
      adocltcad);

    adoTempo.Recordset := nil;
    adodiretoria.Recordset := nil;
    // cltcad
    for i := 0 to adocltcad.FieldDefs.Count - 1 do
      begin
        if (adoTempo.FieldDefs.IndexOf(adocltcad.Fields[i].DisplayName) > -1)
        then
          continue;
        adoTempo.FieldDefs.Add(adocltcad.FieldDefs[i].Name,adocltcad.FieldDefs[i].DataType,adocltcad.FieldDefs[i].Size);

      end;
    // demitidos

    TRansfDemitidos;

    for i := 0 to adodemitidos.FieldDefs.Count - 1 do
      begin
        if (adoTempo.FieldDefs.IndexOf(adodemitidos.Fields[i].DisplayName) > -1)
        then
          continue;
        if (uppercase(adodemitidos.FieldDefs[i].Name) <> 'COD_RES') then
            adoTempo.FieldDefs.Add(adodemitidos.FieldDefs[i].Name,adodemitidos.FieldDefs[i].DataType,adodemitidos.FieldDefs[i].Size);

      end;

    // crie o dataset
    adoTempo.CreateDataSet;

    // construa o adodiretoria como espelho do adotempo
    for i := 0 to adoTempo.FieldDefs.Count - 1 do
      begin
         adodiretoria.FieldDefs.Add(adotempo.FieldDefs[i].Name,adotempo.FieldDefs[i].DataType,adotempo.FieldDefs[i].Size);

      end;

    // crie o dataset
    adodiretoria.CreateDataSet;

    // configure o Mestre
    with oMestre do
      begin
        oTable := adoTempo;
        dsCad.DataSet := oTable;
      end;

    DBGMestre.Visible := false;
    oMestre.DbGrid := DBGMestre;

    numero_fields := 6;
    with oMestre do
      begin
        Campos.Clear;
        for i := 0 to numero_fields do // adotempo.FieldDefs.Count - 1 do
          begin
            Campos.Add(''); // ('NUMERO','Numero',6,false,0)
            Campos.Total[Campos.Count - 1] := 0;
            Campos.Campo[Campos.Count - 1] := adoTempo.FieldDefs[i].DisplayName;
            Campos.Cabecalho[Campos.Count - 1] :=
              uppercase(adoTempo.FieldDefs[i].DisplayName);
            if adoTempo.FieldDefs[i].Size > 0 then
              Campos.Tamanho[Campos.Count - 1] := adoTempo.FieldDefs[i].Size;
            if (adoTempo.FieldDefs[i].DataType = ftBCD) then
              begin
                if uppercase(adoTempo.FieldDefs[i].DisplayName) = 'NUMERO' then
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
        oMestre.sbTotal := sbmestre;
      end;

    oMestre.DbGrid.DataSource := dsCad;
    oMestre.ConfigureDBGrid;

    if (oMestre.oTable.Fields.FindField('NUMERO') <> nil) then
      with oMestre.oTable.Fields.FindField('NUMERO') as TBCDField do
        DisplayFormat := '#,###,##0';

    // Monte na raça o detalhe
    DBGDetalhe.DataSource := dsCad;
    /// MONTE NA RAÇA o DBGDETALHE
    with DBGDetalhe do
      begin
        Columns.Clear;
        Columns.Add;
        Columns[Columns.Count - 1].FieldName := 'NOME';
        Columns[Columns.Count - 1].Title.Caption := 'Nome Trabalhador';
        // campos desta guia...
        for i := 7 to adoTempo.FieldDefs.Count - 7 do
          begin
            Columns.Add;
            Columns[Columns.Count - 1].FieldName := adoTempo.FieldDefs[i]
              .DisplayName;
            Columns[Columns.Count - 1].Title.Caption := adoTempo.FieldDefs[i]
              .DisplayName;
            // se for string
            if adoTempo.FieldDefs[i].Size > 0 then
              Columns[Columns.Count - 1].Field.DisplayWidth :=
                adoTempo.FieldDefs[i].Size;
          end;
      end;

    with DBCCorrente do
      begin
        DataSource := dsCad;
        Columns.Clear;
        Columns.Add;
        Columns[Columns.Count - 1].FieldName := 'NOME';
        Columns[Columns.Count - 1].Title.Caption := 'Nome Trabalhador';
        // se for string

        Columns.Add;
        Columns[Columns.Count - 1].FieldName := 'BANCO1';
        Columns[Columns.Count - 1].Title.Caption := 'BCO';
        Columns[Columns.Count - 1].Field.DisplayWidth := 3;

        Columns.Add;
        Columns[Columns.Count - 1].FieldName := 'AGENCIA1';
        Columns[Columns.Count - 1].Title.Caption := 'AGENCIA';
        Columns[Columns.Count - 1].Field.DisplayWidth := 6;

        Columns.Add;
        Columns[Columns.Count - 1].FieldName := 'CONTA1';
        Columns[Columns.Count - 1].Title.Caption := 'C/C.';
        Columns[Columns.Count - 1].Field.DisplayWidth := 8;

        Columns.Add;
        Columns[Columns.Count - 1].FieldName := 'BCOAGCC';
        Columns[Columns.Count - 1].Title.Caption := 'OBS.';
        Columns[Columns.Count - 1].Field.DisplayWidth := 15;
      end;

    // configure o Demitidos
    with oDemitidos do
      begin
        oTable := adodemitidos;
        dsDemitidos.DataSet := oTable;
      end;

    DBDemitidos.Visible := false;
    oDemitidos.DbGrid := DBDemitidos;

    with oDemitidos do
      begin
        Campos.Clear;
        for i := 0 to adodemitidos.FieldDefs.Count - 1 do
          begin
            Campos.Add(''); // ('NUMERO','Numero',6,false,0)
            Campos.Total[Campos.Count - 1] := 0;
            Campos.Campo[Campos.Count - 1] := adodemitidos.FieldDefs[i]
              .DisplayName;
            if uppercase(adodemitidos.FieldDefs[i].DisplayName) = 'COD_RES' then
              Campos.Cabecalho[Campos.Count - 1] := 'CODIGO'
            else
              Campos.Cabecalho[Campos.Count - 1] :=
                uppercase(adodemitidos.FieldDefs[i].DisplayName);
            if adodemitidos.FieldDefs[i].Size > 0 then
              Campos.Tamanho[Campos.Count - 1] :=
                adodemitidos.FieldDefs[i].Size;
            if (adodemitidos.FieldDefs[i].DataType = ftBCD) then
              begin
                if uppercase(adodemitidos.FieldDefs[i].DisplayName) = 'NUMERO'
                then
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

        sbTotal := sbDemitidos;
      end;

    oDemitidos.DbGrid.DataSource := dsDemitidos;
    oDemitidos.ConfigureDBGrid;
    if (oDemitidos.oTable.Fields.FindField('NUMERO') <> nil) then
      with oDemitidos.oTable.Fields.FindField('NUMERO') as TBCDField do
        DisplayFormat := '#,###,##0';

    // Construa o Quadra da Remuneração
    with oRemuneracao do
      begin
        oTable := adoremunera;
        dsRemunera.DataSet := oTable;
      end;

    with oRemuneracao do
      begin
        Campos.Clear;
        for i := 2 to adoremunera.FieldDefs.Count - 1 do
          begin
            Campos.Add('');
            Campos.Total[Campos.Count - 1] := 0;
            Campos.Campo[Campos.Count - 1] := adoremunera.FieldDefs[i]
              .DisplayName;
            // Campos.Cabecalho[Campos.Count - 1] :=
            // uppercase(adoremunera.FieldDefs[i].DisplayName);
            if adoremunera.FieldDefs[i].Size > 0 then
              Campos.Tamanho[Campos.Count - 1] := adoremunera.FieldDefs[i].Size;
            if (adoremunera.FieldDefs[i].DataType = ftBCD) then
              begin
                Campos.Soma[Campos.Count - 1] := true;
                Campos.Tamanho[Campos.Count - 1] := 8;
              end
            else
              Campos.Soma[Campos.Count - 1] := false;
          end;
        oRemuneracao.sbTotal := sbRemunera;
      end;
    // Cabeçalhos
    with oRemuneracao do
      begin
        Campos.Cabecalho[0] := 'Mes/Ano';
        Campos.Cabecalho[1] := 'Dias';
        Campos.Tamanho[1] := 5;
        Campos.Cabecalho[2] := '  Salario';
        Campos.Cabecalho[3] := '  H.Extra';
        Campos.Cabecalho[4] := 'Vlr H.Ext';
        Campos.Cabecalho[5] := '  Dom&Fer';
        Campos.Cabecalho[6] := 'Vlr Dom&F';
        Campos.Cabecalho[7] := '   Ad.Not';
        Campos.Cabecalho[8] := '   Gratif';
        Campos.Cabecalho[9] := 'Sal.Bruto';
        Campos.Cabecalho[10] := '  Ferias';
        Campos.Cabecalho[11] := '13.Adiant';
        Campos.Cabecalho[12] := 'Dta 13.Ad';
        Campos.Cabecalho[13] := ' 13.Saldo';
        Campos.Cabecalho[14] := 'Dta 13Sdo';
        Campos.Cabecalho[15] := 'Total Mes';

      end;
    oRemuneracao.DbGrid := DBGRemunera;
    oRemuneracao.DbGrid.DataSource := dsRemunera;
    oRemuneracao.ConfigureDBGrid;

    MovimentoTrab;


    // TBCDField(oDemitidos.DbGrid.Columns[1].Field).DisplayFormat := '#,###,##0';

    oMestre.oTable.DisableControls;
    with oMestre do
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          Campos.Total[i] := 0;
    oDemitidos.oTable.DisableControls;
    with oDemitidos do
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          Campos.Total[i] := 0;

    // MovimentoTrab;

    // preencha os dados
    // com cltfolha

    adocltcad.First;
    while not adocltcad.Eof do
      begin
        try
          adoTempo.Insert;
          for i := 0 to adocltcad.FieldCount - 1 do
            begin

              adoTempo.FieldByName(adocltcad.Fields[i].DisplayName).Value :=
                adocltcad.Fields[i].Value;
            end;
          // alterei categoria para 01 para todos os empregados do cltcad
          adoTempo.FieldByName('CATEGORIA').AsString := '01';
          adoTempo.Post;
        except
          ShowMessage('Erro Linha 9280 frelcltprod');
        end;
        adocltcad.Next;
      end;

    adocltcad.First;
    while not adocltcad.Eof do
      begin
        try
          adodemitidos.Filter := 'COD_RES = ''' + adocltcad.FieldByName
            ('CODIGO').AsString + '''';
          adodemitidos.Filtered := true;
          if adodemitidos.RecordCount > 0 then
            begin
              adodemitidos.Edit;

              for i := 0 to adocltcad.FieldCount - 1 do
                begin
                  if (uppercase(adocltcad.Fields[i].DisplayName) = 'DEMI') then
                    continue;
                  if (adodemitidos.FieldDefs.IndexOf(adocltcad.Fields[i]
                    .DisplayName) < 0) then
                    continue;
                  if (adocltcad.Fields[i].FieldKind = fkdata) then
                    adodemitidos.FieldByName(adocltcad.Fields[i].DisplayName)
                      .Value := adocltcad.Fields[i].Value;
                end;

              adodemitidos.Post;
            end;
        except
          ShowMessage('Erro Linha 9280 frelcltprod');
        end;
        adocltcad.Next;
      end;

    adodemitidos.Filtered := false;

    adodemitidos.First;
    while not adodemitidos.Eof do
      begin
        try
          adoTempo.Filter := 'CODIGO = ''' + adodemitidos.FieldByName('COD_RES')
            .AsString + '''';
          adoTempo.Filtered := true;
          if adoTempo.RecordCount > 0 then
            begin
              adoTempo.Edit;
              for i := 4 to adodemitidos.FieldCount - 1 do
                begin
                  if (adoTempo.FieldDefs.IndexOf(adodemitidos.Fields[i]
                    .DisplayName) < 0) then
                    continue;
                  if (adodemitidos.Fields[i].FieldKind = fkdata) then
                    adoTempo.FieldByName(adodemitidos.Fields[i].DisplayName)
                      .Value := adodemitidos.Fields[i].Value;
                end;
              adoTempo.Post;
            end;
          adodemitidos.Next;
        except
          ShowMessage('Erro Linha 9280 frelcltprod');
        end;

      end;
    adoTempo.Filtered := false;



    // POnha dados no adotempo a partir do ListaDiretoria
    {
      for i := 0 to Linhas.Count - 1 do
      begin
      if copy(Linhas[i], 1, 2) <> '30' then
      continue;
      adodiretoria.Insert;
      adodiretoria.FieldbyName('CODIGO').asString :=
      '_' + completezeros(inttostr(i), 2);
      adodiretoria.FieldbyName('INSCPIS').asString := copy(Linhas[i], 33, 11);
      if trim(copy(Linhas[i], 44, 8)) <> '' then
      adodiretoria.FieldbyName('ADMI').AsDateTime :=
      strtodate(copy(Linhas[i], 44, 2) + '/' + copy(Linhas[i], 46, 2) +
      '/' + copy(Linhas[i], 48, 4));
      adodiretoria.FieldbyName('CATEGORIA').asString :=
      copy(Linhas[i], 52, 2);
      adodiretoria.FieldbyName('NOME').asString := copy(Linhas[i], 54, 70);
      adodiretoria.FieldbyName('NUMERO').AsFloat := 0;
      adodiretoria.FieldbyName('CARTTRAB').asString := '';
      adodiretoria.FieldbyName('SERIE').asString := '';
      // adodiretoria.FieldByName('OPCAO').AsDateTime := strtodate('//');
      if trim(copy(Linhas[i], 155, 8)) <> '' then
      adodiretoria.FieldbyName('NASC').AsDateTime :=
      strtodate(copy(Linhas[i], 155, 2) + '/' + copy(Linhas[i], 157, 2) +
      '/' + copy(Linhas[i], 159, 4));
      adodiretoria.FieldbyName('CBO').asString := copy(Linhas[i], 163, 5);
      adodiretoria.FieldbyName('salariobruto').AsFloat :=
      strtofloat(copy(Linhas[i], 168, 15)) / 100;
      adodiretoria.Post;

      end;
      adodiretoria.First;
      while not adodiretoria.eof do
      begin
      try
      adoTempo.Insert;
      for i := 0 to adodiretoria.FieldCount - 1 do
      begin
      if (adoTempo.FieldDefs.IndexOf(adodiretoria.Fields[i]
      .DisplayName) < 0) then
      continue;
      if (adodiretoria.Fields[i].FieldKind = fkdata) then
      adoTempo.FieldbyName(adodiretoria.Fields[i].DisplayName).Value
      := adodiretoria.Fields[i].Value;
      end;
      adoTempo.Post;

      except
      ShowMessage('Erro Linha 9280 frelcltprod');
      end;
      adodiretoria.next;
      end;
      adodiretoria.First; }

    adoTempo.First;

    adocltcad.Filtered := false;

    while not oMestre.oTable.Eof do
      begin
        Funcaosoma(oMestre.Campos, oMestre.oTable, false);
        oMestre.oTable.Next;
      end;

    adodemitidos.First;
    while not oDemitidos.oTable.Eof do
      begin
        Funcaosoma(oDemitidos.Campos, oDemitidos.oTable, false);
        oDemitidos.oTable.Next;
      end;

    if RgOrdem.ItemIndex = 2 then
      begin
        adoTempo.Sort := 'NUMERO';
        adodemitidos.Sort := 'NUMERO';
      end
    else if RgOrdem.ItemIndex = 1 then
      begin
        adoTempo.Sort := 'Codigo';
        adodemitidos.Sort := 'Codigo';
      end
    else if RgOrdem.ItemIndex = 0 then
      begin
        adoTempo.Sort := 'Nome';
        adodemitidos.Sort := 'Nome';
      end;

    adoTempo.First;
    oMestre.DbGrid.Visible := true;
    oMestre.oTable.EnableControls;
    oMestre.sbTotal.Visible := true;
    oMestre.ColocaTotal;

    adodemitidos.First;
    oDemitidos.DbGrid.Visible := true;
    oDemitidos.oTable.EnableControls;
    oDemitidos.sbTotal.Visible := true;
    oDemitidos.ColocaTotal;

    adomovimento.First;
    oMovimento.DbGrid.Visible := true;
    oMovimento.oTable.EnableControls;
    oMovimento.sbTotal.Visible := true;
    oMovimento.ColocaTotal;

  finally
    screen.Cursor := oldcursor;
  end;
end;

procedure TfrmRAIS.spDadosSEFIPClick(Sender: TObject);
var
  tabela: string;

  i: integer;
  lin: string;

begin
  Memo10.Clear;
  Linhas.Clear;

  cbEmpresas.Items.Clear;
  cbEmpresas.Items.Add('<nenhuma empresa>');
  if OpenTextFileDialog1.Execute then
    begin
      tabela := OpenTextFileDialog1.FileName;
      Linhas := ListaRegistros(tabela, tamlin);
      for i := 0 to Linhas.Count - 1 do
        begin
          if copy(Linhas[i], 23, 1) = '0' then // tipo do registro
            begin // dados do registro 00 Responsável
              Memo1.Clear;
              Memo1.Lines.Add('');
              Memo1.Lines[Memo1.Lines.Count - 1] :=
                '*** Informações do Responsável ***';
              Memo1.Lines.Add('');
              lin := '';
              // tipo inscriçao
              if copy(Linhas[i], 39, 1) = '1' then
                lin := 'CNPJ:';
              if copy(Linhas[i], 39, 1) = '3' then
                lin := lin + 'CEI:';
              if copy(Linhas[i], 39, 1) = '4' then
                lin := lin + 'CPF:';
              lin := lin + copy(Linhas[i], 7, 14) + ' prefixo:' +
                copy(Linhas[i], 21, 2);

              // Nome responsável
              lin := lin + '    Responsavel:' + trim(copy(Linhas[i], 40, 40));

              lin := lin + '    Data Geração:' + copy(Linhas[i], 233, 2) + '/' +
                copy(Linhas[i], 235, 2) + '/' + copy(Linhas[i], 237, 4);
              // lin := lin + '    Contato:' + copy(Linhas[i], 100, 20);
              Memo1.Lines[Memo1.Lines.Count - 1] := lin;
              Memo1.Lines.Add('');
              lin := '';
              lin := lin + 'End.:' + copy(Linhas[i], 80, 40);
              lin := trim(lin) + '     Num.:' + copy(Linhas[i], 120, 6);
              lin := lin + '  ' + trim(copy(Linhas[i], 126, 21));
              lin := lin + '     Bairro:' + trim(copy(Linhas[i], 147, 19));
              lin := lin + '     CEP:' + copy(Linhas[i], 166, 8);
              lin := lin + '     Cod.Munic:' + copy(Linhas[i], 174, 7);
              lin := lin + '     CIDADE:' + trim(copy(Linhas[i], 181, 30));
              lin := lin + '     UF:' + copy(Linhas[i], 211, 2);
              lin := lin + '     Tel.:(' + copy(Linhas[i], 213, 2) + ')' +
                copy(Linhas[i], 215, 9);

              Memo1.Lines[Memo1.Lines.Count - 1] := lin;

              Memo1.Lines.Add('');
              lin := 'Dados Responsável:';
              lin := lin + trim(copy(Linhas[i], 286, 52));

              lin := lin + '   e-mail:' + trim(copy(Linhas[i], 241, 45));
              lin := lin + '   CPF:' + copy(Linhas[i], 362, 11);
              lin := lin + '   Nasc.:' + copy(Linhas[i], 385, 2) + '/' +
                copy(Linhas[i], 387, 2) + '/' + copy(Linhas[i], 389, 4);
              Memo1.Lines[Memo1.Lines.Count - 1] := lin;
              // Memo1.Lines.Add('');
              { lin := '';

                lin := lin + 'Tipo Insc.Forn. Folha:' + copy(Linhas[i], 327, 1);
                //
                if copy(Linhas[i], 327, 1) = '1' then
                lin := lin + '  CNPJ:';
                if copy(Linhas[i], 327, 1) = '2' then
                lin := lin + '  CEI:';
                if copy(Linhas[i], 327, 1) = '3' then
                lin := lin + '  CPF:';
                // Inscrição
                lin := lin + copy(Linhas[i], 328, 14);
                lin := lin + '  Fim:' + copy(Linhas[i], 360, 1);

                Memo1.Lines[Memo1.Lines.Count - 1] := lin; }
            end;
          if copy(Linhas[i], 23, 1) = '1' then
            begin // Informações da Empresa

              Memo10.Lines.Add('');
              Memo10.Lines[Memo10.Lines.Count - 1] :=
                '*** Informações da Empresa ***';
              Memo10.Lines.Add('');
              lin := '';
              // tipo inscriçao empresa
              if copy(Linhas[i], 282, 1) = '1' then
                lin := lin + 'CNPJ:';
              if copy(Linhas[i], 3, 1) = '2' then
                lin := lin + ' CEI:';
              // Inscrição
              lin := lin + copy(Linhas[i], 7, 14) + copy(Linhas[i], 21, 2);
              // Nome responsável
              lin := lin + '  Razão Social:' + trim(copy(Linhas[i], 24, 52));
              cbEmpresas.Items.Add(trim(copy(Linhas[i], 24, 52)));
              Memo10.Lines[Memo10.Lines.Count - 1] := lin;
              Memo10.Lines.Add('');
              lin := '';
              lin := lin + '  Logradouro:' + trim(copy(Linhas[i], 76, 40));
              lin := lin + ',' + trim(copy(Linhas[i], 116, 6));
              lin := lin + '  Bairro:' + trim(copy(Linhas[i], 143, 19));
              lin := lin + '  CEP:' + copy(Linhas[i], 162, 8);
              lin := lin + '  Cod.Mun.:' + copy(Linhas[i], 170, 6);
              lin := lin + '  CIDADE:' + trim(copy(Linhas[i], 177, 30));
              lin := lin + '  UF:' + copy(Linhas[i], 207, 2);
              lin := lin + '     Tel.:(' + copy(Linhas[i], 209, 2) + ')' +
                copy(Linhas[i], 211, 9);
              Memo10.Lines[Memo10.Lines.Count - 1] := lin;
              Memo10.Lines.Add('');
              lin := '';
              lin := lin + 'email:' + trim(copy(Linhas[i], 220, 45));
              lin := lin + '  Ativ.Eco.:' + trim(copy(Linhas[i], 265, 7));
              lin := lin + '  Nat.Jur.:' + copy(Linhas[i], 272, 4);
              lin := lin + '  Num.Prop.:' + copy(Linhas[i], 276, 4);
              lin := lin + '  DataBase:' + trim(copy(Linhas[i], 280, 2));
              Memo10.Lines[Memo10.Lines.Count - 1] := lin;

              Memo10.Lines.Add('');
              lin := '';
              Memo10.Lines[Memo10.Lines.Count - 1] := lin;
            end;
        end;
    end;
  Memo1.Refresh;
  cbEmpresas.Visible := true;
  cbEmpresas.ItemIndex := -1;

end;

procedure TfrmRAIS.SpeedButton1Click(Sender: TObject);
var
  i: integer;
  tipoins, prefixoinscricao, inscricao, salariocontratual, linhawrite, linha,
    demistr, nacionalidade, tcpf, tipoadmi, tiposalario, horassemanais,
    vinculoempregaticio, TipoDemi, mmadiant13, mmsdo13, adiant13, sdo13,
    avisoprevioindenizado, feriasindenizada, multafgts, grauinst, datademi,
    municipio,decimonarescisao: string;
  bmark: Tbytes;
  remun, tsalbaseprev, tsalbasefgts, ttransicao, remun_decimo, tsalbase: double;
  dataopcao: TdateTime;
  indicativorecolhimetofgts: string;
  remun13demitidos, remun13demitidosinss: double;
  retdemi, retmov: Boolean;
  tnumero, tcarttrab, tserie, topcao, tadmi, tcategoria, remuneracao,
    horasextra: string;
  sequencial: integer;
  diasafast: string;
  motivoafast1, inicioafast1, fimafast1, motivoafast2, inicioafast2, fimafast2,
    motivoafast3, inicioafast3, fimafast3: string;

   dataisind : TDate;
   isind,isind_res :string;

begin
  if (Linhas = nil) then
    begin
      ShowMessage('Falta Dados Cadastro Rais ');
      Exit;
    end;
  if adoTempo.RecordCount < 1 then
    begin
      ShowMessage('Consulte Antes ');
      Exit;
    end;
  if cbEmpresas.ItemIndex < 1 then
    begin
      ShowMessage('Escolha a Empresa Primeiro');
      Exit;
    end;

  LinhasWrite.Clear;
  sequencial := 0;
  for i := 0 to Linhas.Count - 1 do
    begin

      if copy(Linhas[i], 23, 1) = '0' then
        begin // dados do registro 00 Responsável
          inc(sequencial, 1);
          Linhas[i] := completezeros(inttostr(sequencial), 6) +
            copy(Linhas[i], 7, 226) + FormatDateTime('DDMMYYYY', dtData1.Date) +
            copy(Linhas[i], 241);

          LinhasWrite.Add(Linhas[i] + CHR($D) + CHR($A));

        end
      else if (copy(Linhas[i], 23, 1) = '1') and
        (trim(cbEmpresas.Items[cbEmpresas.ItemIndex]) = trim(copy(Linhas[i], 24,
        52))) then
        begin // dados do registro 00 Responsável
          inc(sequencial, 1);
          LinhasWrite.Add(completezeros(inttostr(sequencial), 6) +
            copy(Linhas[i], 7, 291) + '2013' + copy(Linhas[i], 302) + CHR($D)
            + CHR($A));
          inscricao := copy(Linhas[i], 7, 14);
          prefixoinscricao := copy(Linhas[i], 21, 2);

        end;

    end;

  for i := 0 to LinhasWrite.Count - 1 do
    begin
      if copy(LinhasWrite[i], 23, 1) = '0' then
        LinhasWrite[0] := copy(LinhasWrite[0], 1, 6) + inscricao +
          prefixoinscricao + copy(LinhasWrite[0], 23);
    end;

  bmark := adoTempo.GetBookMark();
  adoTempo.DisableControls;
  adoTempo.Sort := 'INSCPIS';

  // a nossa base é março
  dataisind := strtodate('31/03/'+FormatdateTime('yyyy',fim));


  adoTempo.First;
  with adoTempo do
    begin
      while not Eof do
        begin
          // montagem do registro 2
          grauinst := '02'; // default é grau 02

          if trim(FieldByName('GRAUINST').AsString) <> '' then
            grauinst := FieldByName('GRAUINST').AsString;

          nacionalidade := '10'; // nacionalidade default
          tcpf := completezeros(copy(trim(FieldByName('CPF').AsString),
            1, 11), 11);

          tipoadmi := '01'; // Tipo admissão (01 ou 02) ????
          tiposalario := '1'; // tipo salario //sempre 1

          if ((FieldByName('DEMI').AsDateTime > strtodate('01/01/1900')) and
            (FieldByName('DEMI').AsDateTime <= fim)) then
            begin

               tsalbase := oAtualFolha.CalcSalbase(FieldByName('CODIGO').AsString,
                FieldByName('SALBASE').AsFloat, FieldByName('ADMI')
               .AsDateTime, FieldByName('DEMI').AsDateTime);

            end
            else
               tsalbase := oAtualFolha.CalcSalbase(FieldByName('CODIGO').AsString,
                FieldByName('SALBASE').AsFloat, FieldByName('ADMI')
               .AsDateTime, fim);



          salariocontratual :=
            completezeros(tireosdecimais(trim(floattostrf(tsalbase, ffnumber,
            12, 2))), 9);
          // EC 141/2026: horas semanais conforme data do fim do ano-base
          if fim < EncodeDate(2026, 12, 16) then
            horassemanais := '44'
          else if fim < EncodeDate(2027, 12, 16) then
            horassemanais := '42'
          else
            horassemanais := '40';
          vinculoempregaticio := '20'; // sempre 20 para mlsa
          if completezeros(copy(trim(FieldByName('categoria').AsString), 1, 2),
            2) <> '01' then
            begin
              Next;
              continue;
              tcarttrab := complete('', 8);
              tserie := complete('', 5);
              tadmi := complete('', 8);
              tcategoria := completezeros('', 2);
            end
          else
            begin
              tcarttrab :=
                completezeros(copy(trim(FieldByName('carttrab').AsString),
                1, 7), 8);
              tserie := completezeros
                (copy(trim(sonumerico(trim(FieldByName('serie').AsString))),
                1, 4), 5);
              tadmi := FormatDateTime('DDMMYYYY',
                FieldByName('admi').AsDateTime);
              tcategoria :=
                completezeros(copy(trim(FieldByName('categoria').AsString),
                1, 2), 2);
            end;

          linha := ''; // tipo registro 2
          inc(sequencial, 1);
          linha := completezeros(inttostr(sequencial), 6) + inscricao +
            prefixoinscricao + '2'; // + complete('', 528);

          linha := linha + complete(trim(FieldByName('inscpis').AsString), 11) +
            CompleteDireita(trim(FieldByName('nome').AsString), 52) +

            FormatDateTime('DDMMYYYY', FieldByName('NASC').AsDateTime) +
            nacionalidade + '0000' + // ano chegada ao pais...
            grauinst +
          // grau de instrução temos que incluir no cadastr (01 a 11) tabela?
            tcpf + completezeros(tcarttrab, 8) + completezeros(tserie, 5) +
            tadmi + tipoadmi + salariocontratual + tiposalario + horassemanais +
            completezeros(copy(trim(FieldByName('CBO').AsString), 1, 6), 6) +
            vinculoempregaticio;

          TipoDemi := '00';
          datademi := '0000';
          avisoprevioindenizado := '000000000';
          feriasindenizada := '00000000';
          multafgts := '00000000';

          decimonarescisao :='000000000';
           isind_res := '00000000';
          {
            Motivo SEFIP RAIS
            Pedido J 21
            Término de Contrato I3 12
            Dispensa sem justa causa I1 11
            Justa Causa (empregador) H 10
            Falecimento S2 60
            Falecimento acidente de trabalho S3 62


            Percebi que aqui deveriam ser incluídos aqueles trabalhadores com movimentação U3
            (aposentadoria por invalidez) que para RAIS se equipara a desligamento,
            o que para o SEFIP é apenas o inicio de um afastamento. Depois trato disto pessoalmente
          }
          if ((FieldByName('DEMI').AsDateTime > strtodate('01/01/1900')) and
            (FieldByName('DEMI').AsDateTime <= fim)) then
            begin
              // default pedido de demissao
              TipoDemi := '21';
              adodemitidos.Filtered := false;
              adodemitidos.Filter := 'COD_RES = ''' + FieldByName('CODIGO')
                .AsString + '''';
              adodemitidos.Filtered := true;
              if adodemitidos.RecordCount > 0 then
                begin
                  // 'DISPENSA COM JUSTA CAUSA';
                  if adodemitidos.FieldByName('TipoDemi').AsString = 'H ' then
                    TipoDemi := '10'
                    // 'DISPENSA SEM JUSTA CAUSA'; // 01
                  else if adodemitidos.FieldByName('TipoDemi').AsString = 'I1'
                  then
                    TipoDemi := '11'
                    // 'POR CULPA RECÍPROCA OU FORÇA MAIOR';
                  else if adodemitidos.FieldByName('TipoDemi').AsString = 'B '
                  then
                    TipoDemi := '00'
                    // falecimento
                  else if adodemitidos.FieldByName('TipoDemi').AsString = 'S2'
                  then
                    TipoDemi := '60'
                    // falecimento
                  else if adodemitidos.FieldByName('TipoDemi').AsString = 'S3'
                  then
                    TipoDemi := '62'

                    // 'TERMINO DE CONTRATO A TERMO';
                  else if TipoDemi = 'I3' then
                    TipoDemi := '12'
                    // 'PEDIDO DE DEMISSÃO';
                  else if TipoDemi = 'J ' then
                    TipoDemi := '21'
                    // 'OUTROS MOTIVOS  ';
                  else if TipoDemi = 'L ' then
                    TipoDemi := '00'
                  else if trim(TipoDemi) = '' then
                    TipoDemi := '00';
                  avisoprevioindenizado :=
                    completezeros
                    (tireosdecimais(floattostrf(adodemitidos.FieldByName
                    ('AVISO_RES').AsFloat, ffnumber, 9, 2)), 9);
                  feriasindenizada :=
                    completezeros
                    (tireosdecimais(floattostrf(adodemitidos.FieldByName
                    ('FERIAS_RES').AsFloat, ffnumber, 8, 2)), 8);

                  multafgts :=
                    completezeros
                    (tireosdecimais(floattostrf(adodemitidos.FieldByName
                    ('MULTA_RES').AsFloat, ffnumber, 8, 2)), 8);

                end;
              datademi := FormatDateTime('ddmm',
                adodemitidos.FieldByName('Demi').AsDateTime);

              decimonarescisao :=  completezeros
                    (tireosdecimais(floattostrf(adodemitidos.FieldByName
                    ('DECIMO_RES').AsFloat, ffnumber, 9, 2)), 9);
              isind_res :=  completezeros
                    (tireosdecimais(floattostrf(adodemitidos.FieldByName
                    ('ISIND_RES').AsFloat, ffnumber, 8, 2)), 8);


              linha := linha + TipoDemi + datademi;
              adodemitidos.Filtered := false;
            end
          else
            begin
              linha := linha + TipoDemi + '0000';
            end;

          adoremunera.Filter := 'CODIGO = ''' + FieldByName('CODIGO')
            .AsString + '''';
          adoremunera.Filtered := true;
          adoremunera.Sort := 'DATA';
          remuneracao := '';
          horasextra := '';
          mmadiant13 := '00';
          mmsdo13 := '00';
          adiant13 := '000000000';
          sdo13 := '000000000';
          if adoremunera.RecordCount > 0 then
            begin
              adoremunera.First;
              i := strtoint(FormatDateTime('mm', adoremunera.FieldByName('DATA')
                .AsDateTime));
              while i > 1 do
                begin
                  remuneracao := remuneracao + '000000000';
                  horasextra := horasextra + '000';
                  i := i - 1;
                end;
              while not adoremunera.Eof do
                begin
                  remuneracao := remuneracao +
                    completezeros
                    (tireosdecimais
                    (trim(floattostrf(adoremunera.FieldByName('BRUTO').AsFloat +
                    adoremunera.FieldByName('VLRFERIAS').AsFloat, ffnumber,
                    9, 2))), 9);

                  horasextra := horasextra +
                    completezeros
                    (tireosdecimais
                    (trim(floattostrf(adoremunera.FieldByName('HExt50').AsFloat,
                    ffnumber, 3, 0))), 3);

                  if adoremunera.FieldByName('VlrAdiant13').AsFloat <> 0 then
                    begin
                      adiant13 :=
                        completezeros
                        (tireosdecimais
                        (trim(floattostrf(adoremunera.FieldByName('VlrAdiant13')
                        .AsFloat, ffnumber, 9, 2))), 9);
                      mmadiant13 := FormatDateTime('mm',
                        adoremunera.FieldByName('DataAdiant13').AsDateTime);
                      if (adiant13 = '000000000') then
                        mmadiant13 := '00';
                    end;
                  if adoremunera.FieldByName('VlrSaldo13').AsFloat <> 0 then
                    begin
                      sdo13 := completezeros
                        (tireosdecimais
                        (trim(floattostrf(adoremunera.FieldByName('Vlrsaldo13')
                        .AsFloat, ffnumber, 9, 2))), 9);
                      mmsdo13 := FormatDateTime('mm',
                        adoremunera.FieldByName('DataSaldo13').AsDateTime);
                      if (sdo13 = '000000000') then
                        mmsdo13 := '00';
                    end;
                  adoremunera.Next;
                end;
              i := length(remuneracao) div 9;
              while i < 12 do
                begin
                  remuneracao := remuneracao + '000000000';
                  horasextra := horasextra + '000';
                  i := i + 1;
                end;

            end
          else
            begin
              i := 13;
              while i > 1 do
                begin
                  remuneracao := remuneracao + '000000000';
                  horasextra := horasextra + '000';
                  i := i - 1;
                end;
            end;
          adoremunera.Filtered := false;

          if (sdo13 = '000000000') and (decimonarescisao <> '000000000') then
          begin
              sdo13 :=  decimonarescisao;
              mmsdo13 := copy(datademi,3,2);
          end;


          linha := linha + remuneracao + adiant13 + mmadiant13 + sdo13
            + mmsdo13;
          linha := linha + completezeros(trim(FieldByName('COR').AsString), 1);
          // indicador de deficiencia (1 sim / 2 nao)
          linha := linha + '2';
          // Tipo deficiencia  0 - nenhuma, 1- física,2-auditiva,3-visual,4-intelectual,5-multiplpa,6-reabilitado
          linha := linha + '0';
          // Indicador de alvará 1 - tem alvara judicial p/trabalhar; 2- nao tem alvará judicial
          linha := linha + '2';
          // aviso previo indenizados
          linha := linha + avisoprevioindenizado;
          if (uppercase(trim(FieldByName('SEXO').AsString)) = 'M') or
            (FieldByName('SEXO').AsString = ' ') then
            linha := linha + '1'
          else
            linha := linha + '2';

          // afastamentos

          diasafast := '000';
          motivoafast1 := '00';
          inicioafast1 := '0000';
          fimafast1 := '0000';
          motivoafast2 := '00';
          inicioafast2 := '0000';
          fimafast2 := '0000';
          motivoafast3 := '00';
          inicioafast3 := '0000';
          fimafast3 := '0000';
          adomovimento.Filter := 'COD_MOV = ''' + FieldByName('CODIGO')
            .AsString + '''';
          adomovimento.Filtered := true;
          if adomovimento.RecordCount > 0 then
            begin
              // caso de aposentadoria po invalidez no ano anterior  // e
              // não foi demitido
              if (adomovimento.FieldByName('SAI_RAIS').asboolean = true) and
                (FieldByName('DEMI').AsDateTime < strtodate('01/01/1900')) then
                begin
                  adomovimento.Filtered := false;
                  Dec(sequencial, 1);
                  linha := '';
                  Next;
                  continue;
                end;

              if (adomovimento.FieldByName('DATAAFAST_U3').AsDateTime >
                strtodate('01/01/1900')) then
                begin
                  TipoDemi := adomovimento.FieldByName
                    ('MOTIVOAFAST_U3').AsString;
                  linha := copy(linha, 1, 156) + TipoDemi +
                    FormatDateTime('ddmm',
                    adomovimento.FieldByName('DATAAFAST_U3').AsDateTime) +
                    copy(linha, 163);
                end;

              diasafast :=
                completezeros(inttostr(adomovimento.FieldByName('DIASAFAST')
                .AsInteger), 3);
              if (trim(adomovimento.FieldByName('INICIOAFAST1').AsString) <> '')
              then
                begin
                  inicioafast1 := adomovimento.FieldByName
                    ('INICIOAFAST1').AsString;
                  fimafast1 := adomovimento.FieldByName('FIMAFAST1').AsString;
                  motivoafast1 := adomovimento.FieldByName
                    ('MOTIVOAFAST1').AsString;
                end;
              if (trim(adomovimento.FieldByName('INICIOafast2').AsString) <> '')
              then
                begin
                  inicioafast2 := adomovimento.FieldByName
                    ('INICIOafast2').AsString;
                  fimafast2 := adomovimento.FieldByName('FIMafast2').AsString;
                  motivoafast2 := adomovimento.FieldByName
                    ('MOTIVOafast2').AsString;
                end;
              if (trim(adomovimento.FieldByName('INICIOAFAST3').AsString) <> '')
              then
                begin
                  inicioafast3 := adomovimento.FieldByName
                    ('INICIOAFAST3').AsString;
                  fimafast3 := adomovimento.FieldByName('FIMAFAST3').AsString;
                  motivoafast3 := adomovimento.FieldByName
                    ('MOTIVOAFAST3').AsString;
                end;

            end;
          adomovimento.Filtered := false;
          linha := linha + motivoafast1 + inicioafast1 + fimafast1 +
            motivoafast2 + inicioafast2 + fimafast2 + motivoafast3 +
            inicioafast3 + fimafast3 + diasafast + feriasindenizada;
          // bancos horas// dissidio coletivo // gratificações
          linha := linha + '000000000000000000000000000000' + multafgts;
          // contribuiçao associativa 1 e 2
          linha := linha + '00000000000000000000000000000000000000000000';
          // contribuição sindical cnpj e valor   ?????
          isind := '00000000';
          if FieldByName('ADMI').AsDateTime > dataisind  then
              isind := '00000000'
          else
          begin
             if ((FieldByName('DEMI').AsDateTime > strtodate('01/01/1900')) and
                (FieldByName('DEMI').AsDateTime <= primeirodiames(dataisind))) then
               begin
                 isind := isind_res;

            end
            else
            begin
               tsalbase := oAtualFolha.CalcSalbase(FieldByName('CODIGO').AsString,
                FieldByName('SALBASE').AsFloat, FieldByName('ADMI')
               .AsDateTime, dataisind);
                isind := completezeros(
                    Tireosdecimais(FloatTostrF(ptRound(tsalbase/30,2),ffNumber,8,2)),8);

            end;
          end;
          linha := linha + '15243363000125'+isind;
          // contribuição assistencialcnpj e valor
          linha := linha + '0000000000000000000000';
          // contribuição confederativa cnpj e valor
          linha := linha + '0000000000000000000000';
          // municipio local de trabalho
          municipio := '2911204';
          {
            1    SENHOR DO BOMFIM    NOVA IBIA    2922755
            2    CORAÇÃO DE MARIA    NOVA IBIA    2922755
            3    PIMENTEIRAS    NOVA IBIA    2922755
            4    SÃO JOSÉ    WENCESLAU GUIMARÃES    2933505
            5    LADEIRA GRANDE    GANDU    2911204
            6    ITALIA    GANDU    2911204
            7    PETROLINA VELHA    GANDU    2911204
            8    PETROLINA NOVA    GANDU    2911204
            9    PAINEIRAS    IBIRAPITANGA    2912707
            11    PAIN ECO    IBIRAPITANGA    2912707
            12    PAIN SEDE    IBIRAPITANGA    2912707
            14    ESCRITORIO    GANDU    2911204
            16    DIRETORIA    GANDU    2911204
            18    CAMINHAO    GANDU    2911204
            26    TIBIRICA    IBIRAPITANGA    2912707
          }

          if (copy(FieldByName('FAZENDA').AsString, 1, 2) = ' 1') or
            (copy(FieldByName('FAZENDA').AsString, 1, 2) = ' 2') or
            (copy(FieldByName('FAZENDA').AsString, 1, 2) = ' 3') then
            municipio := '2922755'
          else if (copy(FieldByName('FAZENDA').AsString, 1, 2) = ' 4') then
            municipio := '2933505'
          else if (copy(FieldByName('FAZENDA').AsString, 1, 2) = ' 9') or
            (copy(FieldByName('FAZENDA').AsString, 1, 2) = '11') or
            (copy(FieldByName('FAZENDA').AsString, 1, 2) = '12') or
            (copy(FieldByName('FAZENDA').AsString, 1, 2) = '26') then
            municipio := '2912707';

          linha := linha + municipio;

          linha := linha + horasextra;
          // filiado a sindicato 1-sim 2-nao
          linha := linha + '2';
          // informação usada pela empresa
          linha := linha + '            ' + CHR($D) + CHR($A);
          LinhasWrite.Add(linha);
          Next
        end;
    end;

  // criar registro 9 que encerra movimento
  inc(sequencial, 1);
  linha := completezeros(inttostr(sequencial), 6) + inscricao + prefixoinscricao
    + '9'; // + complete('', 528);
  // total de registros do tipo 1
  linha := linha + completezeros('1', 6);
  // total de registros tipo 2
  linha := linha + completezeros(inttostr(sequencial - 3), 6);
  linha := linha + complete('', 516);
  linha := linha + CHR($D) + CHR($A);
  LinhasWrite.Add(linha);

  adomovimento.Filtered := false;
  adomovimento.First;
  adoTempo.Sort := '';

  adoTempo.GotoBookmark(bmark);

  if RgOrdem.ItemIndex = 2 then
    begin
      adoTempo.Sort := 'NUMERO';
      adodemitidos.Sort := 'NUMERO';
    end
  else if RgOrdem.ItemIndex = 1 then
    begin
      adoTempo.Sort := 'Codigo';
      adodemitidos.Sort := 'Codigo';
    end
  else if RgOrdem.ItemIndex = 0 then
    begin
      adoTempo.Sort := 'Nome';
      adodemitidos.Sort := 'Nome';
    end;

  adoTempo.EnableControls;
  adodemitidos.Filtered := false;
  adodemitidos.First;

  for i := 0 to Linhas.Count - 1 do
    begin

      if copy(Linhas[i], 1, 2) = '90' then
        begin // dados do registro 00 Responsável
          LinhasWrite.Add(Linhas[i] + CHR($D) + CHR($A));
        end;

    end;

  SaveTextFileDialog1.DefaultExt := 'DEC';
  if SaveTextFileDialog1.Execute then
    begin
      if not WriteLista(LinhasWrite, SaveTextFileDialog1.FileName) then
        begin
          ShowMessage('Falha ao gravar arquivo:' +
            SaveTextFileDialog1.FileName);
        end;
    end;

end;

procedure TfrmRAIS.SpeedButton2Click(Sender: TObject);
begin
if PageControl1.TabIndex = 0  then
begin

 GenericoExportaExcel(adotempo,dbgmestre,SaveDialog1,ExcelApplication1);


end
else if PageControl1.TabIndex = 1  then
begin
   GenericoExportaExcel(adotempo,dbgdetalhe,SaveDialog1,ExcelApplication1);

end
else if PageControl1.TabIndex = 4  then
begin

    GenericoExportaExcel(adodemitidos,dbdemitidos,SaveDialog1,ExcelApplication1);

end
else if PageControl1.TabIndex = 5  then
begin
    GenericoExportaExcel(adomovimento,dbgmovimento,SaveDialog1,ExcelApplication1);
end;

end;





function TfrmRAIS.TRansfDemitidos: Boolean;
var
  adoRescisao: TAdoDataSet;
  messeguinte: Tdate;
begin
  result := true;
  adoRescisao := TAdoDataSet.Create(self);
  // messeguinte := UltimoDiaMes(dtData1.Date)+1;
  adoRescisao := DevolveQuery('SELECT * FROM RESCISAO WHERE ' +
    '(substr(dtos(DEMI), 1, 6) >= ''' + FormatDateTime('yyyymm', inicio) +
    ''') AND ' + '(substr(dtos(DEMI), 1, 6) <= ''' + FormatDateTime('yyyymm',
    fim) + ''') ', dmadofinan.PATH_TRABALHO, '', adoRescisao);

  if (adodemitidos.Recordset <> nil) then
    begin
      if (adodemitidos.FieldDefs <> nil) then
        adodemitidos.FieldDefs.Clear;
      adodemitidos.active := false;
      adodemitidos.Recordset := nil;

    end;
  // AdoDemitidos := //TAdoDataSet.Create(self);
  with adodemitidos.FieldDefs.AddFieldDef do
    begin
      Name := 'COD_RES';
      DataType := ftstring;
      Size := 4;

    end;
  with adodemitidos.FieldDefs.AddFieldDef do
    begin
      Name := 'INSCPIS';
      DataType := ftstring;
      Size := 11;
    end;
  with adodemitidos.FieldDefs.AddFieldDef do
    begin
      Name := 'NUMERO';
      DataType := ftBCD;
    end;
  with adodemitidos.FieldDefs.AddFieldDef do
    begin
      Name := 'NOME';
      DataType := ftstring;
      Size := 40;
    end;
  with adodemitidos.FieldDefs.AddFieldDef do
    begin
      Name := 'FAZENDA';
      DataType := ftstring;
      Size := 4;
    end;

  with adodemitidos.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPODEMI';
      DataType := ftstring;
      Size := 2;
    end;
  with adodemitidos.FieldDefs.AddFieldDef do
    begin
      Name := 'ADMI';
      DataType := ftDate;
    end;

  with adodemitidos.FieldDefs.AddFieldDef do
    begin
      Name := 'DEMI';
      DataType := ftDate;
    end;

  with adodemitidos.FieldDefs.AddFieldDef do
    begin
      Name := 'SALBRUTO_RES';
      DataType := ftBCD;
      // Size := 2;
    end;
  with adodemitidos.FieldDefs.AddFieldDef do
    begin
      Name := 'DECIMO_RES';
      DataType := ftBCD;
      // Size := 2;

    end;
  with adodemitidos.FieldDefs.AddFieldDef do
    begin
      Name := 'INSSDECIMO_RES';
      DataType := ftBCD;
      // Size := 2;

    end;

  with adodemitidos.FieldDefs.AddFieldDef do
    begin
      Name := 'FERIAS_RES';
      DataType := ftBCD;

    end;
  with adodemitidos.FieldDefs.AddFieldDef do
    begin
      Name := 'AVISO_RES';
      DataType := ftBCD;

    end;
  with adodemitidos.FieldDefs.AddFieldDef do
    begin
      Name := 'MULTA_RES';
      DataType := ftBCD;

    end;

  with adodemitidos.FieldDefs.AddFieldDef do
    begin
      Name := 'ISIND_RES';
      DataType := ftBCD;

    end;


  adodemitidos.CreateDataSet;
  while not adoRescisao.Eof do

    begin
      adodemitidos.Insert;
      adodemitidos.FieldByName('COD_RES').AsString :=
        adoRescisao.FieldByName('TRAB').AsString;
      adodemitidos.FieldByName('TIPODEMI').AsString :=
        adoRescisao.FieldByName('TIPODEMI').AsString;

      adodemitidos.FieldByName('DEMI').AsDateTime :=
        adoRescisao.FieldByName('DEMI').AsDateTime;

      adodemitidos.FieldByName('ADMI').AsDateTime :=
        adoRescisao.FieldByName('ADMI').AsDateTime;

      adodemitidos.FieldByName('SALBRUTO_RES').AsFloat :=
        adoRescisao.FieldByName('SALARIO').AsFloat + adoRescisao.FieldByName
        ('VLRHORAS').AsFloat + // (vlr_hxa e vlr_hxn)
        adoRescisao.FieldByName('GRATIF').AsFloat + adoRescisao.FieldByName
        ('VLRDOMINGO').AsFloat;

      // TObjRescisao(ListaRescisao.Objects[i]).SALARIO +          adoRescisao.FieldbyName('TOTDECIMO').AsFloat
      // TObjRescisao(ListaRescisao.Objects[i]).GRATIF +
      // TObjRescisao(ListaRescisao.Objects[i]).VLRHORAS +
      // TObjRescisao(ListaRescisao.Objects[i]).VLRDOMINGOS;

      adodemitidos.FieldByName('DECIMO_RES').AsFloat :=
        adoRescisao.FieldByName('TOTDECIMO').AsFloat - adoRescisao.FieldByName
        ('ADIANT_DEC').AsFloat;
      if adodemitidos.FieldByName('DECIMO_RES').AsFloat < 0 then
        adodemitidos.FieldByName('DECIMO_RES').AsFloat := 0;
      // adoRescisao.FieldbyName('TOTDECIMO').AsFloat;
      adodemitidos.FieldByName('INSSDECIMO_RES').AsFloat :=
        adoRescisao.FieldByName('TOTDECIMO').AsFloat;
            // imposto sindical
      adodemitidos.FieldByName('ISIND_RES').AsFloat :=
        adoRescisao.FieldByName('ISIND').AsFloat;



      // TObjRescisao(ListaRescisao.Objects[i]).DECIMO;
      adodemitidos.FieldByName('FERIAS_RES').AsFloat :=
        adoRescisao.FieldByName('FERIAS').AsFloat + adoRescisao.FieldByName
        ('FERIASPROP').AsFloat + adoRescisao.FieldByName('FERIASTERC').AsFloat;
      // TObjRescisao(ListaRescisao.Objects[i]).FERIAS +
      // TObjRescisao(ListaRescisao.Objects[i]).FERIASPROP +
      // TObjRescisao(ListaRescisao.Objects[i]).FERIASTERC;
      adodemitidos.FieldByName('AVISO_RES').AsFloat :=
        adoRescisao.FieldByName('AVISOINDZ').AsFloat + adoRescisao.FieldByName
        ('AVISODEC').AsFloat;
      // TObjRescisao(ListaRescisao.Objects[i]).AVISOINDZ +
      // TObjRescisao(ListaRescisao.Objects[i]).AVISODEC;
      adodemitidos.FieldByName('MULTA_RES').AsFloat :=
        ptround((adoRescisao.FieldByName('MULTAFGTS').AsFloat/5)*4,2);
      // TObjRescisao(ListaRescisao.Objects[i]).MULTAFGTS;
      adodemitidos.Post;
      adoRescisao.Next;
    end;

  messeguinte := fim + 1;
  adoRescisao := DevolveQuery
    ('SELECT * FROM RESCISAO WHERE SUBSTR(DTOS(DEMI),1,8) >= ''' +
    FormatDateTime('yyyymmdd', messeguinte) + ''' AND ' +
    ' SUBSTR(DTOS(DEMI),1,8) <= ''' + FormatDateTime('yyyymmdd',
    messeguinte + 6) + ''' '

    , dmadofinan.PATH_TRABALHO, '', adoRescisao);

  while not adoRescisao.Eof do

    begin

      if (adoRescisao.FieldByName('TIPODEMI').AsString <> 'I1') and
        (adoRescisao.FieldByName('TIPODEMI').AsString <> 'I3') then
        begin
          adoRescisao.Next;
          continue;
        end;

      adodemitidos.Insert;

      adodemitidos.FieldByName('DEMI').AsDateTime :=
        adoRescisao.FieldByName('DEMI').AsDateTime;
      adodemitidos.FieldByName('ADMI').AsDateTime :=
        adoRescisao.FieldByName('ADMI').AsDateTime;

      adodemitidos.FieldByName('COD_RES').AsString :=
        adoRescisao.FieldByName('TRAB').AsString;
      adodemitidos.FieldByName('TIPODEMI').AsString :=
        adoRescisao.FieldByName('TIPODEMI').AsString;

      adodemitidos.FieldByName('SALBRUTO_RES').AsFloat :=
        adoRescisao.FieldByName('SALARIO').AsFloat + adoRescisao.FieldByName
        ('VLRHORAS').AsFloat + // (vlr_hxa e vlr_hxn)
        adoRescisao.FieldByName('GRATIF').AsFloat + adoRescisao.FieldByName
        ('VLRDOMINGO').AsFloat;

      // TObjRescisao(ListaRescisao.Objects[i]).SALARIO +
      // TObjRescisao(ListaRescisao.Objects[i]).GRATIF +
      // TObjRescisao(ListaRescisao.Objects[i]).VLRHORAS +
      // TObjRescisao(ListaRescisao.Objects[i]).VLRDOMINGOS;

      adodemitidos.FieldByName('DECIMO_RES').AsFloat :=
        adoRescisao.FieldByName('TOTDECIMO').AsFloat;
      // TObjRescisao(ListaRescisao.Objects[i]).DECIMO;
      adodemitidos.FieldByName('FERIAS_RES').AsFloat :=
        adoRescisao.FieldByName('FERIAS').AsFloat + adoRescisao.FieldByName
        ('FERIASPROP').AsFloat + adoRescisao.FieldByName('FERIASTERC').AsFloat;
      // TObjRescisao(ListaRescisao.Objects[i]).FERIAS +
      // TObjRescisao(ListaRescisao.Objects[i]).FERIASPROP +
      // TObjRescisao(ListaRescisao.Objects[i]).FERIASTERC;
      adodemitidos.FieldByName('AVISO_RES').AsFloat :=
        adoRescisao.FieldByName('AVISOINDZ').AsFloat + adoRescisao.FieldByName
        ('AVISODEC').AsFloat;
      // TObjRescisao(ListaRescisao.Objects[i]).AVISOINDZ +
      // TObjRescisao(ListaRescisao.Objects[i]).AVISODEC;
      adodemitidos.FieldByName('MULTA_RES').AsFloat :=
        adoRescisao.FieldByName('MULTAFGTS').AsFloat;
      // TObjRescisao(ListaRescisao.Objects[i]).MULTAFGTS;
      adodemitidos.Post;
      adoRescisao.Next;
    end;

  adodemitidos.First;
  adoRescisao.Destroy;

end;

function TfrmRAIS.MovimentoTrab: Boolean;
var
  adopesquisa: TAdoDataSet;
  str, tcod: string;
  i: integer;
  numafast: integer;
  afast1, afast2, afast3: TStrings;
  iniafast, fimafast: Tdate;
  verdade: Boolean;
begin
  result := true;
  adopesquisa := TAdoDataSet.Create(self);

  str := 'SELECT obssefip.cod as COD_MOV,cltcad.inscpis,cltcad.numero, cltcad.nomecad nome,cltcad.admi,cltcad.demi,obssefip.num_prev,'
    + ' tabsefip.tipo, obssefip.data as data_mov,obssefip.data_sai, obssefip.tpsefip, obssefip.entsaisefi, obssefip.obs,cltcad.SALBASE '
    + 'FROM  obssefip, cltcad, tabsefip ' +
    ' WHERE  (obssefip.cod = cltcad.codcad) AND (obssefip.tpsefip = tabsefip.cod) AND '
    + ' (alltrim(dtos(admi)) <> '''') AND  ' + ' ( ADMI <= CTOD(''' +
    FormatDateTime('mm/dd/yyyy', fim) + ''') ) AND ' +
    '  ( (alltrim(dtos(CLTCAD.demi)) = '''') or (substr(dtos(CLTCAD.demi), 1, 8) BETWEEN '''
    + FormatDateTime('yyyymmdd', inicio) + ''' AND ''' +
    FormatDateTime('yyyymmdd', fim) + '''))  AND ' +
    '  ( alltrim(dtos(CLTCAD.prazo)) = '''') AND ' +
    '  (substr(dtos(obssefip.DATA), 1, 6) <= ''' + FormatDateTime('yyyymm', fim)
    + ''') ' + ' ORDER BY cod_mov, data_mov DESC,tipo ';

  adopesquisa := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adopesquisa);
  adomovimento := TAdoDataSet.Create(self);
  for i := 0 to 6 do
    begin
      adomovimento.FieldDefs.Add(adopesquisa.FieldDefs[i].Name,adopesquisa.FieldDefs[i].DataType,
                    adopesquisa.FieldDefs[i].Size);
    end;
  with adomovimento.FieldDefs.AddFieldDef do
    begin
      Name := 'DIASAFAST';
      DataType := ftInteger;
    end;

  with adomovimento.FieldDefs.AddFieldDef do
    begin
      Name := 'MOTIVOAFAST1';
      DataType := ftstring;
      Size := 2;
    end;
  with adomovimento.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIOAFAST1';
      DataType := ftstring;
      Size := 4;
    end;

  with adomovimento.FieldDefs.AddFieldDef do
    begin
      Name := 'FIMAFAST1';
      DataType := ftstring;
      Size := 4;
    end;
  with adomovimento.FieldDefs.AddFieldDef do
    begin
      Name := 'MOTIVOAFAST2';
      DataType := ftstring;
      Size := 2;
    end;
  with adomovimento.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIOAFAST2';
      DataType := ftstring;
      Size := 4;
    end;
  with adomovimento.FieldDefs.AddFieldDef do
    begin
      Name := 'FIMAFAST2';
      DataType := ftstring;
      Size := 4;
    end;
  with adomovimento.FieldDefs.AddFieldDef do
    begin
      Name := 'MOTIVOAFAST3';
      DataType := ftstring;
      Size := 2;
    end;
  with adomovimento.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIOAFAST3';
      DataType := ftstring;
      Size := 4;
    end;
  with adomovimento.FieldDefs.AddFieldDef do
    begin
      Name := 'FIMAFAST3';
      DataType := ftstring;
      Size := 4;
    end;

  with adomovimento.FieldDefs.AddFieldDef do
    begin
      Name := 'DATASAI1';
      DataType := ftDate;
    end;
  with adomovimento.FieldDefs.AddFieldDef do
    begin
      Name := 'DATASAI2';
      DataType := ftDate;
    end;
  with adomovimento.FieldDefs.AddFieldDef do
    begin
      Name := 'DATASAI3';
      DataType := ftDate;
    end;

  with adomovimento.FieldDefs.AddFieldDef do
    begin
      Name := 'SAI_RAIS';
      DataType := ftBoolean;
    end;

  with adomovimento.FieldDefs.AddFieldDef do
    begin
      Name := 'DATAAFAST_U3';
      DataType := ftDate;
    end;
  with adomovimento.FieldDefs.AddFieldDef do
    begin
      Name := 'MOTIVOAFAST_U3';
      DataType := ftstring;
      Size := 2;
    end;

  adomovimento.CreateDataSet;

  // configure o Demitidos
  with oMovimento do
    begin
      oTable := adomovimento;
      dsMovimento.DataSet := oTable;
    end;

  DBGMovimento.Visible := false;
  oMovimento.DbGrid := DBGMovimento;

  with oMovimento do
    begin
      Campos.Clear;
      for i := 0 to adomovimento.FieldDefs.Count - 1 do
        begin
          Campos.Add(''); // ('NUMERO','Numero',6,false,0)
          Campos.Total[Campos.Count - 1] := 0;
          Campos.Campo[Campos.Count - 1] := adomovimento.FieldDefs[i]
            .DisplayName;
          if uppercase(adomovimento.FieldDefs[i].DisplayName) = 'COD_MOV' then
            Campos.Cabecalho[Campos.Count - 1] := 'CODIGO'
          else
            Campos.Cabecalho[Campos.Count - 1] :=
              uppercase(adomovimento.FieldDefs[i].DisplayName);
          if adomovimento.FieldDefs[i].Size > 0 then
            Campos.Tamanho[Campos.Count - 1] := adomovimento.FieldDefs[i].Size;
          if (adomovimento.FieldDefs[i].DataType = ftBCD) then
            begin
              if uppercase(adomovimento.FieldDefs[i].DisplayName) = 'NUMERO'
              then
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

      sbTotal := sbMovimento;
    end;

  oMovimento.DbGrid.DataSource := dsMovimento;
  oMovimento.ConfigureDBGrid;
  if (oMovimento.oTable.Fields.FindField('NUMERO') <> nil) then
    with oMovimento.oTable.Fields.FindField('NUMERO') as TBCDField do
      DisplayFormat := '#,###,##0';

  // Preenche a tabela MOVIMENTO preparando para exportação..
  with adopesquisa do
    begin
      First;
      while not Eof do
        begin
          tcod := FieldByName('COD_MOV').AsString;
          numafast := 0;
          while (tcod = FieldByName('COD_MOV').AsString) and not Eof do
            begin
              if (uppercase(trim(FieldByName('TIPO').AsString)) = 'E') then
                begin
                  if (FormatDateTime('YYYYMM', FieldByName('DATA_MOV')
                    .AsDateTime) < FormatDateTime('YYYYMM', inicio)) then
                    begin
                      adopesquisa.Next;
                      while (tcod = FieldByName('COD_MOV').AsString) and
                        not Eof do
                        begin
                          adopesquisa.Next;
                        end;
                      continue;
                    end
                  else
                    begin
                      adomovimento.Filter := 'COD_MOV = ''' +
                        FieldByName('COD_MOV').AsString + '''';
                      adomovimento.Filtered := true;
                      if adomovimento.RecordCount = 0 then
                        begin
                          adomovimento.Insert;
                          for i := 0 to adopesquisa.FieldCount - 1 do
                            begin
                              if (adomovimento.FieldDefs.IndexOf
                                (adopesquisa.Fields[i].DisplayName) < 0) then
                                continue;
                              if (adopesquisa.Fields[i].FieldKind = fkdata) then
                                adomovimento.FieldByName
                                  (adopesquisa.Fields[i].DisplayName).Value :=
                                  adopesquisa.Fields[i].Value;
                            end;
                          adomovimento.Post;
                        end;
                      inc(numafast, 1);
                      // data do retorno
                      adomovimento.Edit;
                      if (FieldByName('DATA_MOV').AsDateTime > fim) then
                        adomovimento.FieldByName
                          ('FIMAFAST' + trim(inttostr(numafast))).AsString
                          := '3112'
                      else
                        adomovimento.FieldByName
                          ('FIMAFAST' + trim(inttostr(numafast))).AsString :=
                          FormatDateTime('DDMM', FieldByName('DATA_MOV')
                          .AsDateTime);
                      adomovimento.Post;
                    end;
                end;
              if (uppercase(trim(FieldByName('TIPO').AsString)) = 'S') then
                begin
                  if (FieldByName('DATA_SAI').AsDateTime <
                    strtodate('01/01/1900')) then
                    begin
                      adopesquisa.Edit;
                      adopesquisa.FieldByName('DATA_SAI').AsDateTime :=
                        adopesquisa.FieldByName('DATA_MOV').AsDateTime;
                      adopesquisa.Post;
                    end;
                  if (FormatDateTime('YYYYMM', FieldByName('DATA_SAI')
                    .AsDateTime) > FormatDateTime('YYYYMM', fim)) then
                    begin
                      adopesquisa.Next;
                      continue;
                    end;

                  adomovimento.Filter := 'COD_MOV = ''' + FieldByName('COD_MOV')
                    .AsString + '''';
                  adomovimento.Filtered := true;
                  if adomovimento.RecordCount = 0 then
                    begin
                      adomovimento.Insert;
                      for i := 0 to adopesquisa.FieldCount - 1 do
                        begin
                          if (adomovimento.FieldDefs.IndexOf(adopesquisa.Fields
                            [i].DisplayName) < 0) then
                            continue;
                          if (adopesquisa.Fields[i].FieldKind = fkdata) then
                            adomovimento.FieldByName
                              (adopesquisa.Fields[i].DisplayName).Value :=
                              adopesquisa.Fields[i].Value;
                        end;
                      adomovimento.Post;
                    end;
                  if numafast = 0 then
                    begin
                      // uma informação de saida sem entrada
                      inc(numafast, 1);
                    end;

                  if trim(adomovimento.FieldByName('INICIOAFAST' +
                    trim(inttostr(numafast))).AsString) <> '' then
                    begin

                      inc(numafast, 1);

                    end;
                  adomovimento.Edit;
                  adomovimento.FieldByName('DATASAI' + trim(inttostr(numafast)))
                    .AsDateTime := FieldByName('DATA_SAI').AsDateTime;

                  if (FieldByName('DATA_SAI').AsDateTime < inicio) then
                    adomovimento.FieldByName
                      ('INICIOAFAST' + trim(inttostr(numafast))).AsString
                      := '0101'
                  else
                    adomovimento.FieldByName
                      ('INICIOAFAST' + trim(inttostr(numafast))).AsString :=
                      FormatDateTime('DDMM', FieldByName('DATA_SAI')
                      .AsDateTime);

                  adomovimento.FieldByName
                    ('MOTIVOAFAST' + trim(inttostr(numafast))).AsString :=
                    FieldByName('TPSEFIP').AsString;
                  adomovimento.Post;

                  if trim(adomovimento.FieldByName('FIMAFAST' +
                    trim(inttostr(numafast))).AsString) = '' then
                    begin
                      // não houve retorno para este lançamento

                      adomovimento.Edit;
                      adomovimento.FieldByName
                        ('FIMAFAST' + trim(inttostr(numafast))).AsString
                        := '3112';

                      if (adomovimento.FieldByName('MOTIVOAFAST' +
                        trim(inttostr(numafast))).AsString = 'U3') and
                        (FieldByName('DATA_SAI').AsDateTime < inicio) and
                        (FieldByName('DEMI').AsDateTime >= inicio) then
                        begin
                          adomovimento.FieldByName
                            ('FIMAFAST' + trim(inttostr(numafast))).AsString :=
                            FormatDateTime('DDMM',
                            FieldByName('DEMI').AsDateTime);
                        end
                      else
                        begin
                          if (numafast > 1) then
                            begin
                              if (adomovimento.FieldByName('MOTIVOAFAST' +
                                trim(inttostr(numafast - 1))).AsString = 'U3')
                              then
                                begin
                                  adomovimento.FieldByName
                                    ('FIMAFAST' + trim(inttostr(numafast)))
                                    .AsString :=
                                    adomovimento.FieldByName
                                    ('INICIOAFAST' + trim(inttostr(numafast - 1)
                                    )).AsString;
                                end;
                            end;

                        end;
                      adomovimento.Post;
                    end;

                end;
              adopesquisa.Next;
            end;

        end;
    end;
  adomovimento.Filtered := false;
  // pelo algorit quando existe mais de 1 afast, a ordem está invertida
  // rotina para acertar a ordem
  {
    Para os afastamentos temos:

    Motivo SEFIP RAIS

    Auxilio Doença P1 10
    Acidente de Trabalho O1 40
    Licença Maternidade Q1 50
    Aposentadoria por Invalidez U3 40

    Observações:

    1) Para a RAIS acidente pode ser codificado como 10 ou 20 (este último em caso de acidente de trajeto, que o SEFIP não faz destinção, nosso sistema também não).

    2) Em nosso caso os códigos U3 sempre vêm depois do término de um P1 (Auxilio doença convertido para APOSENTADORIA por invalidez) distinguidos pelo SEFIP. Como as nossas aposentadorias por invalidez foram todas provenientes de auxilio doença comum não seria necessário para a RAIS fazer a distinção. Bastaria somar os dois afastamentos num só e com código 40.


    ///
    Aqueles trabalhadores com código de afastamento U3 anteriores a 2013 não devem fazer parte da RAIS.


    III – empregado afastado por motivo de aposentadoria por invalidez (códigos 73, 74 e
    76), em ano-base anterior, não deve ser informado na RAIS dos anos-base
    posteriores ao do afastamento.

    Sendo assim WILSON MARTINS DE SOUZA fica fora da relação de 2013 já que está afastado por U3 desde 17/08/2009.
    Já ARLINDO CIRQUEIRA DE SOUZA, JILDO DE SOUZA SANTOS e ZENIVALDO SANTOS DA SILVA
    ainda serão informados visto que suas aposentadorias tiveram início em 2013.
    Para eles, na RAIS, informaremos a data de inicio da APOSENTADORIA como
    se fosse uma data de desligamento com código 76.
    "76. Aposentadoria por invalidez, exceto a decorrente de doença profissional ou acidente do trabalho."

  }
  adomovimento.First;
  afast1 := TStringList.Create;
  afast2 := TStringList.Create;
  afast3 := TStringList.Create;
  while not adomovimento.Eof do
    begin
      afast1.Clear;
      afast2.Clear;
      afast3.Clear;
      // casos de afastamento por motivo de aposentadoria por invalidez

      if (adomovimento.FieldByName('MOTIVOAFAST1').AsString = 'U3') or
        (adomovimento.FieldByName('MOTIVOAFAST2').AsString = 'U3') or
        (adomovimento.FieldByName('MOTIVOAFAST3').AsString = 'U3') then
        begin
          if ((adomovimento.FieldByName('MOTIVOAFAST1').AsString = 'U3') and
            (adomovimento.FieldByName('DATASAI1').AsDateTime < inicio)) or
            ((adomovimento.FieldByName('MOTIVOAFAST2').AsString = 'U3') and
            (adomovimento.FieldByName('DATASAI2').AsDateTime < inicio)) or
            ((adomovimento.FieldByName('MOTIVOAFAST3').AsString = 'U3') and
            (adomovimento.FieldByName('DATASAI3').AsDateTime < inicio)) then
            begin
              adomovimento.Edit;
              adomovimento.FieldByName('SAI_RAIS').asboolean := true;
              adomovimento.Post;
              if adomovimento.FieldByName('DEMI').AsDateTime < inicio then
                begin
                  adomovimento.Next;
                  continue;
                end;
            end;
        end;

      //
      adomovimento.Edit;
      adomovimento.FieldByName('DIASAFAST').AsInteger := 0;
      adomovimento.Post;
      afast1.Add(adomovimento.FieldByName('INICIOAFAST1').AsString);
      afast1.Add(adomovimento.FieldByName('FIMAFAST1').AsString);
      afast1.Add(adomovimento.FieldByName('MOTIVOAFAST1').AsString);
      if trim(adomovimento.FieldByName('INICIOAFAST3').AsString) <> '' then
        begin
          afast3.Add(adomovimento.FieldByName('INICIOAFAST3').AsString);
          afast3.Add(adomovimento.FieldByName('FIMAFAST3').AsString);
          afast3.Add(adomovimento.FieldByName('MOTIVOAFAST3').AsString);
        end;
      if trim(adomovimento.FieldByName('INICIOAFAST2').AsString) <> '' then
        begin
          afast2.Add(adomovimento.FieldByName('INICIOAFAST2').AsString);
          afast2.Add(adomovimento.FieldByName('FIMAFAST2').AsString);
          afast2.Add(adomovimento.FieldByName('MOTIVOAFAST2').AsString);
        end;

      if (afast3.Count > 0) then
        begin
          adomovimento.Edit;
          adomovimento.FieldByName('INICIOAFAST1').AsString := afast3[0];
          adomovimento.FieldByName('FIMAFAST1').AsString := afast3[1];
          adomovimento.FieldByName('MOTIVOAFAST1').AsString := afast3[2];
          iniafast := strtodate(copy(afast3[0], 1, 2) + '/' + copy(afast3[0], 3,
            2) + '/' + FormatDateTime('YYYY', fim));
          fimafast := strtodate(copy(afast3[1], 1, 2) + '/' + copy(afast3[1], 3,
            2) + '/' + FormatDateTime('YYYY', fim));

          if (afast3[2] <> 'U3') then
            begin

              adomovimento.FieldByName('DIASAFAST').AsInteger :=
                adomovimento.FieldByName('DIASAFAST').AsInteger +
                DaysBetween(fimafast, iniafast) + 1;
            end;

          adomovimento.Post;

          adomovimento.Edit;
          adomovimento.FieldByName('INICIOAFAST2').AsString := afast2[0];
          adomovimento.FieldByName('FIMAFAST2').AsString := afast2[1];
          adomovimento.FieldByName('MOTIVOAFAST2').AsString := afast2[2];
          iniafast := strtodate(copy(afast2[0], 1, 2) + '/' + copy(afast2[0], 3,
            2) + '/' + FormatDateTime('YYYY', fim));
          fimafast := strtodate(copy(afast2[1], 1, 2) + '/' + copy(afast2[1], 3,
            2) + '/' + FormatDateTime('YYYY', fim));

          if (afast2[2] <> 'U3') then
            begin
              adomovimento.FieldByName('DIASAFAST').AsInteger :=
                adomovimento.FieldByName('DIASAFAST').AsInteger +
                DaysBetween(fimafast, iniafast) + 1;
            end;
          adomovimento.Post;

          adomovimento.Edit;
          adomovimento.FieldByName('INICIOAFAST3').AsString := afast1[0];
          adomovimento.FieldByName('FIMAFAST3').AsString := afast1[1];
          adomovimento.FieldByName('MOTIVOAFAST3').AsString := afast1[2];
          iniafast := strtodate(copy(afast1[0], 1, 2) + '/' + copy(afast1[0], 3,
            2) + '/' + FormatDateTime('YYYY', fim));
          fimafast := strtodate(copy(afast1[1], 1, 2) + '/' + copy(afast1[1], 3,
            2) + '/' + FormatDateTime('YYYY', fim));
          if (afast1[2] <> 'U3') then
            begin
              adomovimento.FieldByName('DIASAFAST').AsInteger :=
                adomovimento.FieldByName('DIASAFAST').AsInteger +
                DaysBetween(fimafast, iniafast) + 1;
            end;
          adomovimento.Post;

        end
      else if (afast2.Count > 0) then
        begin
          adomovimento.Edit;
          adomovimento.FieldByName('INICIOAFAST1').AsString := afast2[0];
          adomovimento.FieldByName('FIMAFAST1').AsString := afast2[1];
          adomovimento.FieldByName('MOTIVOAFAST1').AsString := afast2[2];
          iniafast := strtodate(copy(afast2[0], 1, 2) + '/' + copy(afast2[0], 3,
            2) + '/' + FormatDateTime('YYYY', fim));
          fimafast := strtodate(copy(afast2[1], 1, 2) + '/' + copy(afast2[1], 3,
            2) + '/' + FormatDateTime('YYYY', fim));

          if (afast2[2] <> 'U3') then
            begin
              adomovimento.FieldByName('DIASAFAST').AsInteger :=
                adomovimento.FieldByName('DIASAFAST').AsInteger +
                DaysBetween(fimafast, iniafast) + 1;
            end;
          adomovimento.Post;

          adomovimento.Edit;
          adomovimento.FieldByName('INICIOAFAST2').AsString := afast1[0];
          adomovimento.FieldByName('FIMAFAST2').AsString := afast1[1];
          adomovimento.FieldByName('MOTIVOAFAST2').AsString := afast1[2];
          iniafast := strtodate(copy(afast1[0], 1, 2) + '/' + copy(afast1[0], 3,
            2) + '/' + FormatDateTime('YYYY', fim));
          fimafast := strtodate(copy(afast1[1], 1, 2) + '/' + copy(afast1[1], 3,
            2) + '/' + FormatDateTime('YYYY', fim));

          if (afast1[2] <> 'U3') then
            begin
              adomovimento.FieldByName('DIASAFAST').AsInteger :=
                adomovimento.FieldByName('DIASAFAST').AsInteger +
                DaysBetween(fimafast, iniafast) + 1;
            end;
          adomovimento.Post;
        end
      else
        begin
          adomovimento.Edit;
          iniafast := strtodate(copy(afast1[0], 1, 2) + '/' + copy(afast1[0], 3,
            2) + '/' + FormatDateTime('YYYY', fim));
          fimafast := strtodate(copy(afast1[1], 1, 2) + '/' + copy(afast1[1], 3,
            2) + '/' + FormatDateTime('YYYY', fim));
          if (afast1[2] <> 'U3') then
            begin

              adomovimento.FieldByName('DIASAFAST').AsInteger :=
                adomovimento.FieldByName('DIASAFAST').AsInteger +
                DaysBetween(fimafast, iniafast) + 1;
            end;
          adomovimento.Post;

        end;

      adomovimento.Edit;
      // verifica se a um P1, segue um U3 e junta os dois

      { for numafast := 1 to 3 do
        begin
        if (adomovimento.Fieldbyname('MOTIVOAFAST' + trim(inttostr(numafast))).asString = 'P1') then
        begin
        if numafast < 3 then
        if (adomovimento.Fieldbyname('MOTIVOAFAST' + trim(inttostr(numafast+1))).asString = 'U3') then
        begin
        adomovimento.Fieldbyname('MOTIVOAFAST' + trim(inttostr(numafast))).asString := 'U3';
        adomovimento.Fieldbyname('FIMAFAST' + trim(inttostr(numafast))).asString :=
        adomovimento.Fieldbyname('FIMAFAST' + trim(inttostr(numafast+1))).asString;
        adomovimento.Fieldbyname('FIMAFAST' + trim(inttostr(numafast+1))).asString := '';
        adomovimento.Fieldbyname('INICIOAFAST' + trim(inttostr(numafast+1))).asString := '';
        adomovimento.Fieldbyname('MOTIVOAFAST' + trim(inttostr(numafast+1))).asString := '';
        end;
        end;
        end; }

      for numafast := 1 to 3 do
        begin
          if (trim(adomovimento.FieldByName('MOTIVOAFAST' +
            trim(inttostr(numafast))).AsString) = 'U3') then
            begin
              if (adomovimento.FieldByName('SAI_RAIS').asboolean = false) then
                begin
                  if numafast > 1 then
                    begin
                      if (adomovimento.FieldByName('MOTIVOAFAST' +
                        trim(inttostr(numafast - 1))).AsString = 'P1') then
                        adomovimento.FieldByName('MOTIVOAFAST_U3')
                          .AsString := '76'
                      else if (adomovimento.FieldByName('MOTIVOAFAST' +
                        trim(inttostr(numafast - 1))).AsString = 'O1') then
                        adomovimento.FieldByName('MOTIVOAFAST_U3')
                          .AsString := '73';
                       // retorno de P1/O1 tem que ser igual a data da aposentadoria
                      adomovimento.FieldByName('FIMAFAST' +
                        trim(inttostr(numafast - 1))).AsString :=
                           adomovimento.FieldByName('INICIOAFAST'+
                           trim(inttostr(numafast))).AsString;


                    end;
                  adomovimento.FieldByName('DATAAFAST_U3').AsDateTime :=
                    strtodate(copy(adomovimento.FieldByName('INICIOAFAST' +
                    trim(inttostr(numafast))).AsString, 1, 2) + '/' +
                    copy(adomovimento.FieldByName('INICIOAFAST' +
                    trim(inttostr(numafast))).AsString, 3, 2) + '/' +
                    FormatDateTime('YYYY', fim));

                  adomovimento.FieldByName
                    ('MOTIVOAFAST' + trim(inttostr(numafast))).AsString := '';
                  adomovimento.FieldByName
                    ('INICIOAFAST' + trim(inttostr(numafast))).AsString := '';
                  adomovimento.FieldByName('FIMAFAST' + trim(inttostr(numafast))
                    ).AsString := '';
                end
              else
                begin // caso quando o U3 vem do ano anterior e é demitido no ano atual

                  adomovimento.FieldByName
                    ('MOTIVOAFAST' + trim(inttostr(numafast))).AsString := '40';
                  iniafast :=
                    strtodate(copy(adomovimento.FieldByName('INICIOAFAST' +
                    trim(inttostr(numafast))).AsString, 1, 2) + '/' +
                    copy(adomovimento.FieldByName('INICIOAFAST' +
                    trim(inttostr(numafast))).AsString, 3, 2) + '/' +
                    FormatDateTime('YYYY', fim));
                  fimafast :=
                    strtodate(copy(adomovimento.FieldByName('FIMAFAST' +
                    trim(inttostr(numafast))).AsString, 1, 2) + '/' +
                    copy(adomovimento.FieldByName('FIMAFAST' +
                    trim(inttostr(numafast))).AsString, 3, 2) + '/' +
                    FormatDateTime('YYYY', fim));
                  adomovimento.FieldByName('DIASAFAST').AsInteger :=
                    adomovimento.FieldByName('DIASAFAST').AsInteger +
                    DaysBetween(fimafast, iniafast) + 1;

                end;

            end;
        end;

      for numafast := 1 to 3 do
        begin
          if (trim(adomovimento.FieldByName('MOTIVOAFAST' +
            trim(inttostr(numafast))).AsString) <> '') then
            begin
              // Auxilio Doença P1 40
              // Acidente de Trabalho O1 10
              // Licença Maternidade Q1 50
              // Aposentadoria por Invalidez U3 40
              if (adomovimento.FieldByName('MOTIVOAFAST' +
                trim(inttostr(numafast))).AsString = 'P1') then
                begin
                  adomovimento.FieldByName
                    ('MOTIVOAFAST' + trim(inttostr(numafast))).AsString := '40';
                end;
              if (adomovimento.FieldByName('MOTIVOAFAST' +
                trim(inttostr(numafast))).AsString = 'O1') then
                begin
                  adomovimento.FieldByName
                    ('MOTIVOAFAST' + trim(inttostr(numafast))).AsString := '10';
                end;
              if (adomovimento.FieldByName('MOTIVOAFAST' +
                trim(inttostr(numafast))).AsString = 'Q1') then
                begin
                  adomovimento.FieldByName
                    ('MOTIVOAFAST' + trim(inttostr(numafast))).AsString := '50';
                end;
              { if (adomovimento.FieldByName('MOTIVOAFAST' +
                trim(inttostr(numafast))).AsString = 'U3') then
                begin
                // verificar afastamento anterior no ano

                end; }

            end;

        end;

      //

      adomovimento.Next;

    end;

end;

function TfrmRAIS.ListaRegistros(tarquivo: string; tamlinha: integer): TStrings;
var
  FileStream: TFileStream;
  Buffer: System.RawByteString;
  lidos: int64;
  streamleitura: TStringStream;
begin
  // caracteres de fim de linha implicito:  #$D #$A
  FileStream := TFileStream.Create(tarquivo, fmOpenRead);
  // OpenTextFileDialog1
  SetLength(Buffer, FileStream.Size + 1);
  try
    lidos := FileStream.Read(Pchar(Buffer)^, FileStream.Size);
    streamleitura := TStringStream.Create(Buffer);
    streamleitura.Seek(0, soFromBeginning);
    result := TStringList.Create;
    while lidos > 0 do
      begin
        result.Add(copy(streamleitura.ReadString(tamlinha + 2), 1, tamlinha));
        lidos := lidos - tamlinha + 2;
      end;
  finally
  end;
  streamleitura.Free;
  FileStream.Destroy;
end;

function TfrmRAIS.WriteLista(Lista: TStrings; tarquivo: string): Boolean;
var
  FileStream: TFileStream;
  Buffer: System.RawByteString;
  escritos: int64;
  i: integer;
begin

  result := true;
  // caracteres de fim de linha implicito:  #$D #$A
  FileStream := TFileStream.Create(tarquivo, fmCreate);
  // or fmOpenWrite); //OpenTextFileDialog1

  {
    fs: TFileStream;
    const
    s: string = 'Hello';
    begin
    fs := TFileStream.Create('temp.txt', fmCreate or fmOpenWrite);
    fs.Write(s, Length(s));// this will give you garbage
    fs.Write(PChar(s)^, Length(s));// this is the correct way
    end;
  }
  try

    for i := 0 to Lista.Count - 1 do
      begin
        Buffer := Lista[i];
        escritos := FileStream.Write(Pchar(Buffer)^, length(Lista[i]));
        if (escritos <> length(Lista[i])) then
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





end.
