unit fExportaSEFIP;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, WordXP, Vcl.OleServer, ExcelXP,
  Vcl.ComCtrls, Vcl.StdCtrls, NumEdit, Vcl.Mask, Vcl.ExtCtrls, Vcl.Buttons,
  Vcl.Grids, Vcl.DBGrids, Vcl.DBCtrls, Data.DB, Vcl.Menus,
  //dbfuncoes,
  ntableAdo,  funcoes_check,
  ADODB, funcoes_server, DBXJSON, funcoes_uti, funcoes_conversao, Vcl.ExtDlgs,
  funcoes_trab_cliente, System.DateUtils,eventos_finan;

type
  TFrmSEFIP = class(TForm)
    WordApplication1: TWordApplication;
    dsCad: TDataSource;
    PnGrid: TPanel;
    Periodo2: TDateTimePicker;
    PageControl1: TPageControl;
    tabMestre: TTabSheet;
    DBGMestre: TDBGrid;
    TabDetalhe: TTabSheet;
    DBGDetalhe: TDBGrid;
    TSCCorrente: TTabSheet;
    DBCCorrente: TDBGrid;
    DsDados: TDataSource;
    Panel1: TPanel;
    spDadosSEFIP: TSpeedButton;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    sbImprime: TSpeedButton;
    dtData1: TDateTimePicker;
    RgOrdem: TRadioGroup;
    sbmestre: TStatusBar;
    OpenTextFileDialog1: TOpenTextFileDialog;
    Memo1: TMemo;
    Memo10: TMemo;
    SpeedButton1: TSpeedButton;
    SaveTextFileDialog1: TSaveTextFileDialog;
    dsDemitidos: TDataSource;
    tsdemitidos: TTabSheet;
    ScrollBox1: TScrollBox;
    sbDemitidos: TStatusBar;
    DBDemitidos: TDBGrid;
    tsmovimento: TTabSheet;
    dsMovimento: TDataSource;
    ScrollBox2: TScrollBox;
    sbMovimento: TStatusBar;
    DBGMovimento: TDBGrid;
    sbDiretoria: TSpeedButton;
    rbCompetencia13: TRadioGroup;
    procedure sbConsultaClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure PageControl1Change(Sender: TObject);
    procedure spDadosSEFIPClick(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure sbDiretoriaClick(Sender: TObject);
    procedure dtData1Change(Sender: TObject);
    private
      { Private declarations }
      oPesquisa: TPesquisa;
      oMestre, oDemitidos, oMovimento: TADOFiltroEspecial;
      Linhas, LinhasWrite: TStrings; // LinhasDiretoria,
      adoTempo, adodemitidos, adomovimento, adodiretoria: TAdoDataSet;

      oAtualFolha: TAtualizaFolha_Cliente;
      function ListaRegistros(tarquivo: string; tamlinha: integer): TStrings;
      function WriteLista(Lista: TStrings; tarquivo: string): Boolean;
      function TRansfDemitidos: Boolean;
      function MovimentoTrab: Boolean;
      function PesquiseFerias: TAdoDataSet;
      function PesquiseDecimo: TAdoDataSet;
      function PesquiseDecimoCompetencia13: TAdoDataSet;
      function ContribuicaoPrevidencia(adomovimento: TAdoDataSet): double;

      function ExportaCompetencia13(): Boolean;

      // Procedure TRansfDemitidos;
    public
      { Public declarations }
  end;

const
  tamlin = 360;

var
  FrmSEFIP: TFrmSEFIP;

implementation

uses u_dmadofinan;
{$R *.dfm}

procedure TFrmSEFIP.dtData1Change(Sender: TObject);
begin
  if FormatDateTime('mm', (Sender as TDateTimePicker).Date) = '12' then
    rbCompetencia13.Visible := true
  else
    rbCompetencia13.Visible := false;
end;

procedure TFrmSEFIP.FormCreate(Sender: TObject);
begin

  oAtualFolha := TAtualizaFolha_Cliente.Create(self);
  oAtualFolha.diretoriobase := dmadofinan.PATH_BASICO;
  oAtualFolha.Gera_Arquivo();
  oAtualFolha.Enche_TabCodigo;

  adoTempo := TAdoDataSet.Create(self);
  adomovimento := TAdoDataSet.Create(self);
  adodemitidos := TAdoDataSet.Create(self);
  adodiretoria := TAdoDataSet.Create(self);

  LinhasWrite := TStringList.Create;
  Linhas := TStringList.Create;

  oMestre := TADOFiltroEspecial.Create(self);
  oDemitidos := TADOFiltroEspecial.Create(self);
  oMovimento := TADOFiltroEspecial.Create(self);

  dtData1.Date := UltimodiaMes(Date); // EncodeDate(Ano,Mes,Dia);

  oPesquisa := TPesquisa.Create(self);
  // oPesquisa.Parent := PnPesquisa;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;
  oPesquisa.Top := 0;
  oPesquisa.Align := alclient;
  sbImprime.enabled := false;

end;

procedure TFrmSEFIP.FormDestroy(Sender: TObject);
begin
  adoTempo.Destroy;
  adomovimento.Destroy;
  adodemitidos.Destroy;
  adodiretoria.Destroy;
  oMestre.Destroy;
  oDemitidos.Destroy;
  oMovimento.Destroy;
  oPesquisa.Destroy;

end;

procedure TFrmSEFIP.PageControl1Change(Sender: TObject);
begin
  if (Sender as TPageControl).ActivePageIndex = 0 then
    begin
      DBGDetalhe.enabled := false;
      DBGMestre.enabled := true;
      DBCCorrente.enabled := false;
      DBDemitidos.enabled := false;
      DBGMovimento.enabled := false;
    end
  else if (Sender as TPageControl).ActivePageIndex = 1 then
    begin
      DBGMestre.enabled := false;
      DBGDetalhe.enabled := true;
      DBCCorrente.enabled := false;
      DBDemitidos.enabled := false;
      DBGMovimento.enabled := false;
    end
  else if (Sender as TPageControl).ActivePageIndex = 2 then
    begin
      DBGMestre.enabled := false;
      DBGDetalhe.enabled := false;
      DBCCorrente.enabled := true;
      DBDemitidos.enabled := false;
      DBGMovimento.enabled := false;
    end
  else if (Sender as TPageControl).ActivePageIndex = 3 then
    begin
      DBGMestre.enabled := false;
      DBGDetalhe.enabled := false;
      DBCCorrente.enabled := false;
      DBDemitidos.enabled := true;
      DBGMovimento.enabled := false;
    end
  else if (Sender as TPageControl).ActivePageIndex = 4 then
    begin
      DBGMestre.enabled := false;
      DBGDetalhe.enabled := false;
      DBCCorrente.enabled := false;
      DBDemitidos.enabled := false;
      DBGMovimento.enabled := true;
    end;

end;

function TFrmSEFIP.PesquiseDecimo: TAdoDataSet;
var
  pesqadocltdecimo: TAdoDataSet;
  strdecimo: string;
begin
  strdecimo := 'SELECT  data, tipo, tipo2, cod, centro, aquis_ini, aquis_fim, '
    + 'salbase, media, (vlr - adiant) as vlrDecimo, inss, vlrbase, educ, terc, fgts ' +
    ' FROM            cltdecim ' +
    '  WHERE        (substr(dtos(data), 1, 6) = ''' + FormatDateTime('yyyymm',
    dtData1.Date) + ''') ';

  pesqadocltdecimo := TAdoDataSet.Create(self);
  pesqadocltdecimo := DevolveQuery(strdecimo, dmadofinan.PATH_TRABALHO, '',
    pesqadocltdecimo);
  result := pesqadocltdecimo;
end;

function TFrmSEFIP.PesquiseDecimoCompetencia13: TAdoDataSet;
var
  pesqadocltdecimo: TAdoDataSet;
  strdecimo: string;
begin
  strdecimo := 'SELECT   cod, ' + 'SUM(vlr) as vlrDecComp ' +
    ' FROM            cltdecim,cltcad ' +
    '  WHERE   (cltdecim.cod = cltcad.codcad) and ' +
    '  ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 6) >= '''
    + FormatDateTime('yyyymm', dtData1.Date) + ''')) AND ' +
    ' (alltrim(tipo) = '''') and     (substr(dtos(data), 1, 4) = ''' +
    FormatDateTime('yyyy', dtData1.Date) + ''') GROUP BY COD  ';

  pesqadocltdecimo := TAdoDataSet.Create(self);
  pesqadocltdecimo := DevolveQuery(strdecimo, dmadofinan.PATH_TRABALHO, '',
    pesqadocltdecimo);
  result := pesqadocltdecimo;
end;

function TFrmSEFIP.PesquiseFerias: TAdoDataSet;
var
  i: integer;
  fator, tvlrferias, fator2, tvlrferias2, sobra: double;
  pesqadocltferias: TAdoDataSet;
  strferias: string;
  diasnomes, diastotal: integer;
begin
  strferias := 'SELECT  cod,gozo_ini,gozo_fim,  (vlr +tercvlr) as VlrFerias ' +
    ' FROM            ferias ' +
    '  WHERE        (substr(dtos(gozo_ini), 1, 6) = ''' +
    FormatDateTime('yyyymm', dtData1.Date) +
    ''') or    (substr(dtos(gozo_fim), 1, 6) = ''' + FormatDateTime('yyyymm',
    dtData1.Date) + ''') ';

  pesqadocltferias := TAdoDataSet.Create(self);
  pesqadocltferias := DevolveQuery(strferias, dmadofinan.PATH_TRABALHO, '',
    pesqadocltferias);
  pesqadocltferias.First;
  with pesqadocltferias do
    while not pesqadocltferias.eof do
      begin
        if (FormatDateTime('yyyymm', FieldbyName('GOZO_INI').AsDateTime)
          = FormatDateTime('yyyymm', dtData1.Date)) and
          (FormatDateTime('yyyymm', FieldbyName('GOZO_FIM').AsDateTime)
          = FormatDateTime('yyyymm', dtData1.Date)) then
          begin
            next;
            continue; // o valor das ferias não precisa ser mexido

          end
        else
          begin
            if (FormatDateTime('yyyymm', FieldbyName('GOZO_INI').AsDateTime)
              = FormatDateTime('yyyymm', dtData1.Date)) then
              diasnomes := DaysBetWeen(dtData1.Date, FieldbyName('GOZO_INI')
                .AsDateTime) + 1
            else
              diasnomes := DaysBetWeen(FieldbyName('GOZO_FIM').AsDateTime,
                primeirodiames(dtData1.Date)) + 1;

            diastotal := DaysBetWeen(FieldbyName('GOZO_FIM').AsDateTime,
              FieldbyName('GOZO_INI').AsDateTime) + 1;
            fator := diasnomes / diastotal;

            fator2 := (diastotal - diasnomes) / diastotal;

            tvlrferias := ptround(fator * FieldbyName('VlrFerias').AsFloat, 2);
            tvlrferias2 := ptround(fator2 * FieldbyName('VlrFerias')
              .AsFloat, 2);
            sobra := FieldbyName('VlrFerias').AsFloat -
              (tvlrferias + tvlrferias2);
            if (sobra <> 0.0) then
              begin
                if (fator > fator2) then
                  begin
                    tvlrferias := tvlrferias + sobra;
                    sobra := 0;
                  end;
                if (fator = fator2) then
                  begin
                    if (FormatDateTime('yyyymm', FieldbyName('GOZO_INI')
                      .AsDateTime) = FormatDateTime('yyyymm', dtData1.Date))
                    then
                      tvlrferias := tvlrferias + sobra;
                    sobra := 0;
                  end;
              end;
            try
              edit;
              FieldbyName('VlrFerias').Value := tvlrferias;
              Post;
            except
              ShowMessage('Erro Linha 276');
            end;

          end;
        next;
      end;
  pesqadocltferias.First;
  result := pesqadocltferias;
end;




procedure TFrmSEFIP.sbConsultaClick(Sender: TObject);
var
  i, j, ind, z: integer;
  fim: TdateTime;
  adocltfolha: TAdoDataSet;
  strgroup, sqlstring, datastring, str, strreaj, strferias, strcltcad: string;
  adocltferias, adocltDecimo, adocltdecComp13: TAdoDataSet;
  fator, tsalbase: double;
  adocltcad: TAdoDataSet;
  oldcursor: smallint;
  numero_fields: integer;
begin

  oAtualFolha.salmin := oAtualFolha.Valor_SalMin(dtData1.Date);
  oAtualFolha.FGTS := oAtualFolha.Valor_TaxaFgts(dtData1.Date);

  // Criar uma tabela temporária...
  if (Linhas.Count < 1) then
    begin
      ShowMessage('Diretoria e Outros Não Serao Listados');
    end;

  oldcursor := screen.Cursor;
  screen.Cursor := crHourGlass;
  try
    adoTempo := TAdoDataSet.Create(self);
    adocltfolha := TAdoDataSet.Create(self);
    adocltcad := TAdoDataSet.Create(self);
    adodiretoria := TAdoDataSet.Create(self);

    fim := dtData1.DateTime;
    str := 'SELECT   CLTFOLHA.trab codigo , ' +
      ' SUM(CLTFOLHA.salario) + SUM(CLTFOLHA.gratif) + ' +
      'SUM(CLTFOLHA.vlr_hxa) + SUM(CLTFOLHA.vlr_hxn) + SUM(CLTFOLHA.vlr_hxs) ' +
      ' AS salariobruto  ' + ' FROM NOVACLTFOLHA as CLTFOLHA, CLTCAD ' +
      ' WHERE        CLTFOLHA.trab = CLTCAD.codcad AND (substr(dtos(CLTFOLHA.data), 1, 6) = '''
      + FormatDateTime('yyyymm', fim) + ''')';

    str := str +
      ' AND ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 6) >= '''
      + FormatDateTime('yyyymm', fim) + '''))';

    strgroup := ' GROUP BY  CLTFOLHA.trab '; // inscpis,NUMERO,CODIGO, Fazenda,NOME';
    sqlstring := ' AND (TIPO = ''D'') ';

    datastring := oPesquisa.Criterio['Geral'].dump;
    if (datastring <> '') then
      sqlstring := sqlstring + ' AND ' + datastring;
    str := str + sqlstring + strgroup;

    adocltfolha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adocltfolha);

    adocltferias := PesquiseFerias;
    adocltDecimo := PesquiseDecimo;

    strcltcad :=
      'SELECT inscpis ,numero,  substr(GLECAD,1,2) as FAZENDA, nomecad as NOME,codcad, setor,'+
      ' sexo, nasc, cod_admi, carttrab, serie, cartident, admi, demi,  opcao,  cta_fgts, ult_atual,'+
      ' cbo, categoria,'
      + '  dtafgts, mensalista, cpf, ' + //numero,' + estava duplicado ???
      'estcivil, cor, ncidade, nuf,  end_rua, end_cid, end_uf, end_cep ,' +
      '  banco1, conta1, agencia1, bcoagcc, banco_ok' + ' FROM   CLTCAD WHERE '
      + '  ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 6) >= '''
      + FormatDateTime('yyyymm', fim) + ''')) AND ' +
      '  ( (substr(dtos(CLTCAD.prazo), 1, 6) = '''') or (substr(dtos(CLTCAD.prazo), 1, 6) >= '''
      + FormatDateTime('yyyymm', fim) + ''')) ';

    adocltcad := TAdoDataSet.Create(self);
    adocltcad := DevolveQuery(strcltcad, dmadofinan.PATH_TRABALHO, '',
      adocltcad);

    adoTempo.Recordset := nil;
    adodiretoria.Recordset := nil;
    // crie os campos a partir das queries
    // os quatros primeiros pegue do cltcad (identificadores)
    // =>  inscpis ,numero,  substr(GLECAD,1,2) as FAZENDA, nomecad as NOME
    for i := 0 to 3 do
      begin
        if (adoTempo.FieldDefs.IndexOf(adocltcad.Fields[i].DisplayName) > -1)
        then
          continue;
        adoTempo.FieldDefs.Add(
            adocltcad.FieldDefs[i].Name,
            adocltcad.FieldDefs[i].DataType,
            adocltcad.FieldDefs[i].Size);

      end;

    for i := 0 to adocltfolha.FieldDefs.Count - 1 do
      begin
          adoTempo.FieldDefs.Add(
            adocltfolha.FieldDefs[i].Name,
            adocltfolha.FieldDefs[i].DataType,
            adocltfolha.FieldDefs[i].Size);


      end;
    // ferias

    with adoTempo.FieldDefs.AddFieldDef do
      begin
        Name := 'VlrFerias'; // adocltferias.FieldDefs[i].Name;
        DataType := ftBCD; // adocltferias.FieldDefs[i].DataType;
      end;
    with adoTempo.FieldDefs.AddFieldDef do
      begin
        Name := 'VlrDecimo'; // ;
        DataType := ftBCD; // ;
      end;
    with adoTempo.FieldDefs.AddFieldDef do
      begin
        Name := 'vlrDecComp'; // ;
        DataType := ftBCD; // ;
      end;

    // cltcad
    for i := 0 to adocltcad.FieldDefs.Count - 1 do
      begin
        if (adoTempo.FieldDefs.IndexOf(adocltcad.Fields[i].DisplayName) > -1)
        then
          continue;
        if (uppercase(adocltcad.FieldDefs[i].Name) <> 'CODCAD') then
             adoTempo.FieldDefs.Add(adocltcad.FieldDefs[i].Name,
            adocltcad.FieldDefs[i].DataType,
            adocltcad.FieldDefs[i].Size);


      end;
    // demitidos

    TRansfDemitidos;
    for i := 0 to adodemitidos.FieldDefs.Count - 1 do
      begin
        if (adoTempo.FieldDefs.IndexOf(adodemitidos.Fields[i].DisplayName) > -1)
        then
          continue;
        if (uppercase(adodemitidos.FieldDefs[i].Name) <> 'COD_RES') then
            adoTempo.FieldDefs.Add(adodemitidos.FieldDefs[i].Name,
            adodemitidos.FieldDefs[i].DataType,
            adodemitidos.FieldDefs[i].Size);


      end;

    // crie o dataset
    adoTempo.CreateDataSet;

    // construa o adodiretoria como espelho do adotempo
    for i := 0 to adoTempo.FieldDefs.Count - 1 do
      begin
        adoDiretoria.FieldDefs.Add(adotempo.FieldDefs[i].Name,
            adotempo.FieldDefs[i].DataType,
            adotempo.FieldDefs[i].Size);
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

    numero_fields := 7;
    if rbCompetencia13.ItemIndex = 1 then
      INC(numero_fields, 1);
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

    MovimentoTrab;

    // preencha os dados
    // com cltfolha

    if (rbCompetencia13.ItemIndex <> 1) then
      begin

        while not adocltfolha.eof do
          begin
            try
              adoTempo.Insert;
              for i := 0 to adocltfolha.FieldCount - 1 do
                begin
                  if (adocltfolha.Fields[i].FieldKind = fkdata) then
                    adoTempo.FieldbyName(adocltfolha.Fields[i].DisplayName)
                      .Value := adocltfolha.Fields[i].Value;
                end;
              adoTempo.Post;
            except
              ShowMessage('Erro Linha 9280 frelcltprod');
            end;
            adocltfolha.next;
          end;

        adodemitidos.First;
        while not adodemitidos.eof do
          begin
            try
              adoTempo.filter := 'CODIGO = ''' + adodemitidos.FieldbyName
                ('COD_RES').asString + '''';
              adoTempo.filtered := true;
              if adoTempo.RecordCount > 0 then
                begin
                  adoTempo.edit;
                  for i := 4 to adodemitidos.FieldCount - 1 do
                    begin
                      if (adoTempo.FieldDefs.IndexOf(adodemitidos.Fields[i]
                        .DisplayName) < 0) then
                        continue;
                      if (adodemitidos.Fields[i].FieldKind = fkdata) then
                        adoTempo.FieldbyName(adodemitidos.Fields[i].DisplayName)
                          .Value := adodemitidos.Fields[i].Value;
                    end;
                  adoTempo.Post;
                end;
              adodemitidos.next;
            except
              ShowMessage('Erro Linha 9280 frelcltprod');
            end;

          end;

        // com ferias.... ponha os valores de ferias
        while not adocltferias.eof do
          begin
            try
              adoTempo.filter := 'CODIGO = ''' + adocltferias.FieldbyName('COD')
                .asString + '''';
              adoTempo.filtered := true;
              if adoTempo.RecordCount > 0 then
                begin
                  adoTempo.edit;

                  for i := 0 to adocltferias.FieldCount - 1 do
                    begin
                      if (adoTempo.FieldDefs.IndexOf(adocltferias.Fields[i]
                        .DisplayName) < 0) then
                        continue;
                      if (adocltferias.Fields[i].FieldKind = fkdata) then
                        adoTempo.FieldbyName(adocltferias.Fields[i].DisplayName)
                          .Value := adocltferias.Fields[i].Value;
                    end;
                  adoTempo.Post;
                end;
            except
              ShowMessage('Erro Linha 9280 frelcltprod');
            end;
            adocltferias.next;
          end;

        // com decimo.... ponha os valores de decimo
        while not adocltDecimo.eof do
          begin
            try
              adoTempo.filter := 'CODIGO = ''' + adocltDecimo.FieldbyName('COD')
                .asString + '''';
              adoTempo.filtered := true;
              if adoTempo.RecordCount > 0 then
                begin
                  adoTempo.edit;

                  for i := 0 to adocltDecimo.FieldCount - 1 do
                    begin
                      if (adoTempo.FieldDefs.IndexOf(adocltDecimo.Fields[i]
                        .DisplayName) < 0) then
                        continue;
                      if (adocltDecimo.Fields[i].FieldKind = fkdata) then
                        adoTempo.FieldbyName(adocltDecimo.Fields[i].DisplayName)
                          .Value := adocltDecimo.Fields[i].Value;
                    end;
                  adoTempo.Post;
                end;
            except
              ShowMessage('Erro Linha 9280 frelcltprod');
            end;
            adocltDecimo.next;
          end;
      end;
    if (rbCompetencia13.ItemIndex = 1) then
      begin
        adocltdecComp13 := PesquiseDecimoCompetencia13;
        while not adocltdecComp13.eof do
          begin
            try

              adoTempo.filter := 'CODIGO = ''' + adocltdecComp13.FieldbyName
                ('COD').asString + '''';
              adoTempo.filtered := true;
              if adoTempo.RecordCount > 0 then
                begin
                  adoTempo.edit;

                  for i := 0 to adocltdecComp13.FieldCount - 1 do
                    begin
                      if (adoTempo.FieldDefs.IndexOf(adocltdecComp13.Fields[i]
                        .DisplayName) < 0) then
                        continue;
                      if (adocltdecComp13.Fields[i].FieldKind = fkdata) then
                        adoTempo.FieldbyName
                          (adocltdecComp13.Fields[i].DisplayName).Value :=
                          adocltdecComp13.Fields[i].Value;
                    end;
                  adoTempo.Post;
                end
              else
                begin
                  adoTempo.Insert;
                  adoTempo.FieldbyName('CODIGO').asString :=
                    adocltdecComp13.FieldbyName('COD').asString;
                  for i := 0 to adocltdecComp13.FieldCount - 1 do
                    begin
                      if (adoTempo.FieldDefs.IndexOf(adocltdecComp13.Fields[i]
                        .DisplayName) < 0) then
                        continue;
                      if (adocltdecComp13.Fields[i].FieldKind = fkdata) then
                        adoTempo.FieldbyName
                          (adocltdecComp13.Fields[i].DisplayName).Value :=
                          adocltdecComp13.Fields[i].Value;
                    end;
                  adoTempo.Post;

                end;
            except
              ShowMessage('Erro Linha 9280 frelcltprod');
            end;
            adocltdecComp13.next;
          end;
        adocltdecComp13.Destroy;
      end;

    // com cltcad
    while not adocltcad.eof do
      begin
        try
          adoTempo.filter := 'CODIGO = ''' + adocltcad.FieldbyName('CODCAD')
            .asString + '''';
          adoTempo.filtered := true;
          if adoTempo.RecordCount > 0 then
            begin
              adoTempo.edit;

              for i := 0 to adocltcad.FieldCount - 1 do
                begin
                  if (adoTempo.FieldDefs.IndexOf(adocltcad.Fields[i]
                    .DisplayName) < 0) then
                    continue;
                  if (adocltcad.Fields[i].FieldKind = fkdata) then
                    adoTempo.FieldbyName(adocltcad.Fields[i].DisplayName).Value
                      := adocltcad.Fields[i].Value;
                end;
              // alterei categoria para 01 para todos os empregados do cltcad
              adoTempo.FieldbyName('CATEGORIA').asString := '01';
              adoTempo.Post;
            end;
        except
          ShowMessage('Erro Linha 9280 frelcltprod');
        end;
        adocltcad.next;
      end;

    adoTempo.filtered := false;

    // POnha dados no adotempo a partir do ListaDiretoria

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
    adodiretoria.First;
    adoTempo.filtered := false;

    adoTempo.First;

    // ponha os valores do CLTCAD nos demitidos
    adodemitidos.First;
    while not adodemitidos.eof do
      begin
        try
          adocltcad.filter := 'CODCAD = ''' + adodemitidos.FieldbyName
            ('COD_RES').asString + '''';
          adocltcad.filtered := true;
          if adocltcad.RecordCount > 0 then
            begin
              adodemitidos.edit;
              for i := 0 to adocltcad.FieldCount - 1 do
                begin
                  if (adodemitidos.FieldDefs.IndexOf(adocltcad.Fields[i]
                    .DisplayName) < 0) then
                    continue;
                  if (adocltcad.Fields[i].FieldKind = fkdata) then
                    adodemitidos.FieldbyName(adocltcad.Fields[i].DisplayName)
                      .Value := adocltcad.Fields[i].Value;
                end;
              adodemitidos.Post;
            end;
        except
          ShowMessage('Erro Linha 9280 frelcltprod');
        end;
        adodemitidos.next;
      end;
    adocltcad.filtered := false;

    while not oMestre.oTable.eof do
      begin
        Funcaosoma(oMestre.Campos, oMestre.oTable, false);
        oMestre.oTable.next;
      end;

    adodemitidos.First;
    while not oDemitidos.oTable.eof do
      begin
        Funcaosoma(oDemitidos.Campos, oDemitidos.oTable, false);
        oDemitidos.oTable.next;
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

procedure TFrmSEFIP.sbDiretoriaClick(Sender: TObject);
var
  tabela: string;
  i: integer;
begin
  { LinhasDiretoria.Clear;
    if OpenTextFileDialog1.Execute then
    begin
    tabela := OpenTextFileDialog1.FileName;
    LinhasDiretoria := ListaRegistros(tabela, tamlin);
    end; }
end;

procedure TFrmSEFIP.spDadosSEFIPClick(Sender: TObject);
var
  tabela: string;

  i: integer;
  lin: string;

begin
  Linhas.Clear;
  if OpenTextFileDialog1.Execute then
    begin
      tabela := OpenTextFileDialog1.FileName;
      Linhas := ListaRegistros(tabela, tamlin);
      for i := 0 to Linhas.Count - 1 do
        begin
          if copy(Linhas[i], 1, 2) = '00' then
            begin // dados do registro 00 Responsável
              Memo1.Clear;
              Memo1.Lines.Add('');
              Memo1.Lines[Memo1.Lines.Count - 1] :=
                '*** Informações do Responsável ***';
              Memo1.Lines.Add('');
              lin := '';
              if copy(Linhas[i], 54, 1) = '1' then
                lin := 'GFIP   ';
              if copy(Linhas[i], 54, 1) = '3' then
                lin := 'DERF   '; // usofuturo
              // tipo inscriçao
              if copy(Linhas[i], 55, 1) = '1' then
                lin := lin + 'CNPJ:';
              if copy(Linhas[i], 55, 1) = '2' then
                lin := lin + ' CEI:';
              if copy(Linhas[i], 55, 1) = '3' then
                lin := lin + ' CPF:';
              // Inscrição
              lin := lin + copy(Linhas[i], 56, 14);
              // Nome responsável
              lin := lin + '    Responsavel:' + copy(Linhas[i], 70, 30);
              lin := lin + '    Contato:' + copy(Linhas[i], 100, 20);
              Memo1.Lines[Memo1.Lines.Count - 1] := lin;
              Memo1.Lines.Add('');
              lin := '';
              lin := lin + 'End.:' + copy(Linhas[i], 120, 50);
              lin := lin + ' Bairro:' + copy(Linhas[i], 170, 20);
              lin := lin + ' CEP:' + copy(Linhas[i], 190, 8);
              lin := lin + ' CIDADE:' + copy(Linhas[i], 198, 20);
              lin := lin + ' UF:' + copy(Linhas[i], 218, 2);
              lin := lin + '   Tel.:' + copy(Linhas[i], 220, 12);
              lin := lin + ' Internet:' + copy(Linhas[i], 232, 60);
              Memo1.Lines[Memo1.Lines.Count - 1] := lin;
              Memo1.Lines.Add('');
              lin := '';

              Linhas[i] := copy(Linhas[i], 1, 291) + FormatDateTime('YYYYMM',
                dtData1.Date) + copy(Linhas[i], 298);
              lin := 'Data Competencia:' + copy(Linhas[i], 292, 6);
              lin := lin + '     Cod. Recolhimento:' + copy(Linhas[i], 298, 3);
              lin := lin + '     Ind. Recolhimento FGTS:' +
                copy(Linhas[i], 301, 1);
              lin := lin + '     Modal.Arquivo:' + copy(Linhas[i], 302, 1);
              // branco - Recolhimento ao FGTS e Declaração à Previdencia
              // 1 - Declaração ao FGTS e À Previdencai
              // 9 - Confirmação declaraçoes anteriores
              if (trim(copy(Linhas[i], 303, 8)) <> '') then
                lin := lin + '  Data Recolhimento do FGTS:' +
                  copy(Linhas[i], 303, 8); // DDMMAAAA

              lin := lin + '   Ind. Recolhimento Prev:' +
                copy(Linhas[i], 311, 1);
              // 1-(noprazo)2-(em atrazo)3-(Não gera GPS)

              if (trim(copy(Linhas[i], 312, 8)) <> '') then
                lin := lin + '   Data Recolhimento Previdencia:' +
                  copy(Linhas[i], 312, 8); // DDMMAAAA
              Memo1.Lines[Memo1.Lines.Count - 1] := lin;
              Memo1.Lines.Add('');
              lin := '';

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

              Memo1.Lines[Memo1.Lines.Count - 1] := lin;
            end;
          if copy(Linhas[i], 1, 2) = '10' then
            begin // Informações da Empresa
              Memo10.Clear;
              Memo10.Lines.Add('');
              Memo10.Lines[Memo10.Lines.Count - 1] :=
                '*** Informações da Empresa ***';
              Memo10.Lines.Add('');
              lin := '';
              // tipo inscriçao empresa
              if copy(Linhas[i], 3, 1) = '1' then
                lin := lin + 'CNPJ:';
              if copy(Linhas[i], 3, 1) = '2' then
                lin := lin + ' CEI:';
              // Inscrição
              lin := lin + copy(Linhas[i], 4, 14);
              // Nome responsável
              lin := lin + 'Empresa:' + copy(Linhas[i], 54, 40);
              Memo10.Lines[Memo10.Lines.Count - 1] := lin;
              Memo10.Lines.Add('');
              lin := '';
              lin := lin + '  Endereço:' + copy(Linhas[i], 94, 50);
              lin := lin + '  Bairro:' + copy(Linhas[i], 144, 20);
              lin := lin + '  CEP:' + copy(Linhas[i], 164, 8);
              lin := lin + '  CIDADE:' + copy(Linhas[i], 172, 20);
              lin := lin + '  UF:' + copy(Linhas[i], 193, 2);
              lin := lin + '  Tel.:' + copy(Linhas[i], 194, 12);
              lin := lin + '  Alterou Endereço:' + copy(Linhas[i], 195, 1);
              Memo10.Lines[Memo10.Lines.Count - 1] := lin;
              Memo10.Lines.Add('');
              lin := '';
              lin := lin + 'CNAE:' + copy(Linhas[i], 207, 7);
              lin := lin + '  Alterou CNAE?:' + copy(Linhas[i], 214, 1);
              lin := lin + '  RAT:' + copy(Linhas[i], 215, 2);
              lin := lin + '  Cod.Centralização:' + copy(Linhas[i], 217, 1);
              lin := lin + '  Simples:' + copy(Linhas[i], 218, 1);
              lin := lin + '  FPAS:' + copy(Linhas[i], 219, 3);
              lin := lin + '  Cod.Outras Entidades:' + copy(Linhas[i], 222, 4);
              lin := lin + '  Cod.Pag.GPS:' + copy(Linhas[i], 226, 4);
              if trim(copy(Linhas[i], 235, 15)) <> '000000000000000' then
                lin := lin + '   Sal.Familia:' + copy(Linhas[i], 235, 15);
              if trim(copy(Linhas[i], 250, 15)) <> '000000000000000' then
                lin := lin + '   Sal.Maternidade:' + copy(Linhas[i], 250, 15);
              Memo10.Lines[Memo10.Lines.Count - 1] := lin;
            end;
        end;
    end;
  Memo1.Refresh;
end;

function TFrmSEFIP.ContribuicaoPrevidencia(adomovimento: TAdoDataSet): double;
var
  DIAS, diasmes: integer;
  vlrcalc, SALBASE, dia_real: double;
  ret: Boolean;
  ret_O: Boolean;
begin

  adomovimento.First;
  DIAS := 0;
  SALBASE := 0;
  with adomovimento do
    while not eof do
      begin
        if uppercase(copy(FieldbyName('tpsefip').asString, 1, 1)) = 'O' then
          begin
            ret := true;
            SALBASE := FieldbyName('SALBASE').AsFloat;
          end;

        if (FormatDateTime('YYYYMM', FieldbyName('DATA_MOV').AsDateTime)
          = FormatDateTime('YYYYMM', dtData1.Date)) then
          begin
            if uppercase(copy(FieldbyName('TIPO').asString, 1, 1)) = 'E' then
              begin
                SALBASE := FieldbyName('SALBASE').AsFloat;
                DIAS := DaysBetWeen(FieldbyName('DATA_MOV').AsDateTime,
                  primeirodiames(dtData1.Date)) + 1;;
              end;
          end;
        if (FormatDateTime('YYYYMM', FieldbyName('DATA_SAI').AsDateTime)
          = FormatDateTime('YYYYMM', dtData1.Date)) then
          begin

            if uppercase(copy(FieldbyName('tpsefip').asString, 1, 1)) = 'O' then
              begin
                DIAS := DaysBetWeen(UltimodiaMes(dtData1.Date),
                  FieldbyName('DATA_SAI').AsDateTime) + 1;
                SALBASE := FieldbyName('SALBASE').AsFloat;
                next;
                continue;
              end;
          end;
        adomovimento.next;
      end;
  if ret and (DIAS <> 0) then
    begin
      diasmes := DaysBetWeen(UltimodiaMes(dtData1.Date),
        primeirodiames(dtData1.Date)) + 1;
      dia_real := ptround(SALBASE / diasmes, 4);
      result := ptround((DIAS * dia_real), 2); // horas normais
    end
  else
    begin
      if ret then
        result := SALBASE
      else
        result := 0;
    end;

  adomovimento.First;
end;

procedure TFrmSEFIP.SpeedButton1Click(Sender: TObject);
var
  i: integer;
  tipoins, inscricao, linhawrite, linha, demistr: string;
  bmark: Tbytes;
  remun, tsalbaseprev, tsalbasefgts, ttransicao, remun_decimo: double;
  dataopcao: TdateTime;
  indicativorecolhimetofgts: string;
  remun13demitidos,remun13demitidosinss: double;
  retdemi, retmov: Boolean;
  tnumero, tcarttrab, tserie, topcao, tadmi, tcategoria: string;

begin
  if (Linhas = nil) then
    begin
      ShowMessage('Falta Dados Cadastro SEFIP ');
      Exit;
    end;
  if adoTempo.RecordCount < 1 then
    begin
      ShowMessage('Consulte Dados Folha');
      Exit;
    end;

  if rbCompetencia13.ItemIndex = 1 then
    begin
      ExportaCompetencia13;
      Exit;
    end;

  LinhasWrite.Clear;

  for i := 0 to Linhas.Count - 1 do
    begin
      if copy(Linhas[i], 1, 2) = '00' then
        begin // dados do registro 00 Responsável
          Linhas[i] := copy(Linhas[i], 1, 291) + FormatDateTime('YYYYMM',
            dtData1.Date) + copy(Linhas[i], 298);

          LinhasWrite.Add(Linhas[i] + CHR($D) + CHR($A));
        end
      else if copy(Linhas[i], 1, 2) = '10' then
        begin // dados do registro 00 Responsável
          LinhasWrite.Add(Linhas[i] + CHR($D) + CHR($A));
          tipoins := copy(Linhas[i], 3, 1);
          inscricao := copy(Linhas[i], 4, 14);
        end;

    end;

  bmark := adoTempo.GetBookMark();
  adoTempo.DisableControls;
  adoTempo.Sort := 'INSCPIS';

  adoTempo.First;
  with adoTempo do
    begin
      while not eof do
        begin

          if (FormatDateTime('MMYYYY', FieldbyName('admi').AsDateTime) <>
            FormatDateTime('MMYYYY', dtData1.Date)) then
            begin
              next;
              continue;
            end;

          if completezeros(copy(trim(FieldbyName('categoria').asString), 1, 2),
            2) <> '01' then
            begin
              next;
              continue;
              tcarttrab := complete('', 7);
              tserie := complete('', 5);
              tadmi := complete('', 8);
              tcategoria := completezeros('', 2);
            end
          else
            begin
              tcarttrab :=
                completezeros(copy(trim(FieldbyName('carttrab').asString),
                1, 7), 7);
              tserie := completezeros
                (copy(trim(sonumerico(trim(FieldbyName('serie').asString))),
                1, 4), 5);
              tadmi := FormatDateTime('DDMMYYYY',
                FieldbyName('admi').AsDateTime);
              tcategoria :=
                completezeros(copy(trim(FieldbyName('categoria').asString),
                1, 2), 2);
            end;

          linhawrite := '';
          linhawrite := '14' + tipoins + inscricao + complete('', 314) + '*';
          linha := copy(linhawrite, 1, 17) + completezeros('', 36) +
            complete(trim(FieldbyName('inscpis').asString), 11) + tadmi +
            tcategoria + CompleteDireita(trim(FieldbyName('nome').asString), 70)
            + completezeros(tcarttrab, 7) + completezeros(tserie, 5) +
            CompleteDireita
          // (trim(soalfanumerico(trim(FieldbyName('End_rua').asString))), 50) +
            (trim(soalfanumerico(trim('RUA MANOEL LIBANIO DA SILVA 100'))), 50)
            + CompleteDireita('CENTRO', 20) + // bairro
            completezeros(copy(sonumerico('45450000')
            // completezeros(copy(sonumerico(trim(FieldbyName('end_CEP').asString)
            , 1, 8), 8) + CompleteDireita
          // (copy(soalfanumerico(trim(FieldbyName('end_cid').asString)), 1, 20),
            (copy(soalfanumerico(trim('GANDU')), 1, 20), 20) + CompleteDireita
          // (soalfanumerico(trim(FieldbyName('end_uf').asString)), 2) +
            (soalfanumerico(trim('BA')), 2) + complete('', 103) + '*' + CHR($D)
            + CHR($A);
          LinhasWrite.Add(linha);
          next
        end;
    end;

  adoTempo.First;
  with adoTempo do
    begin
      while not eof do
        begin

          linhawrite := '';
          linhawrite := '30' + tipoins + inscricao + complete('', 314) + '*';

          retdemi := false;
          retmov := false;
          remun := FieldbyName('salariobruto').AsFloat +
            FieldbyName('vlrferias').AsFloat;
          // adiantamento e/ou saldo decimo
          remun_decimo := FieldbyName('vlrdecimo').AsFloat;

          // verifico se foi demitido
          // acrescentar remun 13 na posicao (183,15) com zeros a esquerda vlr
          // repetir mesmo valor na posição (232,15)
          remun13demitidos := 0.0;
          adodemitidos.filter := 'COD_RES = ''' + FieldbyName('CODIGO')
            .asString + '''';
          adodemitidos.filtered := true;
          if adodemitidos.RecordCount > 0 then
            begin
              if (FormatDateTime('YYYYMM', FieldbyName('DEMI').AsDateTime)
                = FormatDateTime('YYYYMM', dtData1.Date)) then
                begin
                  remun13demitidos := adodemitidos.FieldbyName
                    ('DECIMO_RES').AsFloat;
                  remun13demitidosinss := adodemitidos.FieldbyName
                    ('INSSDECIMO_RES').AsFloat;
                end;
              retdemi := true;
            end;
         // if (FieldbyName('CODIGO').asString = '8850') then
           // adomovimento.filtered := false;

          // teste se existe movimentação
          adomovimento.filter := 'COD_MOV = ''' + FieldbyName('CODIGO')
            .asString + '''';
          adomovimento.filtered := true;
          if adomovimento.RecordCount > 0 then
            retmov := true;

          if (remun = 0.0) and (remun13demitidos = 0.0) and (remun_decimo = 0.0)
            and (not retdemi) and (not retmov) then
            begin
              next;
              adomovimento.filtered := false;
              continue;
            end;

          dataopcao := FieldbyName('opcao').AsDateTime;
          if FieldbyName('admi').AsDateTime > strtodate('01/10/1988') then
            begin
              if (dataopcao <> FieldbyName('admi').AsDateTime) then
                dataopcao := FieldbyName('admi').AsDateTime;
            end
          else
            begin
              if dataopcao > strtodate('05/10/1988') then
                dataopcao := strtodate('05/10/1988');
            end;
          // verifica procedimento de acidente de trabalho
          tsalbaseprev := 0;
          // tsalbasefgts := 0;

          tsalbaseprev := ContribuicaoPrevidencia(adomovimento);
          if (tsalbaseprev <> 0) then
            begin
              ttransicao := remun; // guarderemun
              remun := remun + tsalbaseprev;
              // valor a ser pago ao fgts do afastado...
              tsalbaseprev := ttransicao;

            end;

          // tnumero,tcarttrab,tserie,topcao,tadmi
          if (FieldbyName('numero').AsFloat = 0) then
            tnumero := complete('', 11)
          else
            tnumero := completezeros
              (trim(floattostr(FieldbyName('numero').AsFloat)), 11);

          if completezeros(copy(trim(FieldbyName('categoria').asString), 1, 2),
            2) <> '01' then
            begin
              tcarttrab := complete('', 7);
              tserie := complete('', 5);
              topcao := complete('', 8);
            end
          else
            begin
              tcarttrab :=
                completezeros(copy(trim(FieldbyName('carttrab').asString),
                1, 7), 7);
              tserie := completezeros
                (copy(trim(sonumerico(trim(FieldbyName('serie').asString))),
                1, 4), 5);
              topcao := FormatDateTime('DDMMYYYY', dataopcao);
            end;
          if remun13demitidos <> 0 then
            begin
              linha := copy(linhawrite, 1, 32) +
                complete(trim(FieldbyName('inscpis').asString), 11) +
                FormatDateTime('DDMMYYYY', FieldbyName('admi').AsDateTime) +
                completezeros(copy(trim(FieldbyName('categoria').asString), 1,
                2), 2) + CompleteDireita(trim(FieldbyName('nome').asString), 70)
                + tnumero + tcarttrab + tserie + topcao +
                FormatDateTime('DDMMYYYY', FieldbyName('nasc').AsDateTime) +
                completezeros(copy(trim(FieldbyName('CBO').asString), 1, 4), 5)
                + completezeros(tireosdecimais(trim(floattostrf(remun, ffnumber,
                12, 2))), 15) + // quando afastamento O1 colocar salbase
              // remuneraçao sem decimo terceiro
                completezeros(tireosdecimais(trim(floattostrf(remun13demitidos,
                ffnumber, 12, 2))), 15) + // remun 13. demitidos
                complete('', 2) + // classe contribui
                complete('', 2) + // ocorrencia
                completezeros('', 15) +
              // remuneraçao base de calculo contribu prev   217,15
                completezeros(tireosdecimais(trim(floattostrf(tsalbaseprev,
                ffnumber, 12, 2))), 15) +
              // colocar valor remun quando afastamento e retorno de acidente (O..)
              //
               // base do decimo 13 demitidos para calculo inss
                completezeros(tireosdecimais(trim(floattostrf(remun13demitidosinss,
                ffnumber, 12, 2))), 15) +
              // base de calculo 13 referente contribu prev
                completezeros('', 15) +
              // base de calculo 13 referente contribu prev
                complete('', 98) + '*' + CHR($D) + CHR($A);
            end
          else
            begin // não demitidos
              linha := copy(linhawrite, 1, 32) +
                complete(trim(FieldbyName('inscpis').asString), 11) +
                FormatDateTime('DDMMYYYY', FieldbyName('admi').AsDateTime) +
                completezeros(copy(trim(FieldbyName('categoria').asString), 1,
                2), 2) + CompleteDireita(trim(FieldbyName('nome').asString), 70)
                + tnumero + tcarttrab + tserie + topcao +
                FormatDateTime('DDMMYYYY', FieldbyName('nasc').AsDateTime) +
                completezeros(copy(trim(FieldbyName('CBO').asString), 1, 4), 5)
                + completezeros(tireosdecimais(trim(floattostrf(remun, ffnumber,
                12, 2))), 15) + // quando afastamento O1 colocar salbase
              // remuneraçao sem decimo terceiro
                completezeros(tireosdecimais(trim(floattostrf(remun_decimo,
                ffnumber, 12, 2))), 15) + // remun 13. demitidos
                complete('', 2) + // classe contribui
                complete('', 2) + // ocorrencia
                completezeros('', 15) +
              // remuneraçao base de calculo contribu prev   217,15
                completezeros(tireosdecimais(trim(floattostrf(tsalbaseprev,
                ffnumber, 12, 2))), 15) +
              // colocar valor remun quando afastamento e retorno de acidente (O..)
              //

                completezeros(tireosdecimais(trim(floattostrf(0, ffnumber, 12,
                2))), 15) +
              // base de calculo 13 referente contribu prev
                completezeros('', 15) +
              // base de calculo 13 referente contribu prev
                complete('', 98) + '*' + CHR($D) + CHR($A);

            end;

          LinhasWrite.Add(linha);

          if retmov then
            begin
              adomovimento.filter := 'COD_MOV = ''' + FieldbyName('CODIGO')
                .asString + '''';
              adomovimento.filtered := true;
              if adomovimento.RecordCount > 0 then
                begin
                  linhawrite := '';
                  linhawrite := '32' + tipoins + inscricao +
                    complete('', 314) + '*';
                  with adomovimento do
                    begin
                      while not eof do
                        begin
                          demistr := FormatDateTime('DDMMYYYY',
                            FieldbyName('demi').AsDateTime);
                          if (demistr = '30121899') then
                            demistr := '        ';
                          indicativorecolhimetofgts := ' ';
                          if ((uppercase(FieldbyName('tpsefip').asString)
                            = 'I1') or
                            (uppercase(FieldbyName('tpsefip').asString) = 'I2')
                            or (uppercase(FieldbyName('tpsefip').asString)
                            = 'I3') or
                            (uppercase(FieldbyName('tpsefip').asString) = 'I4')
                            or (trim(uppercase(FieldbyName('tpsefip').asString))
                            = 'L')) then
                            indicativorecolhimetofgts := 'S';
                          linha := copy(linhawrite, 1, 32) +
                            complete(trim(FieldbyName('inscpis').asString), 11)
                            + FormatDateTime('DDMMYYYY',
                            FieldbyName('admi').AsDateTime) + '01' +
                            CompleteDireita(trim(FieldbyName('nome').asString),
                            70) + FieldbyName('tpsefip').asString +
                            FormatDateTime('DDMMYYYY', FieldbyName('DATA_MOV')
                            .AsDateTime) + indicativorecolhimetofgts +
                            complete('', 225) + '*' + CHR($D) + CHR($A);
                          LinhasWrite.Add(linha);
                          next;
                        end;

                    end;
                end;
            end;

          if retdemi then
            begin
              linhawrite := '';
              linhawrite := '32' + tipoins + inscricao +
                complete('', 314) + '*';
              indicativorecolhimetofgts := ' ';
              if ((uppercase(FieldbyName('TIPODEMI').asString) = 'I1') or
                (uppercase(FieldbyName('TIPODEMI').asString) = 'I2') or
                (uppercase(FieldbyName('TIPODEMI').asString) = 'I3') or
                (uppercase(FieldbyName('TIPODEMI').asString) = 'I4') or
                (uppercase(FieldbyName('TIPODEMI').asString) = 'S2') or
                (uppercase(FieldbyName('TIPODEMI').asString) = 'S3') or
                (trim(uppercase(FieldbyName('TIPODEMI').asString)) = 'L')) then
                indicativorecolhimetofgts := 'S';

              linha := copy(linhawrite, 1, 32) +
                complete(trim(FieldbyName('inscpis').asString), 11) +
                FormatDateTime('DDMMYYYY', FieldbyName('admi').AsDateTime) +
                '01' + CompleteDireita(trim(FieldbyName('nome').asString), 70) +
                FieldbyName('TIPODEMI').asString + FormatDateTime('DDMMYYYY',
                FieldbyName('demi').AsDateTime) + indicativorecolhimetofgts +
                complete('', 225) + '*' + CHR($D) + CHR($A);
              LinhasWrite.Add(linha);

            end;

          next;
        end;
    end;

  adomovimento.filtered := false;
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
  adodemitidos.filtered := false;
  adodemitidos.First;

  for i := 0 to Linhas.Count - 1 do
    begin

      if copy(Linhas[i], 1, 2) = '90' then
        begin // dados do registro 00 Responsável
          LinhasWrite.Add(Linhas[i] + CHR($D) + CHR($A));
        end;

    end;

  SaveTextFileDialog1.DefaultExt := 'RE';
  if SaveTextFileDialog1.Execute then
    begin
      if not WriteLista(LinhasWrite, SaveTextFileDialog1.FileName) then
        begin
          ShowMessage('Falha ao gravar arquivo:' +
            SaveTextFileDialog1.FileName);
        end;
    end;

end;

function TFrmSEFIP.ExportaCompetencia13: Boolean;
var
  i: integer;
  tipoins, inscricao, linhawrite, linha, demistr: string;
  bmark: Tbytes;
  remun, tsalbaseprev, tsalbasefgts, ttransicao, remun_decimo: double;
  dataopcao: TdateTime;
  indicativorecolhimetofgts: string;
  remun13demitidos: double;
  retdemi, retmov: Boolean;
  tnumero, tcarttrab, tserie, topcao, tadmi, tcategoria: string;

begin
  if (Linhas = nil) then
    begin
      ShowMessage('Falta Dados Cadastro SEFIP ');
      Exit;
    end;
  if adoTempo.RecordCount < 1 then
    begin
      ShowMessage('Consulte Dados Folha');
      Exit;
    end;

  LinhasWrite.Clear;

  for i := 0 to Linhas.Count - 1 do
    begin
      if copy(Linhas[i], 1, 2) = '00' then
        begin // dados do registro 00 Responsável
          Linhas[i] := copy(Linhas[i], 1, 291) + FormatDateTime('YYYY',
            dtData1.Date) + '13' + copy(Linhas[i], 298,3)+ ' '+'1'+ copy(Linhas[i],303);

          LinhasWrite.Add(Linhas[i] + CHR($D) + CHR($A));
        end
      else if copy(Linhas[i], 1, 2) = '10' then
        begin // dados do registro 00 Responsável
        //  LinhasWrite.Add(Linhas[i],215)+ CHR($D) + CHR($A));
          LinhasWrite.Add(
            Copy(Linhas[i],1,213)+'N'+ Copy(Linhas[i],215)+ CHR($D) + CHR($A));
          tipoins := copy(Linhas[i], 3, 1);
          inscricao := copy(Linhas[i], 4, 14);
        end;

    end;

  bmark := adoTempo.GetBookMark();
  adoTempo.DisableControls;
  adoTempo.Sort := 'INSCPIS';
   // segundo Linsmar não grava registro 14 para competência 13...
 { adoTempo.First;
  with adoTempo do
    begin
      while not eof do
        begin

          if (FormatDateTime('MMYYYY', FieldbyName('admi').AsDateTime) <>
            FormatDateTime('MMYYYY', dtData1.Date)) then
            begin
              next;
              continue;
            end;

          if completezeros(copy(trim(FieldbyName('categoria').asString), 1, 2),
            2) <> '01' then
            begin
              next;
              continue;
              tcarttrab := complete('', 7);
              tserie := complete('', 5);
              tadmi := complete('', 8);
              tcategoria := completezeros('', 2);
            end
          else
            begin
              tcarttrab :=
                completezeros(copy(trim(FieldbyName('carttrab').asString),
                1, 7), 7);
              tserie := completezeros
                (copy(trim(sonumerico(trim(FieldbyName('serie').asString))),
                1, 4), 5);
              tadmi := FormatDateTime('DDMMYYYY',
                FieldbyName('admi').AsDateTime);
              tcategoria :=
                completezeros(copy(trim(FieldbyName('categoria').asString),
                1, 2), 2);
            end;

          linhawrite := '';
          linhawrite := '14' + tipoins + inscricao + complete('', 314) + '*';
          linha := copy(linhawrite, 1, 17) + completezeros('', 36) +
            complete(trim(FieldbyName('inscpis').asString), 11) + tadmi +
            tcategoria + CompleteDireita(trim(FieldbyName('nome').asString), 70)
            + completezeros(tcarttrab, 7) + completezeros(tserie, 5) +
            CompleteDireita
          // (trim(soalfanumerico(trim(FieldbyName('End_rua').asString))), 50) +
            (trim(soalfanumerico(trim('RUA MANOEL LIBANIO DA SILVA 100'))), 50)
            + CompleteDireita('CENTRO', 20) + // bairro
            completezeros(copy(sonumerico('45450000')
            // completezeros(copy(sonumerico(trim(FieldbyName('end_CEP').asString)
            , 1, 8), 8) + CompleteDireita
          // (copy(soalfanumerico(trim(FieldbyName('end_cid').asString)), 1, 20),
            (copy(soalfanumerico(trim('GANDU')), 1, 20), 20) + CompleteDireita
          // (soalfanumerico(trim(FieldbyName('end_uf').asString)), 2) +
            (soalfanumerico(trim('BA')), 2) + complete('', 103) + '*' + CHR($D)
            + CHR($A);
          LinhasWrite.Add(linha);
          next
        end;
    end;
  }
  adoTempo.First;
  with adoTempo do
    begin
      while not eof do
        begin

          linhawrite := '';
          linhawrite := '30' + tipoins + inscricao + complete('', 314) + '*';

          retdemi := false;
          retmov := false;
          remun := 0;
          // adiantamento e/ou saldo decimo
          remun_decimo := 0;
          tsalbaseprev := FieldbyName('vlrDecComp').AsFloat;
          if tsalbaseprev = 0 then
            begin
              next;
              continue;
            end;

          // verifico se foi demitido
          // acrescentar remun 13 na posicao (183,15) com zeros a esquerda vlr
          // repetir mesmo valor na posição (232,15)
         { remun13demitidos := 0.0;
          adodemitidos.filter := 'COD_RES = ''' + FieldbyName('CODIGO')
            .asString + '''';
          adodemitidos.filtered := true;
          if adodemitidos.RecordCount > 0 then
            begin
              if (FormatDateTime('YYYYMM', FieldbyName('DEMI').AsDateTime)
                = FormatDateTime('YYYYMM', dtData1.Date)) then
                begin
                  remun13demitidos := adodemitidos.FieldbyName
                    ('DECIMO_RES').AsFloat;
                end;
              retdemi := true;
            end;
          // teste se existe movimentação
         { adomovimento.filter := 'COD_MOV = ''' + FieldbyName('CODIGO')
            .asString + '''';
          adomovimento.filtered := true;
          if adomovimento.RecordCount > 0 then
            retmov := true;

          if (remun = 0.0) and (remun13demitidos = 0.0) and (remun_decimo = 0.0)
            and (not retdemi) and (not retmov) then
            begin
              next;
              adomovimento.filtered := false;
              continue;
            end;
          }
          dataopcao := FieldbyName('opcao').AsDateTime;
          if FieldbyName('admi').AsDateTime > strtodate('01/10/1988') then
            begin
              if (dataopcao <> FieldbyName('admi').AsDateTime) then
                dataopcao := FieldbyName('admi').AsDateTime;
            end
          else
            begin
              if dataopcao > strtodate('05/10/1988') then
                dataopcao := strtodate('05/10/1988');
            end;
          // verifica procedimento de acidente de trabalho
          //   retirei para comp..13
         // tsalbaseprev := 0;

          {tsalbaseprev := ContribuicaoPrevidencia(adomovimento);

          if (tsalbaseprev <> 0) then
            begin
              ttransicao := remun; // guarderemun
              remun := remun + tsalbaseprev;
              // valor a ser pago ao fgts do afastado...
              tsalbaseprev := ttransicao;

            end;
           }
          // tnumero,tcarttrab,tserie,topcao,tadmi
          if (FieldbyName('numero').AsFloat = 0) then
            tnumero := complete('', 11)
          else
            tnumero := completezeros
              (trim(floattostr(FieldbyName('numero').AsFloat)), 11);

          if completezeros(copy(trim(FieldbyName('categoria').asString), 1, 2),
            2) <> '01' then
            begin
              tcarttrab := complete('', 7);
              tserie := complete('', 5);
              topcao := complete('', 8);
            end
          else
            begin
              tcarttrab :=
                completezeros(copy(trim(FieldbyName('carttrab').asString),
                1, 7), 7);
              tserie := completezeros
                (copy(trim(sonumerico(trim(FieldbyName('serie').asString))),
                1, 4), 5);
              topcao := FormatDateTime('DDMMYYYY', dataopcao);
            end;
          linha := copy(linhawrite, 1, 32) +
            complete(trim(FieldbyName('inscpis').asString), 11) +
            FormatDateTime('DDMMYYYY', FieldbyName('admi').AsDateTime) +
            completezeros(copy(trim(FieldbyName('categoria').asString), 1, 2),
            2) + CompleteDireita(trim(FieldbyName('nome').asString), 70) +
            tnumero + tcarttrab + tserie + topcao + FormatDateTime('DDMMYYYY',
            FieldbyName('nasc').AsDateTime) +
            completezeros(copy(trim(FieldbyName('CBO').asString), 1, 4), 5) +
            completezeros(tireosdecimais(trim(floattostrf(remun, ffnumber, 12,
            2))), 15) + // quando afastamento O1 colocar salbase
          // remuneraçao sem decimo terceiro
            completezeros(tireosdecimais(trim(floattostrf(remun_decimo,
            ffnumber, 12, 2))), 15) + // remun 13. demitidos
            complete('', 2) + // classe contribui
            complete('', 2) + // ocorrencia
            completezeros('', 15) +
          // remuneraçao base de calculo contribu prev   217,15
            completezeros(tireosdecimais(trim(floattostrf(0,
            ffnumber, 12, 2))), 15) +
          // colocar valor remun quando afastamento e retorno de acidente (O..)
          //

            completezeros(tireosdecimais(trim(floattostrf(tsalbaseprev, ffnumber, 12,
            2))), 15) +
          // base de calculo 13 referente contribu prev
            completezeros('', 15) +
          // base de calculo 13 referente contribu prev
            complete('', 98) + '*' + CHR($D) + CHR($A);

          LinhasWrite.Add(linha);

          { if retmov then
            begin
            adomovimento.filter := 'COD_MOV = ''' + FieldbyName('CODIGO')
            .asString + '''';
            adomovimento.filtered := true;
            if adomovimento.RecordCount > 0 then
            begin
            linhawrite := '';
            linhawrite := '32' + tipoins + inscricao +
            complete('', 314) + '*';
            with adomovimento do
            begin
            while not eof do
            begin
            demistr := FormatDateTime('DDMMYYYY',
            FieldbyName('demi').AsDateTime);
            if (demistr = '30121899') then
            demistr := '        ';
            indicativorecolhimetofgts := ' ';
            if ((uppercase(FieldbyName('tpsefip').asString)
            = 'I1') or
            (uppercase(FieldbyName('tpsefip').asString) = 'I2')
            or (uppercase(FieldbyName('tpsefip').asString)
            = 'I3') or
            (uppercase(FieldbyName('tpsefip').asString) = 'I4')
            or (trim(uppercase(FieldbyName('tpsefip').asString))
            = 'L')) then
            indicativorecolhimetofgts := 'S';
            linha := copy(linhawrite, 1, 32) +
            complete(trim(FieldbyName('inscpis').asString), 11)
            + FormatDateTime('DDMMYYYY',
            FieldbyName('admi').AsDateTime) + '01' +
            CompleteDireita(trim(FieldbyName('nome').asString),
            70) + FieldbyName('tpsefip').asString +
            FormatDateTime('DDMMYYYY', FieldbyName('DATA_MOV')
            .AsDateTime) + indicativorecolhimetofgts +
            complete('', 225) + '*' + CHR($D) + CHR($A);
            LinhasWrite.Add(linha);
            next;
            end;

            end;
            end;
            end;
          }
          { if retdemi then
            begin
            linhawrite := '';
            linhawrite := '32' + tipoins + inscricao +
            complete('', 314) + '*';
            indicativorecolhimetofgts := ' ';
            if ((uppercase(FieldbyName('TIPO').asString) = 'I1') or
            (uppercase(FieldbyName('TIPO').asString) = 'I2') or
            (uppercase(FieldbyName('TIPO').asString) = 'I3') or
            (uppercase(FieldbyName('TIPO').asString) = 'I4') or
            (trim(uppercase(FieldbyName('TIPO').asString)) = 'L')) then
            indicativorecolhimetofgts := 'S';
            linha := copy(linhawrite, 1, 32) +
            complete(trim(FieldbyName('inscpis').asString), 11) +
            FormatDateTime('DDMMYYYY', FieldbyName('admi').AsDateTime) +
            '01' + CompleteDireita(trim(FieldbyName('nome').asString), 70) +
            FieldbyName('TIPO').asString + FormatDateTime('DDMMYYYY',
            FieldbyName('demi').AsDateTime) + indicativorecolhimetofgts +
            complete('', 225) + '*' + CHR($D) + CHR($A);
            LinhasWrite.Add(linha);

            end;
          }
          next;
        end;
    end;

  adomovimento.filtered := false;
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
  adodemitidos.filtered := false;
  adodemitidos.First;

  for i := 0 to Linhas.Count - 1 do
    begin

      if copy(Linhas[i], 1, 2) = '90' then
        begin // dados do registro 00 Responsável
          LinhasWrite.Add(Linhas[i] + CHR($D) + CHR($A));
        end;

    end;

  SaveTextFileDialog1.DefaultExt := 'RE';
  if SaveTextFileDialog1.Execute then
    begin
      if not WriteLista(LinhasWrite, SaveTextFileDialog1.FileName) then
        begin
          ShowMessage('Falha ao gravar arquivo:' +
            SaveTextFileDialog1.FileName);
        end;
    end;

end;

function TFrmSEFIP.ListaRegistros(tarquivo: string; tamlinha: integer)
  : TStrings;
var
  FileStream: TFileStream;
  Buffer: System.RawByteString;
  lidos: int64;
  streamleitura: TStringStream;
begin
  // caracteres de fim de linha implicito:  #$D #$A
  FileStream := TFileStream.Create(tarquivo, fmOpenRead); // OpenTextFileDialog1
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

function TFrmSEFIP.MovimentoTrab: Boolean;
var
  adopesquisa: TAdoDataSet;
  str, tcod: string;
  i: integer;
  tsalbase: double;
begin
  result := true;
  adopesquisa := TAdoDataSet.Create(self);

  str := 'SELECT obssefip.cod as COD_MOV,cltcad.inscpis,cltcad.numero, cltcad.nomecad nome,cltcad.admi,cltcad.demi,'
    + ' tabsefip.tipo, obssefip.data as data_mov,obssefip.data_sai,obssefip.num_prev, obssefip.tpsefip, obssefip.entsaisefi, obssefip.obs,cltcad.SALBASE '
    + 'FROM  obssefip, cltcad, tabsefip ' +
    ' WHERE  (obssefip.cod = cltcad.codcad) AND (obssefip.tpsefip = tabsefip.cod) AND '
    + ' (alltrim(dtos(admi)) <> '''') AND  ' + ' ( ADMI < CTOD(''' +
    FormatDateTime('mm/dd/yyyy', dtData1.Date) + ''') ) AND ' +
    '((alltrim(dtos(cltcad.demi)) = '''') OR ' +
    ' (substr(dtos(cltcad.demi), 1, 6) = ''' + FormatDateTime('yyyymm',
    dtData1.Date) + ''')) ' + ' AND (substr(dtos(obssefip.DATA), 1, 6) <= ''' +
    FormatDateTime('yyyymm', dtData1.Date) + ''') ' +
    ' ORDER BY cod_mov, data_mov DESC,tipo ';

  adopesquisa := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adopesquisa);
  adomovimento := TAdoDataSet.Create(self);
  for i := 0 to adopesquisa.FieldDefs.Count - 1 do
    begin
       adomovimento.FieldDefs.Add(
           adopesquisa.FieldDefs[i].Name,
           adopesquisa.FieldDefs[i].DataType,
           adopesquisa.FieldDefs[i].Size);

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
      while not eof do
        begin
          tsalbase := 0;
          // if (uppercase(copy(FieldbyName('tpsefip').asString, 1, 1)) = 'O') then
          /// begin
          tsalbase := ptround(oAtualFolha.CalcSalBase(FieldbyName('COD_MOV')
            .asString, FieldbyName('SALBASE').AsFloat,
            FieldbyName('ADMI').AsDateTime, dtData1.Date), 2);
          // end;
          edit;
          FieldbyName('SALBASE').AsFloat := tsalbase;
          Post;
          next;
        end;
      First;
      while not eof do
        begin
          tcod := FieldbyName('COD_MOV').asString;
          if (uppercase(trim(FieldbyName('TIPO').asString)) = 'E') then
            if (FormatDateTime('YYYYMM', FieldbyName('DATA_MOV').AsDateTime)
              = FormatDateTime('YYYYMM', dtData1.Date)) then
              begin
                adomovimento.Insert;
                for i := 0 to adopesquisa.FieldCount - 1 do
                  begin
                    if (adomovimento.FieldDefs.IndexOf(adopesquisa.Fields[i]
                      .DisplayName) < 0) then
                      continue;
                    if (adopesquisa.Fields[i].FieldKind = fkdata) then
                      adomovimento.FieldbyName
                        (adopesquisa.Fields[i].DisplayName).Value :=
                        adopesquisa.Fields[i].Value;
                  end;
                adomovimento.Post;
                next;
                if (tcod <> FieldbyName('COD_MOV').asString) or eof then
                  continue;
                if (uppercase(trim(FieldbyName('TIPO').asString)) = 'S') then
                  begin
                    adomovimento.Insert;
                    for i := 0 to adopesquisa.FieldCount - 1 do
                      begin
                        if (adomovimento.FieldDefs.IndexOf(adopesquisa.Fields[i]
                          .DisplayName) < 0) then
                          continue;
                        if (adopesquisa.Fields[i].FieldKind = fkdata) then
                          adomovimento.FieldbyName
                            (adopesquisa.Fields[i].DisplayName).Value :=
                            adopesquisa.Fields[i].Value;
                      end;
                    adomovimento.Post;
                  end;
                while not eof and (tcod = FieldbyName('COD_MOV').asString) do
                  next;

              end
            else
              begin
                while not eof and (tcod = FieldbyName('COD_MOV').asString) do
                  next;
              end
          else
            begin
              if (uppercase(trim(FieldbyName('TIPO').asString)) = 'S') then
                begin
                  adomovimento.Insert;
                  for i := 0 to adopesquisa.FieldCount - 1 do
                    begin
                      if (adomovimento.FieldDefs.IndexOf(adopesquisa.Fields[i]
                        .DisplayName) < 0) then
                        continue;
                      if (adopesquisa.Fields[i].FieldKind = fkdata) then
                        adomovimento.FieldbyName
                          (adopesquisa.Fields[i].DisplayName).Value :=
                          adopesquisa.Fields[i].Value;
                    end;
                  adomovimento.Post;
                end;
              while not eof and (tcod = FieldbyName('COD_MOV').asString) do
                next;

            end;
        end;
    end;

end;

function TFrmSEFIP.WriteLista(Lista: TStrings; tarquivo: string): Boolean;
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

/// ROTINA PARA DEMITIDOS NO MES.....
///
///
///

function TFrmSEFIP.TRansfDemitidos: Boolean;
var
  adoRescisao: TAdoDataSet;
  messeguinte : Tdate;
begin
  result := true;
  adoRescisao := TAdoDataSet.Create(self);
  //messeguinte := UltimoDiaMes(dtData1.Date)+1;
  adoRescisao := DevolveQuery
    ('SELECT * FROM RESCISAO WHERE SUBSTR(DTOS(DEMI),1,6) = ''' +
    FormatDateTime('yyyymm', dtData1.Date) + ''' ', dmadofinan.PATH_TRABALHO,
    '', adoRescisao);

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

    end;
  with adodemitidos.FieldDefs.AddFieldDef do
    begin
      Name := 'INSSDECIMO_RES';
      DataType := ftBCD;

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
  adodemitidos.CreateDataSet;
  while not adoRescisao.eof do

    begin
      adodemitidos.Insert;
      adodemitidos.FieldbyName('COD_RES').asString :=
        adoRescisao.FieldbyName('TRAB').asString;
      adodemitidos.FieldbyName('TIPODEMI').asString :=
        adoRescisao.FieldbyName('TIPODEMI').asString;

      adodemitidos.FieldbyName('SALBRUTO_RES').AsFloat :=
        adoRescisao.FieldbyName('SALARIO').AsFloat+
              AdoRescisao.FieldByName('VLRHORAS').asFloat + // (vlr_hxa e vlr_hxn)
              AdoRescisao.FieldByName('GRATIF').asFloat +
              AdoRescisao.FieldByName('VLRDOMINGO').asFloat;

      // TObjRescisao(ListaRescisao.Objects[i]).SALARIO +          adoRescisao.FieldbyName('TOTDECIMO').AsFloat
      // TObjRescisao(ListaRescisao.Objects[i]).GRATIF +
      // TObjRescisao(ListaRescisao.Objects[i]).VLRHORAS +
      // TObjRescisao(ListaRescisao.Objects[i]).VLRDOMINGOS;

      adodemitidos.FieldbyName('DECIMO_RES').AsFloat :=
        adoRescisao.FieldbyName('TOTDECIMO').AsFloat -adoRescisao.FieldbyName('ADIANT_DEC').AsFloat ;
      if adodemitidos.FieldbyName('DECIMO_RES').AsFloat < 0  then
        adodemitidos.FieldbyName('DECIMO_RES').AsFloat := 0;//adoRescisao.FieldbyName('TOTDECIMO').AsFloat;
      adodemitidos.FieldbyName('INSSDECIMO_RES').AsFloat :=
        adoRescisao.FieldbyName('TOTDECIMO').AsFloat;

      // TObjRescisao(ListaRescisao.Objects[i]).DECIMO;
      adodemitidos.FieldbyName('FERIAS_RES').AsFloat :=
        adoRescisao.FieldbyName('FERIAS').AsFloat + adoRescisao.FieldbyName
        ('FERIASPROP').AsFloat + adoRescisao.FieldbyName('FERIASTERC').AsFloat;
      // TObjRescisao(ListaRescisao.Objects[i]).FERIAS +
      // TObjRescisao(ListaRescisao.Objects[i]).FERIASPROP +
      // TObjRescisao(ListaRescisao.Objects[i]).FERIASTERC;
      adodemitidos.FieldbyName('AVISO_RES').AsFloat :=
        adoRescisao.FieldbyName('AVISOINDZ').AsFloat + adoRescisao.FieldbyName
        ('AVISODEC').AsFloat;
      // TObjRescisao(ListaRescisao.Objects[i]).AVISOINDZ +
      // TObjRescisao(ListaRescisao.Objects[i]).AVISODEC;
      adodemitidos.FieldbyName('MULTA_RES').AsFloat :=
        adoRescisao.FieldbyName('MULTAFGTS').AsFloat;
      // TObjRescisao(ListaRescisao.Objects[i]).MULTAFGTS;
      adodemitidos.Post;
      adoRescisao.next;
    end;

  messeguinte := UltimoDiaMes(dtData1.Date)+1;
  adoRescisao := DevolveQuery
    ('SELECT * FROM RESCISAO WHERE SUBSTR(DTOS(DEMI),1,8) >= ''' +
    FormatDateTime('yyyymmdd', messeguinte) + ''' AND ' +
    ' SUBSTR(DTOS(DEMI),1,8) <= ''' +
     FormatDateTime('yyyymmdd', messeguinte+6) + ''' '

     , dmadofinan.PATH_TRABALHO,
    '', adoRescisao);

    while not adoRescisao.eof do

    begin

      if (adoRescisao.FieldbyName('TIPODEMI').asString <> 'I1') and
         (adoRescisao.FieldbyName('TIPODEMI').asString <> 'I3')
         then
      begin
        adoRescisao.Next;
        continue;
      end;

      adodemitidos.Insert;
      adodemitidos.FieldbyName('COD_RES').asString :=
        adoRescisao.FieldbyName('TRAB').asString;
      adodemitidos.FieldbyName('TIPODEMI').asString :=
        adoRescisao.FieldbyName('TIPODEMI').asString;

      adodemitidos.FieldbyName('SALBRUTO_RES').AsFloat :=
        adoRescisao.FieldbyName('SALARIO').AsFloat+
              AdoRescisao.FieldByName('VLRHORAS').asFloat + // (vlr_hxa e vlr_hxn)
              AdoRescisao.FieldByName('GRATIF').asFloat +
              AdoRescisao.FieldByName('VLRDOMINGO').asFloat;

      // TObjRescisao(ListaRescisao.Objects[i]).SALARIO +
      // TObjRescisao(ListaRescisao.Objects[i]).GRATIF +
      // TObjRescisao(ListaRescisao.Objects[i]).VLRHORAS +
      // TObjRescisao(ListaRescisao.Objects[i]).VLRDOMINGOS;

      adodemitidos.FieldbyName('DECIMO_RES').AsFloat :=
        adoRescisao.FieldbyName('TOTDECIMO').AsFloat;
      // TObjRescisao(ListaRescisao.Objects[i]).DECIMO;
      adodemitidos.FieldbyName('FERIAS_RES').AsFloat :=
        adoRescisao.FieldbyName('FERIAS').AsFloat + adoRescisao.FieldbyName
        ('FERIASPROP').AsFloat + adoRescisao.FieldbyName('FERIASTERC').AsFloat;
      // TObjRescisao(ListaRescisao.Objects[i]).FERIAS +
      // TObjRescisao(ListaRescisao.Objects[i]).FERIASPROP +
      // TObjRescisao(ListaRescisao.Objects[i]).FERIASTERC;
      adodemitidos.FieldbyName('AVISO_RES').AsFloat :=
        adoRescisao.FieldbyName('AVISOINDZ').AsFloat + adoRescisao.FieldbyName
        ('AVISODEC').AsFloat;
      // TObjRescisao(ListaRescisao.Objects[i]).AVISOINDZ +
      // TObjRescisao(ListaRescisao.Objects[i]).AVISODEC;
      adodemitidos.FieldbyName('MULTA_RES').AsFloat :=
        adoRescisao.FieldbyName('MULTAFGTS').AsFloat;
      // TObjRescisao(ListaRescisao.Objects[i]).MULTAFGTS;
      adodemitidos.Post;
      adoRescisao.next;
    end;

  adodemitidos.First;
  adoRescisao.Destroy;

end;


end.
