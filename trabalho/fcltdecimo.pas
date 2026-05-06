unit fcltdecimo;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Db, StdCtrls, ComCtrls, Grids, DBGrids, ExtCtrls,
  // Funcoes, NTable1, DbTables,
  Buttons, OleServer, variants, // funcoes_trab,
  ExcelXP, WordXP, //DBfuncoes,
  ntableAdo,  funcoes_check,
  ADODB, funcoes_server, DBXJSON, funcoes_uti, funcoes_conversao, Vcl.ExtDlgs,
  funcoes_trab_cliente, System.DateUtils, funcoes_NovoSelecao, Vcl.Menus;

type
  TfrmDecimo = class(TForm)
    Panel1: TPanel;
    DBGrid1: TDBGrid;
    Panel2: TPanel;
    btnCalcule: TButton;
    dsDecimo: TDataSource;
    SBExporta: TSpeedButton;
    sbFinan: TSpeedButton;
    sbExcel: TSpeedButton;
    SaveDialog1: TSaveDialog;
    sbNovo: TSpeedButton;
    dsCadastro: TDataSource;
    lbDataDiferente: TLabel;
    Label1: TLabel;
    spExportaBB: TSpeedButton;
    SaveDialog2: TSaveDialog;
    ScrollBox1: TScrollBox;
    sbtotal: TStatusBar;
    DBGCadastro: TDBGrid;
    MainMenu1: TMainMenu;
    Label2: TLabel;
    lbGPS: TLabel;
    procedure MudeFiltro1;
    procedure tblDecimoValide(Sender: TField);

    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    // procedure CalculeCampos(DataSet: TDataSet);
    procedure btnCalculeClick(Sender: TObject);
    procedure tblDecimoTipoSetText(Sender: TField; const Text: String);
    procedure tblDecimoTipoGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure SBExportaClick(Sender: TObject);
    procedure sbFinanClick(Sender: TObject);
    procedure sbExcelClick(Sender: TObject);
    procedure sbNovoClick(Sender: TObject);

    procedure tblDecimoBeforeDelete(DataSet: TDataSet);
    procedure tblDecimoAfterDelete(DataSet: TDataSet);

    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure DBGCadastroDrawColumnCell(Sender: TObject; const Rect: TRect;
      DataCol: Integer; Column: TColumn; State: TGridDrawState);
    procedure spExportaBBClick(Sender: TObject);

    // procedure btnAdicionaClick(Sender: TObject);

    private
      FNome: TField;
      FField: Array [0 .. 2] of TField;
      adoCltDecimo, adocltCad, adoAdiantDecimo, adopadraocltcad,
        adomov_pagos: TAdoDataSet;

      ttipo: string;
      WordApplication1 : TwordApplication;
      ExcelApplication1 : TExcelApplication;

      procedure tblLancado(Sender: TField; var Text: String;
        DisplayText: Boolean);
      procedure MudeDetalhe(DataSet: TDataSet);
      function InclusaoNoBrowse(DataSet: TDataSet): TAdoDataSet;
      function ConstruaCltCad(DataSet: TDataSet): TAdoDataSet;

      { Private declarations }
    public
      oFiltro, oCadastro: TAdoFiltroEspecial;
      DataMes, Inicio, Fim: TDateTime;

      TipoCalc: Boolean;
      Alfabetica: Boolean;
      ListaAdiant: TStrings;
      oAtualFolha: TAtualizaFolha_Cliente;

      { Public declarations }
  end;

  TAdiantObj = class(TObject)
    Adiant: double;
    Fgts: double;
  end;

  TREgServico = class(TObject)
    SETOR: string;
    CENTRO: string;
    QUADRA: string;
    NUMMOD: string;
    CODSER: string;
    SALARIO: double;
    Fgts: double;
    FERIAS: double;
    DECIMO: double;
    EDUC: double;
    TERC: double;
    SALFAM: double;
    INSS: double;
    CUSTOTOT: double;
    QUANT: double;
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
    FI_1_2_3: Integer;
    FI_5_6_7: Integer;
    DOMINGO_TRAB: Boolean;
    REMUN: Boolean;
    EmFerias: Boolean;
    DomingoTrab_Anterior: Boolean;
    FI_Anterior: Boolean;
    CODCAD, NOMECAD, SETOR: string;
    SALBASE: double;
    ADMI, ULT_ATUAL: TDateTime;
    // ListaReg : TStrings;
  end;

const
  modelo_Padrao = 'ENCARGOS PAGOS';
  Servico_Padrao1 = 'DECIMO TERCEIRO PAGO';
  Servico_Padrao2 = 'FGTS S/ DECIMO TERCEIRO';

var
  frmDecimo: TfrmDecimo;

implementation

uses fFiltroPgrc, ffiltrofinan, u_dmadofinan, fseldecimo;

{$R *.DFM}

procedure TfrmDecimo.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  inherited;
  Action := CAFree;
end;

procedure TfrmDecimo.FormCreate(Sender: TObject);
var
  datastring: string;
  adopesq: TAdoDataSet;
  i, ind: Integer;

  data1, tAquis_fim: TDateTime;
  Ano, Mes, DIA: word;
begin
  // lbDataDiferente.Color := clLime;

    WordApplication1 := TwordApplication.Create(self);
    ExcelApplication1 := TExcelApplication.Create(self);



  DataMes := frmseldecimo.dtData1.DateTime;
  lbGPS.Visible := false;
  DecodeDate(DataMes, Ano, Mes, DIA);
  Inicio := EncodeDate(Ano, 01, 01); // frmseldecimo.dtInicio.DateTime;
  Fim := DataMes;

  adomov_pagos := TAdoDataSet.Create(self);
  adomov_pagos := DevolveQuery
    ('SELECT id, data, valor, debito, credito, doc, hist,  forn,' +
    ' doc_fisc, emissor, data_emi, mov_id, outro_id FROM MOV_FIN ' +
    ' WHERE   (substr(dtos(data_emi), 1, 4) = ''' + FormatDateTime('YYYY',
    DataMes) + ''')  AND (substr(doc_fisc, 1, 8) = ''SIST_DEC'') ' +
    'AND (alltrim(debito) = ''PROV # DECIMO'') ', dmadofinan.PATH_ESCRITOR, '',
    adomov_pagos);

  if frmseldecimo.rbSaldo.Checked = true then
    TipoCalc := true
  else
    TipoCalc := false;

  oFiltro := TAdoFiltroEspecial.Create(self);
  oCadastro := TAdoFiltroEspecial.Create(self);

  adocltCad := TAdoDataSet.Create(self);
  adoCltDecimo := TAdoDataSet.Create(self);
  adopesq := TAdoDataSet.Create(self);
  adopadraocltcad := TAdoDataSet.Create(self);

  adoAdiantDecimo := TAdoDataSet.Create(self);
  adopadraocltcad := DevolveQuery
    ('SElect CODCAD,NOMECAD,GLECAD,SETOR,ADMI,DEMI,SALBASE,' +
    'MENSALISTA,NASC,conta1,banco1,agencia1,cpf,end_rua,end_cid,end_uf,end_cep   from cltcad where id = 0',
    dmadofinan.PATH_TRABALHO, '', adopadraocltcad);

  adocltCad := ConstruaCltCad(adopadraocltcad);

  with oCadastro do
    oTable := adocltCad; // Name := 'tbl1Decimo';

  oCadastro.oTable.BeforeDelete := tblDecimoBeforeDelete;

  (adocltCad.FieldByName('TIPO2') as TStringField).OnSetText :=
    tblDecimoTipoSetText;
  (adocltCad.FieldByName('TIPO2') as TStringField).OnGetText :=
    tblDecimoTipoGetText;
  (adocltCad.FieldByName('TIPO2') as TStringField).OnValidate :=
    tblDecimoValide;

  dsCadastro.DataSet := oCadastro.oTable;

  DBGCadastro.DataSource := dsCadastro;

  DBGCadastro.Columns.Clear;

  DBGCadastro.Columns.Add.Field := dsCadastro.DataSet.FieldByName('Lancado');
  DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Title.Caption
    := 'Transf';

  DBGCadastro.Columns.Add.Field := dsCadastro.DataSet.FieldByName('Pago');
  DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Title.Caption
    := 'Pago';

  DBGCadastro.Columns.Add.Field := dsCadastro.DataSet.FieldByName('CODCAD');
  DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Title.Caption
    := 'Codigo';
  DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Width := 6 * 6;
  DBGCadastro.Columns.Add.Field := dsCadastro.DataSet.FieldByName('NOMECAD');
  DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Title.Caption
    := 'Nome ';
  DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Width := 6 * 35;
  DBGCadastro.Columns.Add.Field := dsCadastro.DataSet.FieldByName('SETOR');
  DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Title.Caption
    := 'Setor';
  DBGCadastro.Columns.Add.Field := dsCadastro.DataSet.FieldByName('DATA');
  DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Title.Caption :=
    'Pagamento';
  DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Width := 6 * 10;

  DBGCadastro.Columns.Add.Field := dsCadastro.DataSet.FieldByName('TIPO2');
  DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Title.Caption :=
    'Cálculo';
  DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Width := 6 * 7;
  DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].PickList.Add
    ('Média');
  DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].PickList.Add
    ('Base ');

  if TipoCalc = true then
    begin
      DBGCadastro.Columns.Add.Field := dsCadastro.DataSet.FieldByName('VLR');
      DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Title.Caption :=
        'Vlr Decimo';
      // TBCDField(dsCadastro.DataSet.FieldByName('VLR')).DisplayFormat :=
      // '#,###,##0.00';
      DBGCadastro.Columns.Add.Field := dsCadastro.DataSet.FieldByName('FGTS');
      DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Title.Caption
        := 'Fgts';

      DBGCadastro.Columns.Add.Field := dsCadastro.DataSet.FieldByName
        ('ADIANTVLR');
      DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Title.Caption :=
        'Adiantam.';

      DBGCadastro.Columns.Add.Field := dsCadastro.DataSet.FieldByName('INSS');
      DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Title.Caption
        := 'INSS';

      DBGCadastro.Columns.Add.Field := dsCadastro.DataSet.FieldByName
        ('SALDOVLR');
      DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Title.Caption :=
        'Liquido';

      DBGCadastro.Columns.Add.Field := dsCadastro.DataSet.FieldByName('EDUC');
      DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Title.Caption
        := 'Educ';
      DBGCadastro.Columns.Add.Field := dsCadastro.DataSet.FieldByName('TERC');
      DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Title.Caption
        := 'Terc';

      DBGCadastro.Columns.Add.Field := dsCadastro.DataSet.FieldByName
        ('IRFONTE');
      DBGCadastro.Columns.Items[DBGCadastro.Columns.Count - 1].Title.Caption :=
        'IRFonte';

      ttipo := '';
    end
  else
    begin
      DBGCadastro.Columns.Add.Field := dsCadastro.DataSet.FieldByName('VLR');
      DBGCadastro.Columns.Add.Field := dsCadastro.DataSet.FieldByName('FGTS');
      ttipo := 'A';
    end;

  oCadastro.sbtotal := sbtotal;
  oCadastro.Campos.AddValores('Lancado', 'Lancado', 5, false, 0);
  oCadastro.Campos.AddValores('Pago', 'Pago', 5, false, 0);
  oCadastro.Campos.AddValores('CODCAD', 'Codigo', 6, false, 0);
  oCadastro.Campos.AddValores('NOMECAD', 'Nome', 35, false, 0);
  oCadastro.Campos.AddValores('SETOR', 'Setor', 5, false, 0);
  oCadastro.Campos.AddValores('DATA', 'Data Pag', 10, false, 0);
  oCadastro.Campos.AddValores('TIPO2', 'Calculo', 7, false, 0);
  oCadastro.Campos.AddValores('VLR', 'Valor', 12, true, 0);
  oCadastro.Campos.AddValores('FGTS', 'Fgts', 12, true, 0);
  if ttipo = '' then
    begin
      oCadastro.Campos.AddValores('ADIANTVLR', '', 12, true, 0);
      oCadastro.Campos.AddValores('INSS', '', 12, true, 0);
      oCadastro.Campos.AddValores('SALDOVLR', '', 12, true, 0);
      oCadastro.Campos.AddValores('EDUC', '', 12, true, 0);
      oCadastro.Campos.AddValores('TERC', '', 12, true, 0);
      oCadastro.Campos.AddValores('IRFONTE', '', 12, true, 0);

    end;
  oCadastro.DbGrid := DBGCadastro;
  // oCadastro.ConfigureDBGrid;

  sbtotal.Visible := false;
  // if sbTotal <> nil then
  // begin
  sbtotal.Width := 0; // 14;
  sbtotal.Panels.Clear;
  // sbTotal.Font.Charset := DBGCadastro.Font.Charset;
  // end;

  for i := 0 to DBGCadastro.Columns.Count - 1 do
    begin
      if DBGCadastro.Columns[i].Visible then
        begin
          // DBGCadastro.width := DBGCadastro.width + DBGCadastro.Columns[i].Width+2;
          if sbtotal <> nil then
            begin
              sbtotal.Panels.Add;
              sbtotal.Panels.Items[sbtotal.Panels.Count - 1].Width :=
                DBGCadastro.Columns[i].Width + 1;
              sbtotal.Width := sbtotal.Width + DBGCadastro.Columns[i].Width + 1;
              ind := oCadastro.Campos.IndexOf(DBGCadastro.Columns[i].FieldName);
              if ind <> -1 then
                if oCadastro.Campos.Soma[ind] then
                  begin
                    sbtotal.Panels.Items[sbtotal.Panels.Count - 1].Bevel :=
                      pbLowered;
                    sbtotal.Panels.Items[sbtotal.Panels.Count - 1].Alignment :=
                      taRightJustify;
                  end
                else
                  sbtotal.Panels.Items[sbtotal.Panels.Count - 1].Bevel
                    := pbNone;
            end;
        end;
    end;
  if sbtotal <> nil then
    begin
      sbtotal.Top := DBGCadastro.Top + DBGCadastro.Height + 2;
      sbtotal.Left := 16 + DBGCadastro.Left;
    end;

  adoCltDecimo := TAdoDataSet.Create(self);


  // crie detalhe....

  adopesq := DevolveQuery('SElect * from cltdecim where id = 0',
    dmadofinan.PATH_TRABALHO, '', adopesq);

  for i := 0 to adopesq.FieldDefs.Count - 1 do
    begin
      adoCltDecimo.FieldDefs.Add(
          adopesq.FieldDefs[i].Name,
          adopesq.FieldDefs[i].DataType,
          adopesq.FieldDefs[i].Size);
    end;
  adoCltDecimo.CreateDataSet;

  with oFiltro do
    begin
      oTable := adoCltDecimo;
    end;
  dsDecimo.DataSet := oFiltro.oTable;
  DBGrid1.DataSource := dsDecimo;

  // (adoCltDecimo.FieldByName('AQUIS_FIM') as TDateField).DisplayFormat :=
  // '99/99/9999;1; ';
  // (adoCltDecimo.FieldByName('AQUIS_FIM') as TDateField).DisplayFormat :=
  // '99/99/9999;1; ';

  TBCDField(adoCltDecimo.FieldByName('SALBASE')).DisplayFormat :=
    '#,###,##0.00';

  TBCDField(adoCltDecimo.FieldByName('MEDIA')).DisplayFormat := '#,###,##0.00';
  TBCDField(adoCltDecimo.FieldByName('FGTS')).DisplayFormat := '#,###,##0.00';

  (adoCltDecimo.FieldByName('TIPO2') as TStringField).OnSetText :=
    tblDecimoTipoSetText;
  (adoCltDecimo.FieldByName('TIPO2') as TStringField).OnGetText :=
    tblDecimoTipoGetText;
  (adoCltDecimo.FieldByName('TIPO2') as TStringField).OnValidate :=
    tblDecimoValide;

  TBCDField(adoCltDecimo.FieldByName('VLR')).EditFormat := '#,###,##0.00';
  TBCDField(adoCltDecimo.FieldByName('VLR')).DisplayFormat := '#,###,##0.00';

  DBGrid1.Columns.Clear;
  DBGrid1.Columns.Add.Field := dsDecimo.DataSet.FieldByName('Data');
  DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Title.Caption := 'Pagamento';
  DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Width := 6 * 10;

  DBGrid1.Columns.Add.Field := dsDecimo.DataSet.FieldByName('AQUIS_INI');
  DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Title.Caption :=
    'Aquis.(ini)';
  DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Width := 6 * 10;

  DBGrid1.Columns.Add.Field := dsDecimo.DataSet.FieldByName('AQUIS_FIM');
  DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Title.Caption :=
    'Aquis.(fim)';
  DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Width := 6 * 10;

  DBGrid1.Columns.Add.Field := dsDecimo.DataSet.FieldByName('SALBASE');
  DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Title.Caption :=
    'Salário Base';
  DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Width := 6 * 13;

  DBGrid1.Columns.Add.Field := dsDecimo.DataSet.FieldByName('MEDIA');
  DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Title.Caption :=
    'Média Salários';
  DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Width := 6 * 13;

  // dsDecimo.DataSet.FieldByName('TIPO2').DefaultExpression := 'M';
  DBGrid1.Columns.Add.Field := dsDecimo.DataSet.FieldByName('TIPO2');
  DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Title.Caption := 'Cálculo';
  DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Width := 6 * 7;
  DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].PickList.Add('Base ');
  DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].PickList.Add('Média');

  DBGrid1.Columns.Add.Field := dsDecimo.DataSet.FieldByName('Vlr');
  DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Title.Caption :=
    'Remun. Decimo';
  DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Width := 6 * 13;

  DBGrid1.Columns.Add.Field := dsDecimo.DataSet.FieldByName('Fgts');
  DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Title.Caption := 'FGTS';
  DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Width := 6 * 13;

  if TipoCalc = true then
    begin
      DBGrid1.Columns.Add.Field := dsDecimo.DataSet.FieldByName('Inss');
      DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Title.Caption := 'Inss ';
      DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Width := 6 * 13;

      DBGrid1.Columns.Add.Field := dsDecimo.DataSet.FieldByName('Terc');
      DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Title.Caption :=
        'Terceiros';
      DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Width := 6 * 13;

      DBGrid1.Columns.Add.Field := dsDecimo.DataSet.FieldByName('Educ');
      DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Title.Caption :=
        'S.Educação';
      DBGrid1.Columns.Items[DBGrid1.Columns.Count - 1].Width := 6 * 13;
    end;

  // DBGrid1.Columns.Items[1].Title.Caption := 'Nome do Trabalhador';
  // DBGrid1.Columns.Items[1].Width := 6 * 35;

  { if TipoCalc = true then
    begin
    DBGrid1.Columns.Items[11].Title.Caption := 'Adiantamento';
    DBGrid1.Columns.Items[11].Width := 6 * 13;

    DBGrid1.Columns.Items[12].Title.Caption := 'Liquido';
    DBGrid1.Columns.Items[12].Width := 6 * 13;
    end; }
  MudeFiltro1;
  adopesq.Destroy;
end;

procedure TfrmDecimo.FormDestroy(Sender: TObject);
var
  cRet: Cardinal;
begin
  WordApplication1.Destroy;
  ExcelApplication1.Destroy;

  adoCltDecimo.Destroy;

  adocltCad.Destroy;
  adoAdiantDecimo.Destroy;
  adomov_pagos.Destroy;
  oFiltro.Destroy;
  ListaAdiant.Free;

end;

function TfrmDecimo.ConstruaCltCad(DataSet: TDataSet): TAdoDataSet;
var
  // adopesq:TAdoDataSet;
  i: Integer;
begin
  adocltCad := TAdoDataSet.Create(self);
  for i := 0 to DataSet.FieldDefs.Count - 1 do
    begin
      adocltCad.FieldDefs.Add(
          DataSet.FieldDefs[i].Name,
          DataSet.FieldDefs[i].DataType,
          DataSet.FieldDefs[i].Size);

    end;
  // acrescentei ID para permitir a exclusao...
  with adocltCad.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;

  if not TipoCalc = true then
    begin
      with adocltCad.FieldDefs.AddFieldDef do
        begin
          Name := 'Vlr';
          DataType := ftBCD;
        end;
      with adocltCad.FieldDefs.AddFieldDef do
        begin
          Name := 'fgts';
          DataType := ftBCD;
        end;

    end
  else
    begin
      with adocltCad.FieldDefs.AddFieldDef do
        begin
          Name := 'Vlr';
          DataType := ftBCD;
        end;
      with adocltCad.FieldDefs.AddFieldDef do
        begin
          Name := 'Fgts';
          DataType := ftBCD;
        end;
      with adocltCad.FieldDefs.AddFieldDef do
        begin
          Name := 'Inss';
          DataType := ftBCD;
        end;
      with adocltCad.FieldDefs.AddFieldDef do
        begin
          Name := 'AdiantVlr';
          DataType := ftBCD;
        end;
      with adocltCad.FieldDefs.AddFieldDef do
        begin
          Name := 'AdiantFgts';
          DataType := ftBCD;
        end;
      with adocltCad.FieldDefs.AddFieldDef do
        begin
          Name := 'AdiantInss';
          DataType := ftBCD;
        end;
      with adocltCad.FieldDefs.AddFieldDef do
        begin
          Name := 'SaldoVlr';
          DataType := ftBCD;
        end;
      with adocltCad.FieldDefs.AddFieldDef do
        begin
          Name := 'SaldoFgts';
          DataType := ftBCD;
        end;
      with adocltCad.FieldDefs.AddFieldDef do
        begin
          Name := 'SaldoInss';
          DataType := ftBCD;
        end;
      with adocltCad.FieldDefs.AddFieldDef do
        begin
          Name := 'Terc';
          DataType := ftBCD;
        end;
      with adocltCad.FieldDefs.AddFieldDef do
        begin
          Name := 'Educ';
          DataType := ftBCD;
        end;
      with adocltCad.FieldDefs.AddFieldDef do
        begin
          Name := 'IRFONTE';
          DataType := ftBCD;
        end;
      with adocltCad.FieldDefs.AddFieldDef do
        begin
          Name := 'NPER_DEC';
          DataType := ftInteger;
        end;
      with adocltCad.FieldDefs.AddFieldDef do
        begin
          Name := 'OBS';
          DataType := ftString;
          Size := 60;
        end;

    end;
  with adocltCad.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
  with adocltCad.FieldDefs.AddFieldDef do
    begin
      Name := 'Lancado';
      DataType := ftBoolean;
    end;
  with adocltCad.FieldDefs.AddFieldDef do
    begin
      Name := 'Pago';
      DataType := ftBoolean;
    end;
  with adocltCad.FieldDefs.AddFieldDef do
    begin
      Name := 'Tipo2';
      DataType := ftString;
      Size := 1;
    end;

  adocltCad.CreateDataSet;

  (adocltCad.FieldByName('TIPO2') as TStringField).OnSetText :=
    tblDecimoTipoSetText;
  (adocltCad.FieldByName('TIPO2') as TStringField).OnGetText :=
    tblDecimoTipoGetText;
  (adocltCad.FieldByName('TIPO2') as TStringField).OnValidate :=
    tblDecimoValide;

  if TipoCalc = true then
    begin
      TBCDField(adocltCad.FieldByName('VLR')).DisplayFormat := '#,###,##0.00';
      TBCDField(adocltCad.FieldByName('FGTS')).DisplayFormat := '#,###,##0.00';
      TBCDField(adocltCad.FieldByName('ADIANTVLR')).DisplayFormat :=
        '#,###,##0.00';
      TBCDField(adocltCad.FieldByName('INSS')).DisplayFormat := '#,###,##0.00';
      TBCDField(adocltCad.FieldByName('SALDOVLR')).DisplayFormat :=
        '#,###,##0.00';
      TBCDField(adocltCad.FieldByName('EDUC')).DisplayFormat := '##,##0.00';
      TBCDField(adocltCad.FieldByName('TERC')).DisplayFormat := '##,##0.00';
      TBCDField(adocltCad.FieldByName('IRFONTE')).DisplayFormat := '##,##0.00';
    end
  else
    begin
      TBCDField(adocltCad.FieldByName('FGTS')).DisplayFormat := '#,###,##0.00';
      TBCDField(adocltCad.FieldByName('VLR')).DisplayFormat := '#,###,##0.00';
    end;
  adocltCad.FieldByName('Pago').OnGetText := tblLancado;
  adocltCad.FieldByName('Lancado').OnGetText := tblLancado;
  result := adocltCad;
end;

procedure TfrmDecimo.DBGCadastroDrawColumnCell(Sender: TObject;
  const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
begin
  with (Sender as TDBGrid).Canvas do
    begin
      if trim(FormatDateTime('YYYYMM', (Sender as TDBGrid)
        .DataSource.DataSet.FieldByName('DATA').asDateTime)) = '189912' then
        begin
          Brush.Color := clAqua; // clBlue;//HighLightText;
          (Sender as TDBGrid).DefaultDrawColumnCell(Rect, DataCol,
            Column, State);
        end
      else if FormatDateTime('YYYYMM', (Sender as TDBGrid)
        .DataSource.DataSet.FieldByName('DATA').asDateTime) <>
        FormatDateTime('YYYYMM', DataMes) then
        begin
          Brush.Color := clInactiveCaption;
          // clMedGray;//clWebLightYellow;//clYellow;
          (Sender as TDBGrid).DefaultDrawColumnCell(Rect, DataCol,
            Column, State);
        end;

    end;

end;

procedure TfrmDecimo.MudeFiltro1;
var
  data1, tAquis_fim: TDateTime;
  Ano, Mes, DIA: word;
  str, datastring, tcampo: string;
  adoSdoDecimo: TAdoDataSet;
  i: Integer;
begin
  DecodeDate(DataMes, Ano, Mes, DIA);
  DIA := 1;
  Mes := 1;
  data1 := EncodeDate(Ano, Mes, DIA);
  tAquis_fim := EncodeDate(Ano, 12, 31);
  // ListaAdiant.Clear;

  oCadastro.oTable.AfterScroll := nil;

  with oCadastro do
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;

  str := 'SElect * from cltdecim where  (alltrim(TIPO) = ''' + ttipo + ''' )' +
    ' AND (SUBSTR(DTOS(AQUIS_FIM),1,4) = ''' + FormatDateTime('yyyy',
    DataMes) + ''') ';

  oFiltro.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    oFiltro.oTable);

  if TipoCalc then
    begin
      str := 'SElect COD,SUM(VLR) VLR,SUM(FGTS) FGTS,SUM(INSS) INSS from cltdecim where  (TIPO = ''A'' )'
        + ' AND (SUBSTR(DTOS(AQUIS_FIM),1,4) = ''' + FormatDateTime('yyyy',
        DataMes) + ''') ' + ' GROUP BY COD';
      adoAdiantDecimo := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
        adoAdiantDecimo);

    end;
                // alterado para que o demitido não apareça na listagem
  datastring := '  (alltrim(dtos(admi)) <> '''') AND  ' + ' ( ADMI < CTOD(''' +
    FormatDateTime('mm/dd/yyyy', DataMes) + ''') ) ' +
    ' AND (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
    + '  (substr(dtos(cltcad.demi), 1, 8) > ''' + FormatDateTime('yyyymmdd',
    DataMes) + ''')) ';

  adoSdoDecimo := TAdoDataSet.Create(self);

  adoSdoDecimo := DevolveQuery
    ('SElect CLTCAD.CODCAD,CLTCAD.NOMECAD,CLTCAD.GLECAD,CLTCAD.SETOR,' +
    ' CLTCAD.ADMI,CLTCAD.DEMI,CLTCAD.NASC,CLTCAD.SALBASE,' +
    'CLTCAD.CONTA1,CLTCAD.BANCO1,CLTCAD.AGENCIA1,CLTCAD.CPF,CLTCAD.END_RUA,CLTCAD.END_CID,CLTCAD.END_UF,CLTCAD.END_CEP,'
    + 'CLTCAD.MENSALISTA,cltdecim.DATA  ,cltdecim.ID,cltdecim.TIPO2  ,cltdecim.VLR as VLR,cltdecim.FGTS as FGTS,'
    + ' cltdecim.INSS as INSS,' + ' cltdecim.EDUC as EDUC, ' +
    ' cltdecim.TERC as TERC, cltdecim.IRFONTE as IRFONTE,NPER_DEC,Obs ' +
    ' from cltdecim,cltcad where (cltcad.codcad = cltdecim.cod) and ' +
    datastring + ' AND (alltrim(cltdecim.TIPO) = ''' + trim(ttipo) + ''' )' +
    ' AND (SUBSTR(DTOS(AQUIS_FIM),1,4) = ''' + FormatDateTime('yyyy', DataMes) +
    ''')  ' + ' order by NOMECAD ', dmadofinan.PATH_TRABALHO, '', adoSdoDecimo);
  oCadastro.oTable.DisableControls;
  oCadastro.oTable := ConstruaCltCad(adopadraocltcad);
  if not TipoCalc then
    begin
      while not adoSdoDecimo.Eof do
        begin
          oCadastro.oTable.insert;
          for i := 0 to adoSdoDecimo.FieldCount - 1 do
            begin
              if (oCadastro.oTable.FieldDefs.IndexOf(adoSdoDecimo.Fields[i]
                .DisplayName) < 0) then
                continue;
              if (adoSdoDecimo.Fields[i].FieldKind = fkdata) then
                oCadastro.oTable.FieldByName(adoSdoDecimo.Fields[i].DisplayName)
                  .Value := adoSdoDecimo.Fields[i].Value;
            end;
          adoSdoDecimo.Next;
        end;
      dsCadastro.DataSet := oCadastro.oTable;
    end
  else
    begin
      while not adoSdoDecimo.Eof do
        begin
          oCadastro.oTable.insert;
          for i := 0 to adoSdoDecimo.FieldCount - 1 do
            begin
              if (oCadastro.oTable.FieldDefs.IndexOf(adoSdoDecimo.Fields[i]
                .DisplayName) < 0) then
                continue;
              if (adoSdoDecimo.Fields[i].FieldKind = fkdata) then
                oCadastro.oTable.FieldByName(adoSdoDecimo.Fields[i].DisplayName)
                  .Value := adoSdoDecimo.Fields[i].Value;
            end;
          adoAdiantDecimo.Filter := 'COD = ''' + oCadastro.oTable.FieldByName
            ('CODCAD').AsString + '''';
          adoAdiantDecimo.Filtered := true;
          while not adoAdiantDecimo.Eof do
            begin
              oCadastro.oTable.FieldByName('ADIANTVLR').AsFloat :=
                oCadastro.oTable.FieldByName('ADIANTVLR').AsFloat +
                adoAdiantDecimo.FieldByName('VLR').AsFloat;
              adoAdiantDecimo.Next;
            end;
          oCadastro.oTable.FieldByName('SALDOVLR').AsFloat :=
            oCadastro.oTable.FieldByName('VLR').AsFloat -
            (oCadastro.oTable.FieldByName('INSS').AsFloat +
            oCadastro.oTable.FieldByName('IRFONTE').AsFloat +
            oCadastro.oTable.FieldByName('ADIANTVLR').AsFloat);
          oCadastro.oTable.Post;
          adoSdoDecimo.Next;
        end;
      dsCadastro.DataSet := oCadastro.oTable;
      // adoSdoDecimo.First;
    end;

  with oCadastro.oTable do
    begin
      first;
      while not Eof do
        begin
          Funcaosoma(oCadastro.Campos, oCadastro.oTable, false);
          adomov_pagos.Filter := 'FORN = ''' + FieldByName('NOMECAD')
            .AsString + '''';
          adomov_pagos.Filtered := true;
          if (adomov_pagos.RecordCount > 0) then
            begin
              if (ttipo = 'A') then
                tcampo := 'VLR'
              else
                tcampo := 'SALDOVLR';
              while not adomov_pagos.Eof do
                begin
                  if (adomov_pagos.FieldByName('VALOR').AsFloat = FieldByName
                    (tcampo).AsFloat) and
                    (adomov_pagos.FieldByName('DATA_EMI')
                    .asDateTime = FieldByName('DATA').asDateTime) then
                    begin
                      edit;
                      FieldByName('lancado').AsBoolean := true;
                      if (copy(adomov_pagos.FieldByName('CREDITO').AsString, 1,
                        2) <> '00') and
                        (trim(copy(adomov_pagos.FieldByName('CREDITO').AsString,
                        1, 2)) <> '') then
                        FieldByName('pago').AsBoolean := true;
                      Post;
                    end;
                  adomov_pagos.Next;
                end;

            end;
          Next;
        end;
    end;
  oCadastro.oTable.BeforeDelete := tblDecimoBeforeDelete;
  // oCadastro.oTable.BeforeDelete :=  tblDecimoAfterDelete;
  oCadastro.oTable.AfterScroll := MudeDetalhe;
  //
  oCadastro.sbtotal.Visible := true;
  oCadastro.ColocaTotal;

  if TipoCalc = true then
    begin
      lbGPS.Caption := 'GPS:' + Floattostr(oCadastro.Campos.Total[10] +
        oCadastro.Campos.Total[12] + oCadastro.Campos.Total[13]);
      lbGPS.Visible := true;
    end
  else
    lbGPS.Visible := false;

  oCadastro.oTable.first;
  oCadastro.oTable.EnableControls;
  DBGCadastro.Refresh;
end;

procedure TfrmDecimo.MudeDetalhe(DataSet: TDataSet);
var
  str: string;
begin
  oFiltro.oTable.DisableControls;

  oFiltro.oTable.Filter := 'cod = ''' + DataSet.FieldByName('CODCAD')
    .AsString + ''' ';

  oFiltro.oTable.Filtered := true;

  oFiltro.oTable.EnableControls;

end;

{
  procedure TfrmDecimo.CalculeCampos(DataSet: TDataSet);
  var
  tbase: double;
  indice: INTEGER;
  // OAdiant: TAdiantObj;
  begin
  if not(DataSet.State in [dsEdit, dsInsert]) then
  begin
  with DataSet do
  begin
  if FieldByName('VLR').isnull then
  exit;
  adoAdiantDecimo.Filter := 'cod = ''' + DataSet.FieldByName('CODCAD')
  .AsString + ''' ';
  adoAdiantDecimo.Filtered := true;
  if adoAdiantDecimo.RecordCount > 0 then
  begin
  FieldByName('cADIANT').Value := adoAdiantDecimo.FieldByName
  ('VLR').AsFloat;
  FieldByName('cLIQuido').Value :=
  (FieldByName('VLR').AsFloat - adoAdiantDecimo.FieldByName('VLR')
  .AsFloat - FieldByName('INSS').AsFloat);
  end
  else
  begin
  FieldByName('cADIANT').Value := 0;
  FieldByName('cLIQuido').Value :=
  (FieldByName('VLR').AsFloat - FieldByName('INSS').AsFloat);
  end;
  end;
  end;
  end;
}
procedure TfrmDecimo.btnCalculeClick(Sender: TObject);

var
  BMark, Bmark2: TBytes;
  i, depende, numperiodo: Integer;
  tinicio, tfim, tdatateste, dataLimiteNovato: TDateTime;
  Ano, Mes, DIA, ano2, mes2, dia2: word;
  nper, nper_falta, provinss, faltasinss: double;
  indice: Integer;
  OAdiant: TAdiantObj;
  velhocursor: TCursor;
  menor, novato: Boolean;
  str, tcampo: string;
  adogravedecimo: TAdoDataSet;
  ProvisionaVlrINSS_NoAdiant: Boolean;
  tiniciosalmedio: TDateTime;
  TabelaFaltas, TabelaPeriodosAfastados: TAdoDataSet;
begin
  lbGPS.Visible := false;
  if oCadastro.oTable.RecordCount < 1 then
    exit;
  BMark := oCadastro.oTable.GetBookmark;
  oCadastro.oTable.DisableControls;
  oCadastro.oTable.AfterScroll := nil;
  //
  // oCadastro.oTable.Filter := '(DATA = #'+ FormatDateTime('dd/mm/yyyy',DATAMES)+'#) ';
  oCadastro.oTable.Filter := '(LANCADO = null) ' + ' AND (DATA >= #' +
    FormatDateTime('dd/mm/yyyy', PrimeiroDiaMes(DataMes)) + '#)' +
    ' AND (DATA <= #' + FormatDateTime('dd/mm/yyyy',
    UltimoDiaMes(DataMes)) + '#)';
  oCadastro.oTable.Filtered := true;
  if oCadastro.oTable.RecordCount < 1 then
    begin
      oCadastro.oTable.Filtered := false;
      oCadastro.oTable.AfterScroll := MudeDetalhe;
      oCadastro.oTable.GotoBookMark(BMark);
      oCadastro.oTable.EnableControls;
      Screen.Cursor := velhocursor;
      ShowMessage('Nenhum lançamento a transferir! Verifique no Financeiro!!!');
      exit;
    end;
  with oFiltro do
    begin
      oTable.DisableControls;
    end;

  velhocursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  adogravedecimo := TAdoDataSet.Create(self);
  adogravedecimo := DevolveQuery('SELECT * FROM CLTDECIM WHERE ' + ' (TIPO = '''
    + ttipo + ''') AND ' + ' (SUBSTR(DTOS(DATA),1,6) = ''' +
    FormatDateTime('yyyymm', DataMes) + ''') ', dmadofinan.PATH_TRABALHO, '',
    adogravedecimo);

  // alterado em 23.11.2021
  depende := 10;
  //depende := 12;
  if TipoCalc = true then
    depende := 12;

  DecodeDate(DataMes, Ano, Mes, DIA);
  tinicio := EncodeDate(Ano, 01, 01);
  tfim := EncodeDate(Ano, 12, 31);

   // Alterado em 23.11.2021
  //dataLimiteNovato := EncodeDate(Ano, 10, 31);
  dataLimiteNovato := EncodeDate(Ano, 12, 31);
  try
    with oCadastro do
      begin

        oTable.first;
        while not oTable.Eof do
          begin
            adogravedecimo.Filter := '(COD = ''' + oTable.FieldByName('CODCAD')
              .AsString + ''') ' + ' AND (DATA >= #' +
              FormatDateTime('dd/mm/yyyy', PrimeiroDiaMes(DataMes)) + '#)' +
              ' AND (DATA <= #' + FormatDateTime('dd/mm/yyyy',
              UltimoDiaMes(DataMes)) + '#)';
            adogravedecimo.Filtered := true;
     //       if (oTable.FieldByName('CODCAD').asString = '8769') then
       //         Bmark2 := adogravedecimo.GetBookmark;
            if (not TipoCalc) and (oTable.FieldByName('DEMI').AsFloat <> 0) and
              (oTable.FieldByName('DEMI').asDateTime <= UltimoDiaMes(DataMes))
            then
              begin
                if (adogravedecimo.RecordCount > 0) then
                  begin
                    DeleteRegistro(adogravedecimo, dmadofinan.PATH_TRABALHO,
                      'CLTDECIM');
                    adogravedecimo.Delete;
                    oTable.Delete;
                    continue
                  end;
              end;

            if (adogravedecimo.RecordCount > 0) then
              begin
                Bmark2 := adogravedecimo.GetBookmark;
                adogravedecimo.Filtered := false;
                adogravedecimo.GotoBookMark(Bmark2);
                adogravedecimo.edit;

              end
            else
              Begin
                adogravedecimo.Filtered := false;
                adogravedecimo.Append;

                adogravedecimo.FieldByName('COD').AsString :=
                  oCadastro.oTable.FieldByName('CODCAD').AsString;
              end;

            nper := 1;
            novato := false;
            if oCadastro.oTable.FieldByName('ADMI').asDateTime > tinicio then
              begin
                DecodeDate(oCadastro.oTable.FieldByName('ADMI').asDateTime, Ano,
                  Mes, DIA);
                //alterei em novembro de 2021
                 // nper := (depende - Mes) + 1;
                nper := (12 - Mes) + 1;

                if (depende = 10) then
                  novato := true;
                if DIA > 14 then
                  begin
                    tdatateste := EncodeDate(Ano, Mes, 28);
                    DecodeDate(tdatateste, ano2, mes2, dia2);
                    while (mes2 = Mes) do
                      begin
                        tdatateste := tdatateste + 1;
                        DecodeDate(tdatateste, ano2, mes2, dia2);
                      end;
                    tdatateste := tdatateste - 1;
                    DecodeDate(tdatateste, ano2, mes2, dia2);
                    if (dia2 - DIA) + 1 < 15 then
                       nper := (12 - Mes);
                      // alterado em novembro 2021
                      //nper := (depende - Mes);
                  end;
                if nper < 0 then
                  nper := 0;

                adogravedecimo.FieldByName('AQUIS_INI').asDateTime :=
                  oCadastro.oTable.FieldByName('ADMI').asDateTime;
                nper := nper / 12;
              end
            else
              adogravedecimo.FieldByName('AQUIS_INI').asDateTime := tinicio;

            // numero de meses que perdeu o direito de receber o equiv. decimo
            nper_falta := 0;
            faltasinss := 0;

            // tabela faltas até fim do ano para que check informações de afastamento INSS
            TabelaFaltas := oAtualFolha.Calcule_NPeriodosDecimo
              (adogravedecimo.FieldByName('AQUIS_INI').asDateTime, tfim,
              adogravedecimo.FieldByName('COD').AsString);

            tdatateste := UltimoDiaMes(DataMes);

            ProvisionaVlrINSS_NoAdiant := false;
            TabelaFaltas.first;
            numperiodo := 0;
            while not TabelaFaltas.Eof do
              begin
                if novato and (TabelaFaltas.FieldByName('FIM').asDateTime >
                  dataLimiteNovato) then
                  begin // caso de adiantamento para novatos
                    TabelaFaltas.Next;
                    continue;
                  end;
                if TabelaFaltas.FieldByName('FIM').asDateTime > tdatateste then
                  begin
                    if (TabelaFaltas.FieldByName('DIASMes').AsFloat >= 15) and
                      ((TabelaFaltas.FieldByName('DIASMes').AsFloat -
                      (TabelaFaltas.FieldByName('DIASFALTA').AsFloat +
                      TabelaFaltas.FieldByName('DIASINSS').AsFloat)) < 15) then
                      if not novato then
                        numperiodo := numperiodo + 1;
                    faltasinss := faltasinss + TabelaFaltas.FieldByName
                      ('DIASINSS').AsFloat;
                    ProvisionaVlrINSS_NoAdiant := true;
                    TabelaFaltas.Next;
                    continue;
                  end;

                if (TabelaFaltas.FieldByName('DIASMes').AsFloat >= 15) and
                  ((TabelaFaltas.FieldByName('DIASMes').AsFloat -
                  (TabelaFaltas.FieldByName('DIASFALTA').AsFloat +
                  TabelaFaltas.FieldByName('DIASINSS').AsFloat)) < 15) then
                  begin
                    faltasinss := faltasinss + TabelaFaltas.FieldByName
                      ('DIASINSS').AsFloat;
                    TabelaFaltas.edit;
                    TabelaFaltas.FieldByName('DescontaDecimo')
                      .AsBoolean := true;
                    TabelaFaltas.Post;
                    nper_falta := nper_falta + 1;
                  end;
                TabelaFaltas.Next;
              end;

            if (not novato) then
              nper_falta := nper_falta + numperiodo;

            if (nper_falta > 0) then
              begin
                nper := (nper * 12) - nper_falta;
                nper := nper / 12;
                if nper < 0 then
                  nper := 0;

              end;

            if (EMenor(oCadastro.oTable.FieldByName('NASC').asDateTime, DataMes,
              16) = true) then
              nper := nper / 2;

            adogravedecimo.FieldByName('CENTRO').AsString :=
              oCadastro.oTable.FieldByName('GLECAD').AsString;
            adogravedecimo.FieldByName('AQUIS_FIM').asDateTime := tfim;

            adogravedecimo.FieldByName('SALBASE').AsFloat :=
              ptRound(oAtualFolha.CalcSalBase(oCadastro.oTable.FieldByName
              ('CODCAD').AsString, oCadastro.oTable.FieldByName('SALBASE')
              .AsFloat, oCadastro.oTable.FieldByName('ADMI').asDateTime,
              DataMes), 2);

            if (oCadastro.oTable.FieldByName('CODCAD').AsString = '8347') then
              tcampo := '';

            tiniciosalmedio := tinicio;
            // UmAnoaMenos((PrimeiroDiaMes(DataMes)-1)) + 1;
            if tiniciosalmedio < oCadastro.oTable.FieldByName('ADMI').asDateTime
            then
              tiniciosalmedio := oCadastro.oTable.FieldByName('ADMI')
                .asDateTime;

            adogravedecimo.FieldByName('MEDIA').AsFloat :=
              oAtualFolha.CalcSalMedio(oCadastro.oTable.FieldByName('CODCAD')
              .AsString, tiniciosalmedio, PrimeiroDiaMes(DataMes) - 1,
              adogravedecimo.FieldByName('SALBASE').AsFloat) +
              adogravedecimo.FieldByName('SALBASE').AsFloat;

            if oCadastro.oTable.FieldByName('TIPO2').AsString = 'M' then
              begin
                tcampo := 'MEDIA';
                adogravedecimo.FieldByName('TIPO2').AsString := 'M';
              end
            else
              begin
                tcampo := 'SALBASE';
                adogravedecimo.FieldByName('TIPO2').AsString := '';
              end;

            if TipoCalc = false then
              adogravedecimo.FieldByName('VLR').AsFloat :=
                ptRound((adogravedecimo.FieldByName(tcampo).AsFloat * nper) / 2,2)
            else
              adogravedecimo.FieldByName('VLR').AsFloat :=
                ptRound((adogravedecimo.FieldByName(tcampo).AsFloat * nper),2);


            adogravedecimo.FieldByName('DATA').Value := DataMes;
            adogravedecimo.FieldByName('FGTS').AsFloat :=
              ptRound((adogravedecimo.FieldByName('VLR').AsFloat) *
              (oAtualFolha.Fgts / 100),2);
            if TipoCalc = true then
              begin
                adogravedecimo.FieldByName('INSS').AsFloat :=
                  oAtualFolha.CalcInss(DataMes,
                  adogravedecimo.FieldByName('VLR').AsFloat);

                adogravedecimo.FieldByName('IRFONTE').AsFloat :=
                  oAtualFolha.CalcIRF(adogravedecimo.FieldByName('COD')
                  .AsString, DataMes, adogravedecimo.FieldByName('VLR').AsFloat,
                  adogravedecimo.FieldByName('INSS').AsFloat);

                // pesquise dados adiantamento..
                adoAdiantDecimo.Filter := 'cod = ''' +
                  adogravedecimo.FieldByName('COD').AsString + ''' ';
                adoAdiantDecimo.Filtered := true;
                if adoAdiantDecimo.RecordCount > 0 then
                  begin
                    adogravedecimo.FieldByName('FGTS').Value :=
                      adogravedecimo.FieldByName('FGTS').AsFloat -
                      adoAdiantDecimo.FieldByName('FGTS').AsFloat;
                  end;
                adogravedecimo.FieldByName('EDUC').AsFloat :=
                  ptRound(adogravedecimo.FieldByName('VLR').AsFloat *
                  (2.5 / 100), 2);
                adogravedecimo.FieldByName('TERC').AsFloat :=
                  ptRound(adogravedecimo.FieldByName('VLR').AsFloat *
                  (0.2 / 100), 2);

              end
            else
              adogravedecimo.FieldByName('TIPO').AsString := 'A';

            if TipoCalc = true then
              begin

                oCadastro.oTable.edit;
                oCadastro.oTable.FieldByName('ID').asInteger :=
                  adogravedecimo.FieldByName('ID').asInteger;
                oCadastro.oTable.FieldByName('VLR').AsFloat :=
                  adogravedecimo.FieldByName('VLR').AsFloat;
                oCadastro.oTable.FieldByName('FGTS').AsFloat :=
                  adogravedecimo.FieldByName('FGTS').AsFloat;
                oCadastro.oTable.FieldByName('INSS').AsFloat :=
                  adogravedecimo.FieldByName('INSS').AsFloat;
                oCadastro.oTable.FieldByName('EDUC').AsFloat :=
                  adogravedecimo.FieldByName('EDUC').AsFloat;
                oCadastro.oTable.FieldByName('TERC').AsFloat :=
                  adogravedecimo.FieldByName('TERC').AsFloat;
                oCadastro.oTable.FieldByName('IRFONTE').AsFloat :=
                  adogravedecimo.FieldByName('IRFONTE').AsFloat;

                if adoAdiantDecimo.RecordCount > 0 then
                  begin
                    oCadastro.oTable.FieldByName('ADIANTVLR').AsFloat :=
                      adoAdiantDecimo.FieldByName('VLR').AsFloat;
                    adogravedecimo.FieldByName('ADIANT').AsFloat :=
                      adoAdiantDecimo.FieldByName('VLR').AsFloat;
                  end;
                oCadastro.oTable.FieldByName('SALDOVLR').AsFloat :=
                  ptRound(oCadastro.oTable.FieldByName('VLR').AsFloat -
                  (oCadastro.oTable.FieldByName('INSS').AsFloat +
                  oCadastro.oTable.FieldByName('IRFONTE').AsFloat +
                  oCadastro.oTable.FieldByName('ADIANTVLR').AsFloat),2);
                oCadastro.oTable.FieldByName('DATA').asDateTime :=
                  adogravedecimo.FieldByName('DATA').asDateTime;
                oCadastro.oTable.Post;

              end
            else
              begin

                oCadastro.oTable.edit;
                oCadastro.oTable.FieldByName('ID').asInteger :=
                  adogravedecimo.FieldByName('ID').asInteger;
                oCadastro.oTable.FieldByName('DATA').asDateTime :=
                  adogravedecimo.FieldByName('DATA').asDateTime;
                oCadastro.oTable.FieldByName('VLR').AsFloat :=
                  adogravedecimo.FieldByName('VLR').AsFloat;
                oCadastro.oTable.FieldByName('FGTS').AsFloat :=
                  adogravedecimo.FieldByName('FGTS').AsFloat;
                oCadastro.oTable.Post;
              end;

            GraveRegistro(adogravedecimo, dmadofinan.PATH_TRABALHO, 'CLTDECIM');
            adogravedecimo.Post;

            oCadastro.oTable.Next;
          end;
      end;
  except
    ShowMessage('Erro no Calculo...');
  end;
  // recarregue o detalhe
  str := 'SElect * from cltdecim where  (TIPO = ''' + ttipo + ''' )' +
    ' AND (SUBSTR(DTOS(AQUIS_FIM),1,4) = ''' + FormatDateTime('yyyy',
    DataMes) + ''') ';

  oFiltro.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    oFiltro.oTable);

  oFiltro.oTable.EnableControls;
  oCadastro.oTable.Filtered := false;
  oCadastro.oTable.GotoBookMark(BMark);
  dsCadastro.DataSet := oCadastro.oTable;
  oCadastro.oTable.EnableControls;
  oCadastro.oTable.AfterScroll := MudeDetalhe;

  Screen.Cursor := velhocursor;
  DBGCadastro.Refresh();

  adogravedecimo.Destroy;

  if TipoCalc = true then
    begin
      lbGPS.Caption := 'GPS:' + checkFloattostr(oCadastro.Campos.Total[10] +
        oCadastro.Campos.Total[12] + oCadastro.Campos.Total[13]);
      lbGPS.Visible := true;
    end
  else
    lbGPS.Visible := false;

end;

procedure TfrmDecimo.tblDecimoAfterDelete(DataSet: TDataSet);
var
  BMark: TBytes;
begin
  // MudeFiltro1;
end;

procedure TfrmDecimo.tblDecimoBeforeDelete(DataSet: TDataSet);
begin
  if (DataSet.FieldByName('lancado').AsBoolean = true) then
    begin
      ShowMessage('Não posso Deletar Registro já Lançado no Financeiro');
      DataSet.Cancel;
      Abort;
    end
  else
    begin
      FuncaoSub(oCadastro.Campos, DataSet, false);
      DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'CLTDECIM');
      oCadastro.ColocaTotal;
    end;
end;

procedure TfrmDecimo.tblDecimoTipoGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  if trim((Sender As TStringField).Value) = '' then
    begin
      Text := 'Base ';
      if oFiltro.oTable.RecordCount < 1 then
        Text := '     ';
    end
  else
    Text := 'Média';

end;

procedure TfrmDecimo.tblDecimoTipoSetText(Sender: TField; const Text: String);
begin
  if Text <> 'Média' then
    (Sender As TStringField).Value := ''
  else
    (Sender As TStringField).Value := 'M';
end;

procedure TfrmDecimo.tblDecimoValide(Sender: TField);
var
  nper: double;
  tbase: double;
  tinicio, tfim, tdatateste: TDateTime;
  Ano, Mes, DIA, ano2, mes2, dia2: word;

  indice, depende: Integer;
  OAdiant: TAdiantObj;

begin

  if (oCadastro.oTable.FieldByName('Lancado').AsBoolean = true) then
    begin
      raise ERangeError.CreateFmt('Registro Já Lançado!!!!', []);
    end;

  // adogravedecimo.FieldByName('COD').AsString :=
  // oCadastro.oTable.FieldByName('CODCAD').AsString;
  { nper := 1;

    /// tinicio := EncodeDate(ano,01,01);
    if oCadastro.oTable.FieldByName('ADMI').asDateTime > tinicio then
    begin
    DecodeDate(oCadastro.oTable.FieldByName('ADMI').asDateTime, Ano,
    Mes, DIA);
    nper := (depende - Mes) + 1;
    if DIA > 14 then
    begin
    tdatateste := EncodeDate(Ano, Mes, 28);
    DecodeDate(tdatateste, ano2, mes2, dia2);
    while (mes2 = Mes) do
    begin
    tdatateste := tdatateste + 1;
    DecodeDate(tdatateste, ano2, mes2, dia2);
    end;
    tdatateste := tdatateste - 1;
    DecodeDate(tdatateste, ano2, mes2, dia2);
    if (dia2 - DIA) + 1 < 15 then
    nper := (depende - Mes);
    end;
    if nper < 0 then
    nper := 0;

    adogravedecimo.FieldByName('AQUIS_INI').asDateTime :=
    oCadastro.oTable.FieldByName('ADMI').asDateTime;
    nper := nper / 12;
    end
    else
    adogravedecimo.FieldByName('AQUIS_INI').asDateTime := tinicio;

    if (EMenor(oCadastro.oTable.FieldByName('NASC').asDateTime, DataMes,
    16) = true) then
    nper := nper / 2;

    adogravedecimo.FieldByName('CENTRO').AsString :=
    oCadastro.oTable.FieldByName('GLECAD').AsString;
    adogravedecimo.FieldByName('AQUIS_FIM').asDateTime := tfim;

    adogravedecimo.FieldByName('SALBASE').AsFloat :=
    ptRound(oAtualFolha.CalcSalBase(oCadastro.oTable.FieldByName
    ('CODCAD').AsString, oCadastro.oTable.FieldByName('SALBASE')
    .AsFloat, oCadastro.oTable.FieldByName('ADMI').asDateTime,
    DataMes), 2);

    adogravedecimo.FieldByName('MEDIA').AsFloat :=
    oAtualFolha.CalcSalMedio(oCadastro.oTable.FieldByName('CODCAD')
    .AsString, tinicio, DataMes, adogravedecimo.FieldByName('SALBASE')
    .AsFloat) + adogravedecimo.FieldByName('SALBASE').AsFloat;

    // if oFiltro.oTable.FieldByName('TIPO2').AsString = 'M' then
    // begin
    tcampo := 'MEDIA';
    adogravedecimo.FieldByName('TIPO2').AsString := 'M';
    // end
    // else
    // begin
    //   tcampo := 'SALBASE';
    //  adogravedecimo.FieldByName('TIPO2').AsString := '';
    //end;

    if TipoCalc = false then
    adogravedecimo.FieldByName('VLR').AsFloat :=
    (adogravedecimo.FieldByName(tcampo).AsFloat * nper) / 2
    else
    adogravedecimo.FieldByName('VLR').AsFloat :=
    (adogravedecimo.FieldByName(tcampo).AsFloat * nper);

    adogravedecimo.FieldByName('DATA').Value := DataMes;
    adogravedecimo.FieldByName('FGTS').AsFloat :=
    (adogravedecimo.FieldByName('VLR').AsFloat) *
    (oAtualFolha.Fgts / 100);
    if TipoCalc = true then
    begin
    adogravedecimo.FieldByName('INSS').AsFloat :=
    oAtualFolha.CalcInss(DataMes,
    adogravedecimo.FieldByName('VLR').AsFloat);
    // pesquise dados adiantamento..
    adoAdiantDecimo.Filter := 'cod = ''' + adogravedecimo.FieldByName
    ('COD').AsString + ''' ';
    adoAdiantDecimo.Filtered := true;
    if adoAdiantDecimo.RecordCount > 0 then
    begin
    adogravedecimo.FieldByName('FGTS').Value :=
    adogravedecimo.FieldByName('FGTS').AsFloat -
    adoAdiantDecimo.FieldByName('FGTS').AsFloat;
    end;

    oCadastro.oTable.edit;
    oCadastro.oTable.FieldByName('VLR').AsFloat :=
    adogravedecimo.FieldByName('VLR').AsFloat;
    oCadastro.oTable.FieldByName('FGTS').AsFloat :=
    adogravedecimo.FieldByName('FGTS').AsFloat;
    oCadastro.oTable.FieldByName('INSS').AsFloat :=
    adogravedecimo.FieldByName('INSS').AsFloat;

    if adoAdiantDecimo.RecordCount > 0 then
    begin
    oCadastro.oTable.FieldByName('ADIANTVLR').AsFloat :=
    adoAdiantDecimo.FieldByName('VLR').AsFloat;
    end;
    oCadastro.oTable.FieldByName('SALDOVLR').AsFloat :=
    oCadastro.oTable.FieldByName('VLR').AsFloat -
    (oCadastro.oTable.FieldByName('INSS').AsFloat +
    oCadastro.oTable.FieldByName('ADIANTVLR').AsFloat);
    oCadastro.oTable.FieldByName('DATA').asDateTime :=
    adogravedecimo.FieldByName('DATA').asDateTime;
    oCadastro.oTable.Post;

    end
    else
    begin
    adogravedecimo.FieldByName('TIPO').AsString := 'A';
    oCadastro.oTable.edit;
    oCadastro.oTable.FieldByName('DATA').asDateTime :=
    adogravedecimo.FieldByName('DATA').asDateTime;
    oCadastro.oTable.FieldByName('VLR').AsFloat :=
    adogravedecimo.FieldByName('VLR').AsFloat;
    oCadastro.oTable.FieldByName('FGTS').AsFloat :=
    adogravedecimo.FieldByName('FGTS').AsFloat;
    oCadastro.oTable.Post;
    end;
    GraveRegistro(adogravedecimo, dmadofinan.PATH_TRABALHO, 'CLTDECIM');
    adogravedecimo.Post;

    if TipoCalc = false then
    begin

    end
    else
    begin
    end;
    oCadastro.oTable.Next;
    end;
    end;

    // recarregue o detalhe
    str := 'SElect * from cltdecim where  (TIPO = ''' + ttipo + ''' )' +
    ' AND (SUBSTR(DTOS(AQUIS_FIM),1,4) = ''' + FormatDateTime('yyyy',
    DataMes) + ''') ';

    oFiltro.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    oFiltro.oTable);
  }
  /// o outro era por aqui........
  { depende := 10; // p/adiant=10, saldo = 12
    if TipoCalc = true then
    depende := 12;
    DecodeDate(DataMes, Ano, Mes, DIA);
    tinicio := EncodeDate(Ano, 01, 01);
    tfim := EncodeDate(Ano, 12, 31);
    // rever
    with dmTrab.tblCLTCAD do
    begin
    if active = true then
    active := false;
    if active = false then
    active := true;
    IndexName := 'ICLTC1';
    IndexDefs.Update;
    SetKey;
    FieldByName('CODCAD').asString := oFiltro.oTable.FieldByName
    ('COD').asString;
    // fieldbyName('GLECAD').asString := oFiltro.oTable.FieldbyName('CENTRO').asString;
    if GotoKey = false then
    exit;
    nper := 1;
    if FieldByName('ADMI').AsDateTime > tinicio then
    begin
    DecodeDate(FieldByName('ADMI').AsDateTime, Ano, Mes, Dia);
    nper := (depende - Mes) + 1;
    if Dia > 14 then
    begin
    tdatateste := EncodeDate(Ano, Mes, 28);
    DecodeDate(tdatateste, ano2, mes2, dia2);
    while (mes2 = Mes) do
    begin
    tdatateste := tdatateste + 1;
    DecodeDate(tdatateste, ano2, mes2, dia2);
    end;
    tdatateste := tdatateste - 1;
    DecodeDate(tdatateste, ano2, mes2, dia2);
    if (dia2 - Dia) + 1 < 15 then
    nper := (depende - Mes);
    end;
    nper := nper / 12;
    end;
    if (EMenor(FieldByName('NASC').AsDateTime, DataMes, 16) = true) then
    nper := nper / 2;
    end;
    with oFiltro.oTable do
    begin
    if ((Sender as TStringField).Text = 'Salário Base') then
    tbase := FieldByName('SALBASE').asFloat
    else
    tbase := FieldByName('MEDIA').asFloat;

    if TipoCalc = false then
    FieldByName('VLR').asFloat := (tbase * nper) / 2
    else
    FieldByName('VLR').asFloat := (tbase * nper);

    FieldByName('FGTS').asFloat := (FieldByName('VLR').asFloat) * 0.085;
    if TipoCalc = true then
    begin
    FieldByName('INSS').asFloat :=
    CalcInss(DataMes, FieldByName('VLR').asFloat);
    indice := ListaAdiant.IndexOf(FieldByName('COD').asString);
    if indice <> -1 then
    begin
    OAdiant := TAdiantObj(ListaAdiant.Objects[indice]);
    FieldByName('FGTS').Value := FieldByName('FGTS').asFloat -
    OAdiant.Fgts;
    end;
    end;
    end;
  }
end;

procedure TfrmDecimo.tblLancado(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  if (Sender as TBooleanField).Value = true then
    Text := 'OK'
  else
    Text := '';

end;

procedure TfrmDecimo.SBExportaClick(Sender: TObject);
var
  pFileName, ConfirmConversions, ReadOnly: OleVAriant;
  AddToRecentFiles, PasswordDocument, PasswordTemplate, Revert: OleVAriant;
  WritePasswordDocument, WritePasswordTemplate, Format: OleVAriant;
  SaveChanges: OleVAriant;
  What, Which, Name_, type_: OleVAriant;
  RePlace: OleVAriant;
  DiretorioAtual, tdoc: string;
  i, col, nLinhas: Integer;
  velhocursor: TCursor;
  BMark: TBytes;
  tliteral: string;
  modelo2por1: Boolean;
begin
  // oFiltro.oTable.Filtered := false;
  BMark := oCadastro.oTable.GetBookmark;
  oCadastro.oTable.DisableControls;
  oFiltro.oTable.DisableControls;
  oCadastro.oTable.Filter := '(DATA >= #' + FormatDateTime('dd/mm/yyyy',
    PrimeiroDiaMes(DataMes)) + '#) ' + ' AND (DATA <= #' +
    FormatDateTime('dd/mm/yyyy', UltimoDiaMes(DataMes)) + '#) ';
  oCadastro.oTable.Filtered := true;
  if oCadastro.oTable.RecordCount < 1 then
    begin
      ShowMessage('Não Existem Lançamentos com data deste mes:' +
        FormatDateTime('dd/mm/yyyy', DataMes));
      oCadastro.oTable.Filtered := false;
      oCadastro.oTable.GotoBookMark(BMark);
      oCadastro.oTable.EnableControls;
      oFiltro.oTable.DisableControls;
      exit;
    end;

  modelo2por1 := false;
  if Application.MessageBox('Usa Dois Recibos por Página', 'Decida', MB_YESNO) = IDYES
  then
    modelo2por1 := true;

  velhocursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  DiretorioAtual := ExtractFilePAth(ParamStr(0));
  if TipoCalc = false then
    begin
      tdoc := DiretorioAtual + 'Adiant13' + formatDataArquivo(DataMes) + '.DOC';
      try
        if not CopiaArquivos(DiretorioAtual + 'MOD13_ADIANT.DOC', tdoc) then
          begin
            Screen.Cursor := velhocursor;
            ShowMessage('Falta:' + DiretorioAtual + 'MOD13_ADIANT.DOC');
            oCadastro.oTable.Filtered := false;
            oCadastro.oTable.GotoBookMark(BMark);
            oCadastro.oTable.EnableControls;
            oFiltro.oTable.EnableControls;
            exit;
          end;
      except
        oCadastro.oTable.Filtered := false;
        oCadastro.oTable.GotoBookMark(BMark);
        oCadastro.oTable.EnableControls;
        oFiltro.oTable.EnableControls;
        Screen.Cursor := velhocursor;
        ShowMessage('Feche o Documento no Word Primeiro');
        exit;
      end;
    end
  else
    begin
      tdoc := DiretorioAtual + 'Saldo13' + formatDataArquivo(DataMes) + '.DOC';
      try
        if not CopiaArquivos(DiretorioAtual + 'MOD13_SALDO.DOC', tdoc) then
          begin
            Screen.Cursor := velhocursor;
            ShowMessage('Falta:' + DiretorioAtual + 'MOD13_SALDO.DOC');
            oCadastro.oTable.Filtered := false;
            oCadastro.oTable.GotoBookMark(BMark);
            oCadastro.oTable.EnableControls;
            oFiltro.oTable.EnableControls;
            exit;
          end;
      except
        Screen.Cursor := velhocursor;
        oCadastro.oTable.Filtered := false;
        oCadastro.oTable.GotoBookMark(BMark);
        oCadastro.oTable.EnableControls;
        oFiltro.oTable.EnableControls;
        ShowMessage('Feche o Documento no Word Primeiro');
        exit;
      end;
    end;

  try

    with WordApplication1 do
      begin
        connect;
        try

          // visible := false;
          pFileName := tdoc;
          ConfirmConversions := false;
          ReadOnly := false;
          AddToRecentFiles := false;
          PasswordDocument := '';
          PasswordTemplate := '';
          Revert := false;
          WritePasswordDocument := '';
          WritePasswordTemplate := '';
          Format := wdOpenFormatAuto;

          Documents.OpenOld(pFileName, ConfirmConversions, ReadOnly,
            AddToRecentFiles, PasswordDocument, PasswordTemplate, Revert,
            WritePasswordDocument, WritePasswordTemplate, Format);

          Selection.WholeStory;
          Selection.Cut;
          What := wdGoToPage;
          Which := wdGoToNext;
          Name_ := '1';
          Selection.GoTo_(What, Which, emptyparam, Name_);
          nLinhas := 0;
          // Selection.Paste;
          col := 1;
          if modelo2por1 = true then
            col := 2;
          oCadastro.oTable.first;
          for i := 0 to ((oCadastro.oTable.RecordCount) div col) do
            begin
              if nLinhas <> 0 then
                begin
                  type_ := wdPageBreak;
                  Selection.InsertBreak(type_);
                end;
              Selection.Paste;
              Inc(nLinhas);
            end;
          What := wdGoToPage;
          Which := wdGoToNext;
          Name_ := '1';
          Selection.GoTo_(What, Which, emptyparam, Name_);
          oCadastro.oTable.first;
          while not(oCadastro.oTable.Eof) do
            begin
               if (not TipoCalc) then
               begin
                  if oFiltro.oTable.FieldByName('VLR')
                      .AsFloat <= 0     then
                  begin
                    oCadastro.oTable.Next;
                    Continue;
                  end;

               end;

              { if formatDateTime('YYYYMM',oCadastro.oTable.FieldbyName('DATA').asDateTime) <>
                formatDateTime('YYYYMM',DataMes) then
                begin
                oCadastro.oTable.Next;
                continue;
                end;
              }
              RePlace := wdReplaceOne;
              Selection.Find.ClearFormatting;
              Selection.Find.Replacement.ClearFormatting;
              With Selection.Find do
                begin
                  Text := '[NOME]';
                  Replacement.Text := oCadastro.oTable.FieldByName
                    ('NOMECAD').AsString;
                  // CltCadNome(oFiltro.oTable.FieldByName('Cod').AsString);
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyparam, emptyparam, emptyparam, emptyparam,
                    emptyparam, emptyparam, emptyparam, emptyparam, emptyparam,
                    emptyparam, RePlace);

                end;
                 With Selection.Find do
                begin
                  Text := '[FAZENDA]';
                  Replacement.Text := SetorDesc(oCadastro.oTable.FieldByName
                    ('SETOR').AsString);
                  // CltCadNome(oFiltro.oTable.FieldByName('Cod').AsString);
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyparam, emptyparam, emptyparam, emptyparam,
                    emptyparam, emptyparam, emptyparam, emptyparam, emptyparam,
                    emptyparam, RePlace);

                end;

              if TipoCalc = true then
                begin
                  With Selection.Find do
                    begin
                      Text := '[SALÁRIO]';
                      if oFiltro.oTable.FieldByName('TIPO2').AsString = '' then
                        Replacement.Text :=
                          trim(checkFloattostr(oFiltro.oTable.FieldByName
                          ('SALBASE').AsFloat))
                      else
                        Replacement.Text :=
                          trim(checkFloattostr(oFiltro.oTable.FieldByName
                          ('MEDIA').AsFloat));
                      Forward := true;
                      Wrap := wdFindContinue; // Continue;
                      Format := false;
                      MatchCase := false;
                      MatchWholeWord := false;
                      MatchWildcards := false;
                      MatchSoundsLike := false;
                      MatchAllWordForms := false;
                      ExecuteOld(emptyparam, emptyparam, emptyparam, emptyparam,
                        emptyparam, emptyparam, emptyparam, emptyparam,
                        emptyparam, emptyparam, RePlace);

                    end;
                  With Selection.Find do
                    begin
                      Text := '[PERÍODO]';
                      Replacement.Text := oFiltro.oTable.FieldByName
                        ('AQUIS_INI').AsString + ' a ' +
                        oFiltro.oTable.FieldByName('AQUIS_FIM').AsString;
                      Forward := true;
                      Wrap := wdFindContinue; // Continue;
                      Format := false;
                      MatchCase := false;
                      MatchWholeWord := false;
                      MatchWildcards := false;
                      MatchSoundsLike := false;
                      MatchAllWordForms := false;
                      ExecuteOld(emptyparam, emptyparam, emptyparam, emptyparam,
                        emptyparam, emptyparam, emptyparam, emptyparam,
                        emptyparam, emptyparam, RePlace);

                    end;

                end;

              With Selection.Find do
                begin
                  Text := '[VALOR]';
                  Replacement.Text :=
                    trim(checkFloattostr(oFiltro.oTable.FieldByName('VLR')
                    .AsFloat));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyparam, emptyparam, emptyparam, emptyparam,
                    emptyparam, emptyparam, emptyparam, emptyparam, emptyparam,
                    emptyparam, RePlace);

                end;

              if TipoCalc = true then
                begin
                  With Selection.Find do
                    begin
                      Text := '[ADIANT]';
                      Replacement.Text :=
                        trim(checkFloattostr(oCadastro.oTable.FieldByName
                        ('adiantvlr').AsFloat));
                      Forward := true;
                      Wrap := wdFindContinue; // Continue;
                      Format := false;
                      MatchCase := false;
                      MatchWholeWord := false;
                      MatchWildcards := false;
                      MatchSoundsLike := false;
                      MatchAllWordForms := false;
                      ExecuteOld(emptyparam, emptyparam, emptyparam, emptyparam,
                        emptyparam, emptyparam, emptyparam, emptyparam,
                        emptyparam, emptyparam, RePlace);

                    end;
                  With Selection.Find do
                    begin
                      Text := '[INSS]';
                      Replacement.Text :=
                        trim(checkFloattostr(oCadastro.oTable.FieldByName
                        ('INSS').AsFloat));
                      Forward := true;
                      Wrap := wdFindContinue; // Continue;
                      Format := false;
                      MatchCase := false;
                      MatchWholeWord := false;
                      MatchWildcards := false;
                      MatchSoundsLike := false;
                      MatchAllWordForms := false;
                      ExecuteOld(emptyparam, emptyparam, emptyparam, emptyparam,
                        emptyparam, emptyparam, emptyparam, emptyparam,
                        emptyparam, emptyparam, RePlace);

                    end;
                       With Selection.Find do
                    begin
                      Text := '[IR]';
                      Replacement.Text :=
                        trim(checkFloattostr(oCadastro.oTable.FieldByName
                        ('IRFONTE').AsFloat));
                      Forward := true;
                      Wrap := wdFindContinue; // Continue;
                      Format := false;
                      MatchCase := false;
                      MatchWholeWord := false;
                      MatchWildcards := false;
                      MatchSoundsLike := false;
                      MatchAllWordForms := false;
                      ExecuteOld(emptyparam, emptyparam, emptyparam, emptyparam,
                        emptyparam, emptyparam, emptyparam, emptyparam,
                        emptyparam, emptyparam, RePlace);

                    end;

                  With Selection.Find do
                    begin
                      Text := '[VALLIQ]';
                      Replacement.Text :=
                        trim(checkFloattostr(oCadastro.oTable.FieldByName
                        ('SALDOVLR').AsFloat));
                      Forward := true;
                      Wrap := wdFindContinue; // Continue;
                      Format := false;
                      MatchCase := false;
                      MatchWholeWord := false;
                      MatchWildcards := false;
                      MatchSoundsLike := false;
                      MatchAllWordForms := false;
                      ExecuteOld(emptyparam, emptyparam, emptyparam, emptyparam,
                        emptyparam, emptyparam, emptyparam, emptyparam,
                        emptyparam, emptyparam, RePlace);

                    end;

                end;

              With Selection.Find do
                begin
                  Text := '[EXTENSO]';
                  if TipoCalc = true then
                    Replacement.Text :=
                      TireHifen(ValorLiteral
                      (trim(checkFloattostr(oCadastro.oTable.FieldByName
                      ('saldovlr').AsFloat))))
                  else
                    Replacement.Text :=
                      TireHifen(ValorLiteral
                      (trim(checkFloattostr(oCadastro.oTable.FieldByName('VLR')
                      .AsFloat))));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyparam, emptyparam, emptyparam, emptyparam,
                    emptyparam, emptyparam, emptyparam, emptyparam, emptyparam,
                    emptyparam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[DATA]';
                  Replacement.Text := dataExtendida(DataMes);
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyparam, emptyparam, emptyparam, emptyparam,
                    emptyparam, emptyparam, emptyparam, emptyparam, emptyparam,
                    emptyparam, RePlace);

                end;
              oCadastro.oTable.Next
            end;
          oCadastro.oTable.Filtered := false;
          oCadastro.oTable.GotoBookMark(BMark);
          oCadastro.oTable.EnableControls;
          // PrintOut;
          SaveChanges := true;
          ActiveDocument.Close(SaveChanges, emptyparam, emptyparam);

          Quit;
          // sbtnWord.Enabled := true;
        finally;
          Disconnect;
          Screen.Cursor := velhocursor;

        end;
      end;

  except
    oCadastro.oTable.Filtered := false;
    oCadastro.oTable.GotoBookMark(BMark);
    oCadastro.oTable.EnableControls;
    oFiltro.oTable.EnableControls;

    WordApplication1.Quit;
    WordApplication1.Disconnect;
  end;

end;

procedure TfrmDecimo.sbFinanClick(Sender: TObject);

var
  tativo, tativo_DetalheCentro, tativo_Detalhe1: Boolean;
  ttipo: Integer;
  i, ind, ind1, j, ind2: Integer;
  velhocursor: TCursor;
  tdatapadrao: TDateTime;
  TMOV_ID: Integer;
  oldBeforePGRC, oldBeforeFIN, oldBeforeCentro: TDataSetNotifyEvent;
  totvalor, totinss, totfgts: double;
  tsetor, ttrab, tcodser, tnum, tcentro: string;
  oServ: TREgServico;
  ListaServico: TStrings;
  BMark: TBytes;
  str: string;
  adomovpgrc, adomovfin, adocentro: TAdoDataSet;

begin
  if oCadastro.oTable.RecordCount < 1 then
    exit;
  BMark := oCadastro.oTable.GetBookmark;
  oCadastro.oTable.DisableControls;
  oCadastro.oTable.AfterScroll := nil;
  //
  oCadastro.oTable.Filter := '(DATA >= #' + FormatDateTime('dd/mm/yyyy',
    PrimeiroDiaMes(DataMes)) + '#) And ' + '(DATA <= #' +
    FormatDateTime('dd/mm/yyyy', UltimoDiaMes(DataMes)) + '#) ';
  oCadastro.oTable.Filtered := true;
  if oCadastro.oTable.RecordCount < 1 then
    begin
      oCadastro.oTable.Filtered := false;
      oCadastro.oTable.AfterScroll := MudeDetalhe;
      oCadastro.oTable.GotoBookMark(BMark);
      oCadastro.oTable.EnableControls;
      Screen.Cursor := velhocursor;
      ShowMessage('Nenhum lançamento a transferir! Verifique no Financeiro!!!');
      exit;
    end;

  if Application.MessageBox('Envia Lançamentos para o Financeiro?', 'Decida',
    MB_YESNO) = IDNO then
    exit;

  Screen.Cursor := crHourGlass;

  //


  //
  //
  // pesquisa o o mov_pgrc pela Datames e
  // 'SIST_DEC'

  // adomovpgrc := TAdoDataSet.Create(self);
  adomovfin := TAdoDataSet.Create(self);
  // adocentro := TAdoDataSet.Create(self);

  // necessariamente cria estes
  str := 'SELECT * FROM MOV_FIN WHERE (ID = 0)';
  adomovfin := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adomovfin);
  // str := 'SELECT * FROM CTACENTR WHERE (ID = 0)';
  // adocentro := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adocentro);

  tnum := ModeloCod(modelo_Padrao);
  tcodser := ServicoCod(Servico_Padrao1);
  totinss := 0;
  totvalor := 0;
  totfgts := 0;

  with oCadastro.oTable do
    begin
      first;
      while not(Eof) do
        begin
          if (trim(oCadastro.oTable.FieldByName('CONTA1').AsString) <> '') then
            begin
              Next;
              continue;
            end;
          if (FormatDateTime('yyyymm', oCadastro.oTable.FieldByName('DATA')
            .asDateTime) <> FormatDateTime('yyyymm', DataMes)) then
            begin
              Next;
              continue;
            end;

          adomovfin.insert;
          adomovfin.FieldByName('DATA').asDateTime := DataMes;
          adomovfin.FieldByName('FORN').AsString :=
            FieldByName('NomeCAD').AsString;
          if TipoCalc = false then
            begin
              adomovfin.FieldByName('HIST').AsString :=
                'PAG ADIANT 1.PARCELA 13. SALARIO';
              adomovfin.FieldByName('VALOR').AsFloat :=
                FieldByName('VLR').AsFloat;
            end
          else
            begin
              totinss := totinss + FieldByName('INSS').AsFloat;

              adomovfin.FieldByName('HIST').AsString := 'PAG SALDO 13. SALARIO';
              adomovfin.FieldByName('VALOR').AsFloat :=
                FieldByName('SALDOVLR').AsFloat;
            end;
          adomovfin.FieldByName('DEBITO').AsString := 'PROV # DECIMO';
          adomovfin.FieldByName('CREDITO').AsString := '00';
          adomovfin.FieldByName('TP_FIN').AsBoolean := true;
          adomovfin.FieldByName('TIPO').AsString := 'P';
          adomovfin.FieldByName('DOC_FISC').AsString := 'SIST_DECIMO';

          adomovfin.FieldByName('DATA_EMI').asDateTime := FieldByName('DATA')
            .asDateTime;
          adomovfin.FieldByName('VENC').asDateTime :=
            adomovfin.FieldByName('DATA').asDateTime;

          adomovfin.FieldByName('MOV_ID').asInteger :=
            MaxCampo('MOV_ID', 'MOV_FIN', dmadofinan.PATH_ESCRITOR);

          GraveRegistro(adomovfin, dmadofinan.PATH_ESCRITOR, 'MOV_FIN');

          adomovfin.Post;
          oCadastro.oTable.edit;
          oCadastro.oTable.FieldByName('LANCADO').AsBoolean := true;
          oCadastro.oTable.Post;

          Next;
        end;

    end;

  // tnum := ModeloCod(modelo_Padrao);
  // tcodser := ServicoCod(Servico_Padrao2);

  // INSS - > Somente no Saldo
  { if (totinss <> 0) and TipoCalc then
    begin
    with adomovfin do
    begin
    insert;
    FieldByName('DATA').Value := DAtaPgINss(DataMes);
    FieldByName('DATA_EMI').Value := DAtaPgINss(DataMes);
    FieldByName('VALOR').Value := totinss;
    FieldByName('FORN').AsString :=
    'INSS - INSTITUTO NACIONAL DE SEGURIDADE SOCIAL';
    FieldByName('HIST').AsString := 'INSS S/13.SALARIO';
    FieldByName('DOC_FISC').AsString := 'SIST_DECIMO';
    // FieldByName('DOC').AsString := 'SIST_DECIMO';
    FieldByName('TP_FIN').AsBoolean := true;
    FieldByName('TIPO').AsString := 'P';
    FieldByName('DEBITO').AsString := 'IMP # INSS';
    FieldByName('CREDITO').AsString := '00';
    FieldByName('OUTRO_ID').asInteger := adomovpgrc.FieldByName('MOV_ID')
    .asInteger;
    FieldByName('MOV_ID').asInteger := MaxCampo('MOV_ID', 'MOV_FIN',
    dmadofinan.PATH_ESCRITOR);
    GraveRegistro(adomovfin, dmadofinan.PATH_ESCRITOR, 'MOV_FIN');
    Post;
    end;
    tnum := ModeloCod(modelo_Padrao);
    tcodser := ServicoCod('INSS'); // falta colocar o servico

    end; }
  // adomovpgrc.Destroy;
  adomovfin.Destroy;
  // adocentro.Destroy;
  { oCadastro.oTable.Filtered := false;
    oCadastro.oTable.first;
    with oCadastro.oTable do
    while not(oCadastro.oTable.Eof) do
    begin
    if oCadastro.oTable.FieldByName('LANCADO').AsBoolean = true then
    begin
    oCadastro.oTable.Next;
    continue;
    end;
    oCadastro.oTable.edit;
    oCadastro.oTable.FieldByName('LANCADO').AsBoolean := true;
    oCadastro.oTable.Post;
    oCadastro.oTable.Next;
    end; }
  oCadastro.oTable.Filtered := false;
  oCadastro.oTable.AfterScroll := MudeDetalhe;
  oCadastro.oTable.GotoBookMark(BMark);
  oCadastro.oTable.EnableControls;

  Screen.Cursor := velhocursor;
end;

function TfrmDecimo.InclusaoNoBrowse(DataSet: TDataSet): TAdoDataSet;

var
  oFiltro: TAdoFiltroEspecial;
  i: Integer;
  tret: Boolean;
  onovoDados: TListaNovos;
  datastring, str: string;
  ADOdsCltCad_Prov: TAdoDataSet;
  BMark: TBytes;

begin
  result := TAdoDataSet.Create(self);
  with DataSet as TAdoDataSet do
    begin
      DisableControls;
      BMark := GetBookmark;
    end;
  oFiltro := TAdoFiltroEspecial.Create(self);
  ADOdsCltCad_Prov := TAdoDataSet.Create(self);
  with oFiltro do
    begin
      oTable := ADOdsCltCad_Prov;
      oTable.Name := 'TABTRABCADPROV';
    end;

  datastring := '';
  if (datastring <> '') then
    datastring := datastring + ' AND ';
  str := '  (alltrim(dtos(admi)) <> '''') AND  ' +
  // admitidos depois do dia 1 do mes..
    ' ( ADMI < CTOD(''' + FormatDateTime('mm/dd/yyyy', DataMes) + ''') ) ' +

    ' AND (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
    + '  (substr(dtos(cltcad.demi), 1, 8) > ''' + FormatDateTime('yyyymmdd',
    DataMes) + ''')) ';

  datastring := datastring + str + ' AND Not EXISTS ' +
    ' (SELECT  cod FROM  cltdecim ' +
    ' WHERE   (cod = cltcad.codcad) and (alltrim(tipo) = ''' + trim(ttipo) +
    ''') ' + 'AND (substr(dtos(aquis_fim),1,4) = ''' + FormatDateTime('yyyy',
    DataMes) + ''')) ';

  ADOdsCltCad_Prov := DevolveQuery('SElect *  from cltcad where ' + datastring +
    ' order by NOMECAD ', dmadofinan.PATH_TRABALHO, '', ADOdsCltCad_Prov);
  // verificar se existe no ocadastro através de filt
  BMark := oCadastro.oTable.GetBookmark;
  oCadastro.oTable.DisableControls;
  oCadastro.oTable.AfterScroll := nil;
  oCadastro.oTable.Filter := 'VLR = null';
  oCadastro.oTable.Filtered := true;
  if oCadastro.oTable.RecordCount > 0 then
    begin
      while not oCadastro.oTable.Eof do
        begin
          ADOdsCltCad_Prov.Filter := 'CODCAD = ''' +
            oCadastro.oTable.FieldByName('CODCAD').AsString + '''';
          ADOdsCltCad_Prov.Filtered := true;
          while not(ADOdsCltCad_Prov.Eof = true) do
            begin
              ADOdsCltCad_Prov.Delete;
            end;
          oCadastro.oTable.Next;
        end;

      ADOdsCltCad_Prov.Filtered := false;
      ADOdsCltCad_Prov.first;
    end;

  oCadastro.oTable.Filtered := false;
  oCadastro.oTable.GotoBookMark(BMark);
  oCadastro.oTable.AfterScroll := MudeDetalhe;
  oCadastro.oTable.EnableControls;
  if not ADOdsCltCad_Prov.Eof then
    begin
      onovoDados := TListaNovos.Create(self);
      onovoDados.cabecalhos.Add('Lista de Trabalhadores');
      onovoDados.cabecalhos.Add('Codigo');
      onovoDados.cabecalhos.Add('Nome');
      onovoDados.cabecalhos.Add('Setor');
      onovoDados.Campos.Add('CODCAD');
      onovoDados.Campos.Add('NomeCAD');
      onovoDados.Campos.Add('SETOR');
      result := onovoDados.adoPegDadoFiltro(oFiltro);
      onovoDados.Destroy;
    end
  else
    begin
      ShowMessage('Inexistem novos Trabalhadores para inclusao');
      result := nil;
    end;
  oFiltro.Destroy;
  ADOdsCltCad_Prov.Destroy;
  //
end;

procedure TfrmDecimo.sbNovoClick(Sender: TObject);
var
  i, ind: Integer;
  // oListaReg: TRegAssoc;
  ocadpesq: TAdoDataSet;
  BMark: TBytes;
  tultatual: TDateTime;

begin
  BMark := nil;
  if ((oCadastro.oTable.RecordCount > 0) and (oCadastro.oTable.Active)) then
    BMark := oCadastro.oTable.GetBookmark;
  ocadpesq := InclusaoNoBrowse(dsCadastro.DataSet);
  if (ocadpesq = nil) then
    exit;

  if (ocadpesq.RecordCount < 1) then
    exit;
  ocadpesq.first;
  while not ocadpesq.Eof do
    begin
      with oCadastro.oTable do
        begin
          insert;
          for i := 0 to ocadpesq.FieldCount - 1 do
            begin
              if (FieldDefs.IndexOf(ocadpesq.Fields[i].DisplayName) > -1) then
                begin
                  if (ocadpesq.Fields[i].FieldKind = fkdata) then
                    FieldByName(ocadpesq.Fields[i].DisplayName).Value :=
                      ocadpesq.Fields[i].Value;
                end;
            end;
          FieldByName('DATA').asDateTime := DataMes;
          FieldByName('TIPO2').AsString := 'M';
          Post;
        end;
      ocadpesq.Next;
    end;

  with oCadastro.oTable do
    begin
      DisableControls;
      // first;

      if BMark <> nil then
        begin
          GotoBookMark(BMark);
          FreeBookmark(BMark);
        end
      else
        first;
    end;
  dsCadastro.DataSet := oCadastro.oTable;
  oCadastro.oTable.EnableControls;
  dsCadastro.DataSet.EnableControls;

end;

procedure TfrmDecimo.sbExcelClick(Sender: TObject);
const
  Letras: array [1 .. 15] of char = ('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H',
    'I', 'J', 'L', 'M', 'N', 'O', 'P');
var
  NumLinha, NumCol, ContLinha: Integer;
  LinhaStr: String;
  LCID: Integer;
  BMark: TBytes;
begin

  BMark := oCadastro.oTable.GetBookmark();
  oCadastro.oTable.DisableControls;

  try

    with SaveDialog1 do
      begin
        FileName := '';
        Filter := 'Documentos do Excel|*.XLS;Todos Arquivos|*.*';
        DefaultExt := 'XLS';
        Title := 'Exportação para o Excel';
        if Execute then
          begin
            LCID := GetUserDefaultLCID;
            with ExcelApplication1 do
              begin
                connect;
                try
                  Visible[LCID] := true;
                  Workbooks.Add(emptyparam, LCID);

                  with oCadastro.oTable do
                    begin
                      first;

                      ContLinha := 66;
                      NumLinha := 1;
                      while not(Eof) do
                        begin
                          if ContLinha > 65 then
                            begin
                              for NumCol :=
                                0 to DBGCadastro.Columns.Count - 1 do
                                begin
                                  LinhaStr := Inttostr(NumLinha);
                                  Range[Letras[NumCol + 1] + LinhaStr,
                                    Letras[NumCol + 1] + LinhaStr].Value2 :=
                                    VarArrayOf
                                    ([DBGCadastro.Columns.Items[NumCol]
                                    .Title.Caption]);
                                end;
                              ContLinha := 3;
                              Inc(NumLinha, 1);
                              continue;
                            end
                          else
                            begin
                              for NumCol :=
                                0 to DBGCadastro.Columns.Count - 1 do
                                begin
                                  LinhaStr := Inttostr(NumLinha);
                                  if DBGCadastro.Columns.Items[NumCol]
                                    .Field.DataType
                                    in [ftBCD, ftfloat, ftDate, ftLargeInt,ftInteger] then
                                    Range[Letras[NumCol + 1] + LinhaStr,
                                      Letras[NumCol + 1] + LinhaStr].Value2 :=
                                      VarArrayOf
                                      ([DBGCadastro.Columns.Items[NumCol]
                                      .Field.Value])
                                  else
                                    Range[Letras[NumCol + 1] + LinhaStr,
                                      Letras[NumCol + 1] + LinhaStr].Value2 :=
                                      VarArrayOf
                                      ([DBGCadastro.Columns.Items[NumCol]
                                      .Field.Text]);
                                end;
                            end;
                          // Inc(Contlinha,1);
                          Inc(NumLinha, 1);
                          Next;
                        end;
                      first;
                      for NumCol := 0 to DBGCadastro.Columns.Count - 1 do
                        begin
                          if DBGCadastro.Columns.Items[NumCol].Field.DataType
                            in [ftInteger, ftfloat, ftBCD] then
                            begin
                              // Range[Letras[numcol+1]+'1',Letras[numcol+1]+LinhaStr].ColumnWidth := DbgCadastro.Columns.Items[numcol].Field.DataSize;
                              Range[Letras[NumCol + 1] + '1',
                                Letras[NumCol + 1] + LinhaStr].NumberFormat :=
                                '#.##0,00_);(#.##0,00)';
                              // '#.##0_);(#.##0)';TNumericField(DbgCadastro.Columns.Items[numcol].Field).DisplayFormat;     //'#.##0_);(#.##0)';        end
                            end
                          else if DBGCadastro.Columns.Items[NumCol]
                            .Field.DataType in [ftDateTime, ftDate] then
                            begin
                              Range[Letras[NumCol + 1] + '1',
                                Letras[NumCol + 1] + LinhaStr].NumberFormat :=
                                'dd/mm/aaaa';
                            end;
                          // else
                          Range[Letras[NumCol + 1] + '1',
                            Letras[NumCol + 1] + LinhaStr].ColumnWidth :=
                            DBGCadastro.Columns.Items[NumCol].Width / 6;

                          with Range[Letras[NumCol + 1] + '1',
                            Letras[NumCol + 1] + LinhaStr].Font do
                            begin
                              Name := 'Arial';
                              // FontStyle := 'Itálico';
                              // Bold := true;
                              Size := DBGCadastro.Columns.Items[NumCol]
                                .Font.Size;
                            end;

                        end;
                    end;
                  ActiveWorkBook.SaveAs(FileName, OleVAriant(xlNormal), '', '',
                    false, false, xlNochange, xlUserResolution, false,
                    emptyparam, emptyparam, emptyparam, LCID);
                  Quit;
                finally
                  Disconnect;
                end;
              end;
          end;
      end;
  finally
    oCadastro.oTable.GotoBookMark(BMark);
    oCadastro.oTable.EnableControls;

  end;

end;

procedure TfrmDecimo.spExportaBBClick(Sender: TObject);
var
  tarquivo: string;
  Writer: TStreamWriter; // TFileStream;

  Buffer: System.RawByteString;
  escritos, i: int64;
  // streamleitura: TStringStream;
  ind: Integer;
  oReg: TRegRelatorio;
  olinha: string;
  j: Integer;
  BMark: TBytes;
  vlr: string;
begin
  if TipoCalc then
    SaveDialog1.FileName := 'DecimoBB_' + FormatDateTime('yyyy_MM',
      frmseldecimo.dtData1.Date)
  else
    SaveDialog1.FileName := 'AdiantDecBB_' + FormatDateTime('yyyy_MM',
      frmseldecimo.dtData1.Date);

  SaveDialog1.DefaultExt := 'txt';
  SaveDialog1.Filter := 'Documentos do Texto|*.txt;Todos Arquivos|*.*';

  if SaveDialog1.Execute() then
    begin
      tarquivo := SaveDialog1.FileName;
    end;
  // := File.CreateText(tarquivo);
  try
  Writer := TStreamWriter.Create(TFileStream.Create(tarquivo, fmCreate),
    TEncoding.ANSI);
  except
    ShowMessage('Não pude criar Arquivo txt');
    exit;
  end;
  // Do not flush after each writing, it is done automatically.
  Writer.AutoFlush := false;

  // Set the custom new-line to be Unix-compatible.
  // Writer.NewLine := #$0A;

  BMark := oCadastro.oTable.GetBookmark;
  oCadastro.oTable.DisableControls;
  if oCadastro.oTable.RecordCount < 1 then
    exit;
  BMark := oCadastro.oTable.GetBookmark;
  oCadastro.oTable.DisableControls;
  oCadastro.oTable.AfterScroll := nil;
  //
  oCadastro.oTable.Filter := '(DATA >= #' + FormatDateTime('dd/mm/yyyy',
    PrimeiroDiaMes(DataMes)) + '#) And ' + '(DATA <= #' +
    FormatDateTime('dd/mm/yyyy', UltimoDiaMes(DataMes)) + '#) And ' +
    ' (LANCADO = null) ';

  oCadastro.oTable.Filtered := true;
  oCadastro.oTable.first;
  with oCadastro.oTable do
    begin
      while not Eof do
        begin
          if (oCadastro.oTable.FieldByName('CODCAD').AsString = '8005') then
             vlr := '';
          if TipoCalc then
            // ptTruncRound
            vlr := FormateReaisBB(checkFloattostr(ptRound(FieldByName('SALDOVLR').asFloat,2)))
          else
            vlr := FormateReaisBB(checkfloattostr(ptRound(FieldByName('VLR').asFloat,2)));
          if (Strtofloat(vlr) <= 0) then
            begin
              Next;
              continue;
            end;
          if (trim(FieldByName('CONTA1').AsString) = '') then
            begin
              Next;
              continue;
            end;
          olinha := '';
          // Nome do favorecido
          olinha := PreencheEspaco(FieldByName('NOMECAD').AsString, 30);
          // tipo inscricao
          olinha := olinha + '1';
          // inscriçao cpf
          olinha := olinha + PreencheEspaco
            (TireHifen(FieldByName('Cpf').AsString), 14);
          // dia pagamento
          olinha := olinha + CompleteZeros
            (FormatDateTime('dd', frmseldecimo.dtData1.Date), 2);
          // mes pagamento
          olinha := olinha + CompleteZeros
            (FormatDateTime('mm', frmseldecimo.dtData1.Date), 2);
          // ano pagamento
          olinha := olinha + CompleteZeros(FormatDateTime('yyyy',
            frmseldecimo.dtData1.Date), 4);
          olinha := olinha + CompleteZeros(vlr, 15);

          // seu numero
          olinha := olinha + PreencheEspaco(' ', 20);

          // forma de pagamento
          olinha := olinha + '01';
          // finalidade do pagamento
          olinha := olinha + '  ';
          // linha += "  ";
          olinha := olinha + '30';
          // banco favoreciddo
          olinha := olinha + FieldByName('BANCO1').AsString;

          // agencia favoreciddo
          olinha := olinha + trim(FieldByName('AGENCIA1').AsString);

          // conta favorecida
          olinha := olinha + PreencheEspaco
            (TireHifen(FieldByName('CONTA1').AsString), 12);

          // indicador de emissão de aviso de cred
          olinha := olinha + '1';
          olinha := olinha + PreencheEspaco(FieldByName('END_RUA')
            .AsString, 30);
          olinha := olinha + PreencheEspaco(FieldByName('END_CID')
            .AsString, 20);
          olinha := olinha + PreencheEspaco
            (SoNumericoBB(FieldByName('END_CEP').AsString), 8);
          olinha := olinha + PreencheEspaco(FieldByName('END_UF').AsString, 2);
          olinha := olinha + '1';
          olinha := olinha + CHR($D) + CHR($A);
          for j := 1 to Length(olinha) do
            Writer.Write(olinha[j]);

          Next;
        end;
    end;
  oCadastro.oTable.Filtered := false;
  oCadastro.oTable.AfterScroll := MudeDetalhe;
  oCadastro.oTable.GotoBookMark(BMark);
  oCadastro.oTable.EnableControls;

  Writer.Flush();
  Writer.Close();
  Writer.BaseStream.Free;
  Writer.Free;

end;

end.
