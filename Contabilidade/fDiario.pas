unit fDiario;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Data.DB, Vcl.Grids, Vcl.DBGrids,
  Vcl.ExtCtrls, nTableAdo, MaskUtils,
  AdoDb, funcoes_conversao, func_ThreadExcel_Contab,
  funcoes_server, Vcl.ComCtrls, Vcl.StdCtrls, Vcl.Buttons, Vcl.OleServer,
  ExcelXP;

type
  TfrmDiario = class(TForm)
    Panel1: TPanel;
    pnTop: TPanel;
    DBDiario: TDBGrid;
    dsDiario: TDataSource;
    pnTitulo: TPanel;
    lbEmpresa: TLabel;
    sbExcel: TSpeedButton;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    sbConsulta: TSpeedButton;
    SaveDialog1: TSaveDialog;
    ExcelApplication1: TExcelApplication;
    Label2: TLabel;
    EdUltimaPagina: TEdit;
    lbThread: TLabel;
    ProgressBar1: TProgressBar;
    sbInterrompeExcel: TSpeedButton;
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure sbExcelClick(Sender: TObject);
    procedure sbConsultaClick(Sender: TObject);
    procedure dtData2Change(Sender: TObject);
    procedure NumCOntaGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure sbInterrompeExcelClick(Sender: TObject);

  private
    { Private declarations }
    ExportExcel: TExportExcel;

    adoBancos, adoPesqPlacon: TadoDataSet;
    adoResult: TadoDataSet;
    function Descricao(campodbf: string): String;

  public
    { Public declarations }
    Nome_Empresa: string;

    FiltroDiario: TAdoFiltroEspecial;
    adoDiario: TadoDataSet;
    procedure MonteDiario;
  end;

var
  frmDiario: TfrmDiario;

implementation

uses u_dmadofinan;

{$R *.dfm}
{ TfrmDiario }

procedure TfrmDiario.dtData2Change(Sender: TObject);
begin
  sbConsulta.Enabled := true;
end;

procedure TfrmDiario.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  //
  if (ExportExcel <> nil) then
  begin
    if not ExportExcel.Finished then
    begin
      ShowMessage('Espere acabar a Chamada Excel ou Interrompa!!!');
      Abort;
      exit;
    end;
  end;
  Action := CAFREE;

end;

procedure TfrmDiario.FormCreate(Sender: TObject);
var
  str: string;
  AdoMinDataPLacon: TadoDataSet;
begin
  //
  DBDiario.Visible := false;
  AdoMinDataPLacon := TadoDataSet.Create(nil);
  AdoMinDataPLacon := DEvolveQuery
    ('SELECT DATA as ULT_ATUAL,DESCRICAO FROM PLACON where (numconta = ''00000000'') and (DATA <> ctod(''''))',
    dmadofinan.PATH_CONTAB, '', AdoMinDataPLacon);
  if (AdoMinDataPLacon.RecordCount > 0) then
  begin
    // ultimaAtual_Balanco := AdoMinDataPLacon.FieldByName('ULT_ATUAL').AsDateTime;
    Nome_Empresa := AdoMinDataPLacon.FieldByName('DESCRICAO').AsString;
  end
  else
  begin
    ShowMessage('Falta registro Nome da Empresa');
    sbConsulta.Enabled := true;

  end;

  adoBancos := TadoDataSet.Create(self);
  adoPesqPlacon := TadoDataSet.Create(self);
  adoPesqPlacon := DEvolveQuery('SELECT numconta,DESC2 FROM placon WHERE ' +
    ' (substr(numconta, 6, 3) <> ''000'')', dmadofinan.PATH_CONTAB, '',
    adoPesqPlacon);

  str := 'SELECT nbanco, placon.desc2, contab,' +
    ' iif(LEN(alltrim(str(nbanco)))=1,''0''+alltrim(str(nbanco)),alltrim(str(nbanco))) BancoNum '
    + ' FROM bancos ,PLACON ' +
    ' where (bancos.contab = placon.numconta)  and contab <> '''' ' +
    ' order by banconum';

  adoBancos := DEvolveQuery(str, dmadofinan.PATH_CONTAB, '', adoBancos);
  FiltroDiario := TAdoFiltroEspecial.Create(self);
  lbEmpresa.Caption := Nome_Empresa;
  AdoMinDataPLacon.Destroy;
  dtData1.Date := PrimeiroDiaMes(Date);
  dtData2.Date := UltimoDiaMes(Date);

end;

procedure TfrmDiario.FormDestroy(Sender: TObject);
begin
  adoBancos.Destroy;
  adoPesqPlacon.Destroy;
  if FiltroDiario <> nil then

    FiltroDiario.Destroy;
end;

procedure TfrmDiario.MonteDiario;
  function DevolveNumConta(desc2: string): string;
  var
    numbanco: integer;
    conta: string;
  begin
    result := '';
    numbanco := 0;
    if (Length(trim(desc2)) = 2) then
    begin
      // bancos
      try
        if eNumerico(trim(desc2)) then
          numbanco := strtoint(trim(desc2));
      except
      end;
    end;

    if numbanco <> 0 then
    begin
      // bancos
      adoBancos.filter := 'NBANCO =  ' + inttostr(numbanco);
      adoBancos.filtered := true;
      if (adoBancos.RecordCount > 0) and
        (adoBancos.FieldByName('CONTAB').AsString <> '') then
        conta := adoBancos.FieldByName('CONTAB').AsString
      else
      begin
        ShowMessage('Erro Conta:' + desc2);
        exit;
      end;
    end
    else
    begin
      adoPesqPlacon.filter := 'DESC2 = ' + QUotedStr(desc2);
      adoPesqPlacon.filtered := true;
      if (adoPesqPlacon.RecordCount > 0) then
        conta := adoPesqPlacon.FieldByName('NUMCONTA').AsString
      else
      begin
        ShowMessage('Erro Conta:' + desc2);
        exit;
      end;

    end;
    result := conta;
  end;
  function ENumContaBanco(numconta: string): Boolean;
  begin
    result := false;
    adoBancos.filter := 'CONTAB =  ' + QUotedStr(numconta);
    adoBancos.filtered := true;
    if (adoBancos.RecordCount > 0) then
      result := true;
  end;

var
  strdebitomov, strcreditomov, tdesc2: string;
  strBcodebitomov, strBcocreditomov: string;
  inicio, fim: string;
  tconta: string;
  adoDebito: TadoDataSet;
  adoCredito: TadoDataSet;

  desc2, conta, contrapartida, condicaogeral: string;
  i: integer;
  campo: TField;
  sdoCalc: double;
  vCursor: TCursor;
  numbanco: integer;
  bancoSim: Boolean;
begin

  //
  try
    vCursor := Screen.Cursor;
    Screen.Cursor := crHourGlass;

    if (adoResult <> nil) then
      adoResult.Destroy;
    adoResult := TadoDataSet.Create(self);

    adoResult.Recordset := nil;
    adoResult.Fields.Clear;
    with adoResult.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adoResult.FieldDefs.AddFieldDef do
    begin
      Name := 'DEBITONUM'; //
      DataType := ftString;
      size := 8;
    end;
    with adoResult.FieldDefs.AddFieldDef do
    begin
      Name := 'CREDITONUM'; //
      DataType := ftString;
      size := 8;
    end;
    with adoResult.FieldDefs.AddFieldDef do
    begin
      Name := 'CONTADEB'; //
      DataType := ftString;
      size := 25;
    end;
    with adoResult.FieldDefs.AddFieldDef do
    begin
      Name := 'CONTACRE'; //
      DataType := ftString;
      size := 25;
    end;

    with adoResult.FieldDefs.AddFieldDef do
    begin
      Name := 'VALOR';
      DataType := ftBCD;
    end;

    with adoResult.FieldDefs.AddFieldDef do
    begin
      Name := 'DOC'; //
      DataType := ftString;
      size := 13;
    end;

    with adoResult.FieldDefs.AddFieldDef do
    begin
      Name := 'HIST'; // cod material
      DataType := ftString;
      size := 40;
    end;

    adoResult.CreateDataSet;
    inicio := QUotedStr(formatDateTime('mm/dd/yyyy', dtData1.Date));
    fim := QUotedStr(formatDateTime('mm/dd/yyyy', dtData2.Date));

    conta := 'MOVFIN.DEBITO';
    contrapartida := 'MOVFIN.CREDITO';
    strdebitomov := 'SELECT  movfin.data, movfin.valor,' + conta +
      ' AS CONTADEB,' + contrapartida +
      ' AS CONTACRE, movfin.hist, movfin.doc FROM  movfin, placon' +
      ' WHERE    ' + conta + ' = placon.desc2 AND ' +
      ' (movfin.data BETWEEN ctod(' + inicio + ') AND ctod(' + fim + ')) AND ' +
      '(' + contrapartida + ' IN (SELECT DISTINCT desc2 FROM placon Placon_1 ' +
      ' WHERE (SUBS(numconta, 6, 3) <> ''000'')) OR ' + contrapartida +
      ' = '''') AND (' + conta + ' <> '''') ';

    contrapartida := 'MOVFIN.DEBITO';
    conta := 'MOVFIN.CREDITO';

    strcreditomov := 'SELECT  movfin.data, movfin.valor,' + conta +
      ' AS CONTACRE,' + contrapartida +
      ' AS CONTADEB, movfin.hist, movfin.doc FROM  movfin, placon' +
      ' WHERE    ' + conta + ' = placon.desc2 AND ' +
      ' (movfin.data BETWEEN ctod(' + inicio + ') AND ctod(' + fim + ')) AND ' +
      '(' + contrapartida + ' IN (SELECT DISTINCT desc2 FROM placon Placon_1 ' +
      ' WHERE (SUBS(numconta, 6, 3) <> ''000'')) OR ' + contrapartida +
      ' = '''') AND (' + conta + ' <> '''') ';

    contrapartida := 'MOVFIN.credito';
    conta := 'MOVFIN.debito';

    condicaogeral := '(movfin.data BETWEEN ctod(' + inicio + ') AND ctod(' + fim
      + ')) AND ' + '(subs(placon.numconta, 6,3) <> ''000'')';

    strBcodebitomov := 'SELECT  movfin.data, movfin.valor, ' + conta +
      ' as CONTADEB ,' + contrapartida +
      ' as CONTACRE,  movfin.hist, movfin.doc ' + ' FROM   movfin, placon ' +
      ' WHERE   ' + conta + ' = placon.desc2 AND  ' + '(' + condicaogeral +
      ' AND (LEN(alltrim(' + contrapartida + '))=2)   AND (Val(alltrim(' +
      contrapartida +
      ')) IN (SELECT bancos.nbanco FROM  bancos, placon placon3 ' +
      ' WHERE        bancos.contab = placon3.numconta AND (bancos.contab <> ''''))))'
      + ' ORDER BY movfin.data, movfin.doc ';

    conta := 'MOVFIN.credito';
    contrapartida := 'MOVFIN.debito';
    condicaogeral := '(movfin.data BETWEEN ctod(' + inicio + ') AND ctod(' + fim
      + ')) AND ' + '(subs(placon.numconta, 6,3) <> ''000'')';

    strBcocreditomov := 'SELECT  movfin.data, movfin.valor, ' + conta +
      ' as CONTACRE,' + contrapartida +
      ' as CONTADEB ,  movfin.hist, movfin.doc ' + ' FROM   movfin, placon ' +
      ' WHERE    ' + conta + ' = placon.desc2 AND  ' +
    // contas financeiras
      '(' + condicaogeral + ' AND (LEN(alltrim(' + contrapartida +
      '))=2)   AND (Val(alltrim(' + contrapartida +
      ')) IN (SELECT bancos.nbanco FROM  bancos, placon placon3 ' +
      ' WHERE        bancos.contab = placon3.numconta AND (bancos.contab <> '''')))) '
      + ' ORDER BY movfin.data, movfin.doc ';

    {
    }

    adoDebito := TadoDataSet.Create(nil);
    adoDebito := DEvolveQuery(strdebitomov, dmadofinan.PATH_CONTAB, '',
      adoDebito);

    while not adoDebito.eof do
    begin

      adoResult.Append;
      for i := 0 to adoDebito.FieldDefs.Count - 1 do
      begin
        if adoResult.FindField(adoDebito.FieldDefs[i].Name) <> nil then
          adoResult.FieldByName(adoDebito.FieldDefs[i].Name).Value :=
            adoDebito.FieldByName(adoDebito.FieldDefs[i].Name).Value;
      end;

      adoResult.POst;
      adoDebito.Next;
    end;

    adoCredito := TadoDataSet.Create(nil);
    adoCredito := DEvolveQuery(strcreditomov, dmadofinan.PATH_CONTAB, '',
      adoCredito);
    while not adoCredito.eof do
    begin

      adoResult.Append;
      for i := 0 to adoCredito.FieldDefs.Count - 1 do
      begin
        if adoResult.FindField(adoCredito.FieldDefs[i].Name) <> nil then
          adoResult.FieldByName(adoCredito.FieldDefs[i].Name).Value :=
            adoCredito.FieldByName(adoCredito.FieldDefs[i].Name).Value;
      end;
      adoResult.POst;
      adoCredito.Next;
    end;
    adoDebito.Destroy;
    adoCredito.Destroy;

    adoDebito := TadoDataSet.Create(nil);
    adoDebito := DEvolveQuery(strBcodebitomov, dmadofinan.PATH_CONTAB, '',
      adoDebito);
    /// / bancos
    while not adoDebito.eof do
    begin
      if ENumContaBanco(DevolveNumConta(adoDebito.FieldByName('CONTADEB')
        .AsString)) then
      begin
        adoDebito.Edit;
        adoDebito.FieldByName('CONTADEB').AsString := '';
        adoDebito.POst;
      end;

      adoResult.Append;
      for i := 0 to adoDebito.FieldDefs.Count - 1 do
      begin
        if adoResult.FindField(adoDebito.FieldDefs[i].Name) <> nil then
          adoResult.FieldByName(adoDebito.FieldDefs[i].Name).Value :=
            adoDebito.FieldByName(adoDebito.FieldDefs[i].Name).Value;
      end;

      adoResult.POst;
      adoDebito.Next;
    end;

    adoCredito := TadoDataSet.Create(nil);
    adoCredito := DEvolveQuery(strBcocreditomov, dmadofinan.PATH_CONTAB, '',
      adoCredito);
    while not adoCredito.eof do
    begin
      if ENumContaBanco(DevolveNumConta(adoCredito.FieldByName('CONTACRE')
        .AsString)) then
      begin
        adoCredito.Edit;
        adoCredito.FieldByName('CONTACRE').AsString := '';
        adoCredito.POst;
      end;

      adoResult.Append;
      for i := 0 to adoCredito.FieldDefs.Count - 1 do
      begin
        if adoResult.FindField(adoCredito.FieldDefs[i].Name) <> nil then
          adoResult.FieldByName(adoCredito.FieldDefs[i].Name).Value :=
            adoCredito.FieldByName(adoCredito.FieldDefs[i].Name).Value;
      end;
      adoResult.POst;
      adoCredito.Next;
    end;

    adoResult.Sort := 'CONTADEB';
    adoResult.filter := '(CONTADEB <> '''')';
    adoResult.filtered := true;
    adoResult.First;
    while not adoResult.eof do
    begin
      conta := '';
      tdesc2 := adoResult.FieldByName('CONTADEB').AsString;
      conta := DevolveNumConta(tdesc2);
      while (tdesc2 = adoResult.FieldByName('CONTADEB').AsString) and
        (not adoResult.eof) do
      begin
        adoResult.Edit;
        adoResult.FieldByName('DEBITONUM').AsString := conta;
        adoResult.POst;
        adoResult.Next;
      end;
    end;

    adoResult.Sort := 'CONTACRE';
    adoResult.filter := '(CONTACRE <> '''')';
    adoResult.filtered := true;
    adoResult.First;
    while not adoResult.eof do
    begin
      tdesc2 := adoResult.FieldByName('CONTACRE').AsString;
      conta := DevolveNumConta(tdesc2);

      while (tdesc2 = adoResult.FieldByName('CONTACRE').AsString) and
        (not adoResult.eof) do
      begin
        adoResult.Edit;
        adoResult.FieldByName('CREDITONUM').AsString := conta;
        adoResult.POst;
        adoResult.Next;
      end;
    end;

    adoResult.filter := '';
    adoResult.filtered := false;
    adoResult.Sort := 'DATA,DOC';
    adoResult.First;
    if adoResult.RecordCount = 0 then
      exit;
    try
      try
        FiltroDiario := TAdoFiltroEspecial.Create(self);
        FiltroDiario.oTable := adoResult;

        FiltroDiario.DBGrid := frmDiario.DBDiario;
        dsDiario.DataSet := FiltroDiario.oTable;
        FiltroDiario.DBGrid.DataSource := dsDiario;

        with FiltroDiario do
        begin
          campo := oTable.FindField('DEBITONUM');
          if campo <> nil then
          begin
            campo.onGetText := NumCOntaGetText;
          end;

          campo := oTable.FindField('CREDITONUM');
          if campo <> nil then
          begin
            campo.onGetText := NumCOntaGetText;
          end;

          Campos.Add('DATA');
          Campos.Cabecalho[Campos.Count - 1] := 'DATA';
          Campos.Tamanho[Campos.Count - 1] := 10;

          Campos.Add('DOC');
          Campos.Cabecalho[Campos.Count - 1] := 'DOC ';
          Campos.Tamanho[Campos.Count - 1] := 10;

          Campos.Add('DEBITONUM');
          Campos.Cabecalho[Campos.Count - 1] := 'CONTA DEBITO';
          Campos.Tamanho[Campos.Count - 1] := 15;
          // Campos.Soma[Campos.Count - 1] := true;

          Campos.Add('CREDITONUM');
          Campos.Cabecalho[Campos.Count - 1] := 'CONTA CREDITO';
          Campos.Tamanho[Campos.Count - 1] := 15;
          // Campos.Soma[Campos.Count - 1] := true;

          Campos.Add('HIST');
          Campos.Cabecalho[Campos.Count - 1] := 'HISTORICO';
          Campos.Tamanho[Campos.Count - 1] := 40;

          Campos.Add('VALOR');
          Campos.Cabecalho[Campos.Count - 1] := 'V A L O R';
          Campos.Tamanho[Campos.Count - 1] := 16;

        end;
        FiltroDiario.ConfigureDBGrid;
        FiltroDiario.DBGrid.Visible := true;
        FiltroDiario.oTable.First;
        with FiltroDiario.oTable do
        begin
          with FieldByName('VALOR') as TBCDField do
          begin
            DisplayFormat := '######,###,##0.00';
          end;
          with FieldByName('VALOR') as TBCDField do
          begin
            DisplayFormat := '######,###,##0.00';
          end;

        end;

      finally
      end;
      Screen.Cursor := vCursor;

    finally

    end;
  finally
    Screen.Cursor := vCursor;
  end;

  //
end;

procedure TfrmDiario.NumCOntaGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  Text := Descricao((Sender as TField).AsString);

end;

function TfrmDiario.Descricao(campodbf: string): String;
var
  lit: string;
  n, n1: integer;
  Descricao: string;
begin
  lit := campodbf;
  if trim(lit) <> '' then
  begin
    if (Copy(campodbf, 6, 3) <> '000') then
      lit := FormatMaskText('9.9.9.99.999;0', campodbf);
  end;
  result := lit;
end;

procedure TfrmDiario.sbConsultaClick(Sender: TObject);
begin

  DBDiario.Visible := false;
  sbConsulta.Enabled := false;
  if FiltroDiario <> nil then
    FiltroDiario.Destroy;
  FiltroDiario := nil;
  MonteDiario;
end;

procedure TfrmDiario.sbInterrompeExcelClick(Sender: TObject);
begin
  if (ExportExcel <> nil) then
  begin
    if not ExportExcel.Finished then
    begin
      ExportExcel.Terminate;
    end;
  end;

end;

procedure TfrmDiario.sbExcelClick(Sender: TObject);
var
  tperiodo: string;
  ListaTotal: TStrings;
  ultimafolha: integer;
  vCursor: TCursor;
  oreldiario: TExcel_Diario;

begin

  // vCursor := Screen.Cursor;
  // Screen.Cursor := crHourGlass;
  if (ExportExcel <> nil) then
  begin
    if not ExportExcel.Finished then
    begin
      ShowMessage('Espere acabar a chamada anterior');
      exit;
    end;
  end;

  with SaveDialog1 do
  begin
    FileName := '';
    filter := 'Documentos do Excel|*.XLS;Todos Arquivos|*.*';
    DefaultExt := 'XLS';
    Title := 'Exportação para o Excel';
    if not Execute then
    begin
      exit;

    end;
  end;

  ultimafolha := 0;
  if EdUltimaPagina.Text <> '' then
  begin
    try
      ultimafolha := strtoint(EdUltimaPagina.Text);
    except

    end;
  end;
  ListaTotal := TStringList.Create;
  tperiodo := uppercase(formatDateTime('mmmm/yyyy', dtData2.Date));
  // func_Excel_Contab
  try
   /// ProgressBar1.Visible := true;
     sbExcel.Enabled := false;
    try
      { oreldiario := TExcel_Diario.create(ExcelApplication1,FiltroDiario.oTable, FiltroDiario.DBGrid);
        if (oreldiario.DiarioExportaExcel(Nome_Empresa,
        '***    D I A R I O  D E  C O N T A B I L I D A D E    ***', tperiodo,
        ultimafolha,  SaveDialog1,
        ListaTotal) = false) then
        ShowMessage('Feche o Excel Ativo e Tente Outra Vez');
      }
      // chamando por threads;;;;;

      ExportExcel := TExportExcel.Create(true);

      ExportExcel.CreateTExcel_Diario(FiltroDiario.oTable, FiltroDiario.DBGrid);
      ExportExcel.FileName := SaveDialog1.FileName;
      ExportExcel.tperiodo := tperiodo;
      ExportExcel.ultimafolha := ultimafolha;
      ExportExcel.titulo :=
        '***    D I A R I O  D E  C O N T A B I L I D A D E    ***';
      ExportExcel.Nome_Empresa := Nome_Empresa;
      sbInterrompeExcel.Visible := true;

    //  ExportExcel.FreeOnTerminate := true;
      ExportExcel.Resume;

    except
      ShowMessage('Erro no Excel');
      sbExcel.Enabled := true;
    end;
  finally
    // Screen.Cursor := vCursor;
    // ProgressBar1.Visible := false;
  end;
  // repete cabecalhos...

  // ExportExcel.Cre
  // Passando os parametros para a classe do Threds
  { //Serve para identificar a forma da condição do filtro do sql
    ExportExcel.bTodosServ := chkTodosservicos.Checked;
    ExportExcel.bDataEmissaoDesc := chkDataEmissaoDESC.Checked;
    ExportExcel.bSelectDia := rbselectdia.Checked;
    ExportExcel.bSelectSemana := rbSelectSemana.Checked;
    ExportExcel.bSelectMes := rbSelectMes.Checked;
    if bChkDateEmissao = True then
    begin
    ExportExcel.bChkDate := bChkDateEmissao;
    ExportExcel.DataEmissao := dt_emissao.Date;
    case rgFiltro.ItemIndex of
    0: begin
    ExportExcel.bCondutores := True;
    ExportExcel.sCondutores := lbCondutor.KeyValue;
    end;
    1: begin
    ExportExcel.bClientes   := True;
    ExportExcel.sClientes   := lbClientes.KeyValue;
    end;
    2: ExportExcel.bData      := True;
    end;
    end;
    if (dataini.Date <> 0) and (datafin.Date <> 0) then
    begin
    ExportExcel.DataIni := dataini.Date;
    ExportExcel.DataFin := datafin.Date;
    end; }
  //
end;

end.
