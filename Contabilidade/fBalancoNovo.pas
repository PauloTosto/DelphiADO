unit fBalancoNovo;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.ExtCtrls, nTableAdo, MaskUtils,
  AdoDb,
  Vcl.Buttons, Vcl.StdCtrls, Vcl.ComCtrls, funcoes_server, Data.DB, Vcl.Grids,
  Vcl.DBGrids, func_excel_Contab,  func_Threadexcel_Contab,
  System.JSON, AdoParsePt, System.Actions, Vcl.ActnList, Vcl.DBActns,
  Vcl.OleServer, ExcelXP, funcoes_conversao,ComObj;

type

  TobjSoma = class(TObject)
    val1, val2, val3: double;
    oMark: TBytes;
  end;

  TMark = class(TObject)
    oMark: TBytes;
  end;

  TDataCompara = class(TObject)
    odata: TDate;
  end;

  TFrmBalancoNovo = class(TForm)
    Panel1: TPanel;
    pnFiltro: TPanel;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    rgTipoBalanco: TRadioGroup;
    EdGrupoContas: TEdit;
    Label1: TLabel;
    rgTodasContas: TRadioGroup;
    EdUltimaPagina: TEdit;
    Label2: TLabel;
    sbConsulta: TSpeedButton;
    DBGrid1: TDBGrid;
    DataSource1: TDataSource;
    ActionList1: TActionList;
    acRazao: TDataSetInsert;
    sbRazao: TSpeedButton;
    sbExcel: TSpeedButton;
    acExcel: TDataSetInsert;
    SaveDialog1: TSaveDialog;
    ExcelApplication1: TExcelApplication;
    sbDiario: TSpeedButton;
    acEncerraBal: TDataSetInsert;
    ProgressBar1: TProgressBar;
    lbThread: TLabel;
    sbInterrompeExcel: TSpeedButton;
    procedure sbConsultaClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure PlaconGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure EdGrupoContasChange(Sender: TObject);
    procedure dtData1Change(Sender: TObject);
    procedure rgTodasContasClick(Sender: TObject);
    procedure dtData2Click(Sender: TObject);
    procedure acRazaoUpdate(Sender: TObject);
    procedure acRazaoExecute(Sender: TObject);
    procedure rgTipoBalancoClick(Sender: TObject);
    procedure acExcelUpdate(Sender: TObject);
    procedure acExcelExecute(Sender: TObject);
    procedure acEncerraBalUpdate(Sender: TObject);
    procedure acEncerraBalExecute(Sender: TObject);
    procedure sbInterrompeExcelClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);

  private
    { Private declarations }

      ExportExcel: TExportExcel;

    ultimaAtual_Balanco: TDate;
    Mat_Sint: TStrings;
    Nome_Empresa: string;
    function Sele_Balanco(): Boolean;
    function Descricao(DataSet: TDAtaSet): String;

    function DescarregaTotais(oLista_Sint: TStrings): Boolean;
    procedure MonteRazao(campodbf: String);

  //  procedure MonteDiario();


    procedure MonteGrids;
  public
    { Public declarations }
    oFiltro: TAdoFiltroEspecial;
    adoBancos, adoPLacon, adoMovFIn, adoPesqPlacon: TadoDAtaSet;

    adoDebitoMov, AdoCreditoMov, AdoDebitoAnt, AdoCreditoAnt: TadoDAtaSet;
    BcoDebitoMov, BcoCreditoMov, BcoDebitoAnt, BcoCreditoAnt: TadoDAtaSet;

    GrauBalanco: string;
    Grupo_Balanco: string;

  end;

function AdoQuery(diretorio: String; strselect: string; indexname: string = '')
  : TJSONArray;

var
  FrmBalancoNovo: TFrmBalancoNovo;

implementation

uses u_dmadoFinan, frazao, fdiario;

{$R *.dfm}
{ TFrmBalanco }

procedure TFrmBalancoNovo.FormClose(Sender: TObject; var Action: TCloseAction);
begin
//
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

procedure TFrmBalancoNovo.FormCreate(Sender: TObject);
var
  str: string;
begin
  adoDebitoMov := TadoDAtaSet.Create(self);
  AdoCreditoMov := TadoDAtaSet.Create(self);
  AdoDebitoAnt := TadoDAtaSet.Create(self);
  AdoCreditoAnt := TadoDAtaSet.Create(self);

  BcoDebitoMov := TadoDAtaSet.Create(self);
  BcoCreditoMov := TadoDAtaSet.Create(self);
  BcoDebitoAnt := TadoDAtaSet.Create(self);
  BcoCreditoAnt := TadoDAtaSet.Create(self);

  adoMovFIn := TadoDAtaSet.Create(self);
  adoBancos := TadoDAtaSet.Create(self);
  adoPesqPlacon := TadoDAtaSet.Create(self);
  adoPesqPlacon := DEvolveQuery('SELECT numconta,DESC2 FROM placon WHERE ' +
    ' (substr(numconta, 6, 3) <> ''000'')', dmadofinan.PATH_CONTAB, '',
    adoPesqPlacon);

  adoPLacon := TadoDAtaSet.Create(self);
  str := 'SELECT * FROM PLACON WHERE numconta = null';
  adoPLacon := DEvolveQuery(str, dmadofinan.PATH_CONTAB, '', adoPLacon);

  str := 'SELECT nbanco, placon.desc2, contab,' +
    ' iif(LEN(alltrim(str(nbanco)))=1,''0''+alltrim(str(nbanco)),alltrim(str(nbanco))) BancoNum '
    + ' FROM bancos ,PLACON ' +
    ' where (bancos.contab = placon.numconta)  and contab <> '''' ' +
    ' order by banconum';

  adoBancos := DEvolveQuery(str, dmadofinan.PATH_CONTAB, '', adoBancos);

  oFiltro := TAdoFiltroEspecial.Create(self);
  with oFiltro do
  begin
    oTable := adoPLacon;
    DataSource1.DataSet := oTable;
    DBGrid := DBGrid1;
    DBGrid.DataSource := DataSource1;
  end;
  DBGrid1.Visible := false;
  Mat_Sint := TStringList.Create;

  dtData1.Date := PrimeiroDiaMes(Date);
  dtData2.Date := UltimoDiaMes(Date);

end;

function AdoQuery(diretorio: String; strselect: string; indexname: string = '')
  : TJSONArray;
var
  ADODataSet1: TadoDAtaSet;
  ConnStr: WideString;
  ojson: ClassAdoParse;
begin
  ConnStr := 'Provider=VFPOLEDB.1;Data Source =' + diretorio + ';';
  ADODataSet1 := TadoDAtaSet.Create(nil); // CoRecordSet.Create;
  // AdoDataSet1.Connection := AdoConnection1;
  ADODataSet1.ConnectionString := ConnStr;
  ADODataSet1.CommandType := CmdText;
  ADODataSet1.CommandText := strselect;
  ADODataSet1.CursorLocation := clUseClient;
  if (indexname <> '') then
    ADODataSet1.indexname := indexname;
  ADODataSet1.Active := true;

  ojson := ClassAdoParse.Create;
  result := ojson.AdoDataSettoJson(ADODataSet1);

  ADODataSet1.Active := false;
  // ADOConnection1.Connected := false;
  ADODataSet1.Destroy;
  ojson.Free;
end;

procedure TFrmBalancoNovo.FormDestroy(Sender: TObject);
begin
  //
  adoPesqPlacon.Destroy;
  adoBancos.Destroy;
  if oFiltro <> nil then
    oFiltro.Destroy;
  // adoPLacon.Destroy;
  Mat_Sint.Free;
  adoDebitoMov.Destroy;
  AdoCreditoMov.Destroy;
  AdoDebitoAnt.Destroy;
  AdoCreditoAnt.Destroy;
  BcoDebitoMov.Destroy;
  BcoCreditoMov.Destroy;
  BcoDebitoAnt.Destroy;
  BcoCreditoAnt.Destroy;

end;

procedure TFrmBalancoNovo.MonteGrids;
var
  campo: TField;
begin
  //
  oFiltro.Campos.Clear;

  with oFiltro do
  begin
    campo := oTable.FindField('NUMCONTA');
    if campo <> nil then
    begin
      campo.onGetText := PlaconGetText;
    end;
    Campos.Add('NUMCONTA');
    Campos.Cabecalho[Campos.Count - 1] := 'Descrição';
    Campos.Tamanho[Campos.Count - 1] := 50;
    Campos.Add('VAL1');
    Campos.Cabecalho[Campos.Count - 1] := 'Sdo Anterior';
    Campos.Tamanho[Campos.Count - 1] := 16;
    Campos.Add('VAL2');
    Campos.Cabecalho[Campos.Count - 1] := 'Credito';
    Campos.Tamanho[Campos.Count - 1] := 16;
    Campos.Add('VAL3');
    Campos.Cabecalho[Campos.Count - 1] := 'Debito';
    Campos.Tamanho[Campos.Count - 1] := 16;
    Campos.Add('SDOVIRTUAL');
    Campos.Cabecalho[Campos.Count - 1] := 'Sdo Atual';
    Campos.Tamanho[Campos.Count - 1] := 16;

  end;

end;

procedure TFrmBalancoNovo.MonteRazao(campodbf: String);
var
  strdebitomov, strcreditomov, tdesc2: string;
  strBcodebitomov, strBcocreditomov: string;
  inicio, fim: string;
  tconta: string;
  adoDebito: TadoDAtaSet;
  adoCredito: TadoDAtaSet;
  adoResult: TadoDAtaSet;
  conta, contrapartida, condicaogeral: string;
  i: integer;
  ofrmRazao: TfrmRazao;
  oFiltroRAz: TAdoFiltroEspecial;
  campo: TField;
  sdoCalc: double;
  vCursor: TCursor;
begin

  //
  try
    vCursor := Screen.Cursor;
    Screen.Cursor := crHourGlass;

    if (adoResult <> nil) then
      adoResult.Destroy;
    adoResult := TadoDAtaSet.Create(self);

    adoResult.Recordset := nil;
    adoResult.Fields.Clear;
    with adoResult.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adoResult.FieldDefs.AddFieldDef do
    begin
      Name := 'CONTA'; //
      DataType := ftString;
      size := 25;
    end;
    with adoResult.FieldDefs.AddFieldDef do
    begin
      Name := 'CONTRA'; //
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
      Name := 'VALORDEB';
      DataType := ftBCD;
    end;
    with adoResult.FieldDefs.AddFieldDef do
    begin
      Name := 'VALORCRE';
      DataType := ftBCD;
    end;

    with adoResult.FieldDefs.AddFieldDef do
    begin
      Name := 'SDO';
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
      Name := 'TIPO'; //
      DataType := ftString;
      size := 1; // D ou C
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

    tdesc2 := ''; // fazer
    adoBancos.filter := 'CONTAB =  ' + QUotedStr(campodbf);
    adoBancos.filtered := true;
    if (adoBancos.RecordCount > 0) then
    begin
      tdesc2 := adoBancos.FieldByName('BANCONUM').AsString +
        StringofChar(' ', 23);
      conta := 'DEBITO';
      contrapartida := 'CREDITO';
      condicaogeral := ' ( LEN(ALLTRIM(' + conta + ')) = 2) AND ' +
        '(movfin.data BETWEEN ctod(' + inicio + ') AND ctod(' + fim + ')) AND '
        + ' (Val(alltrim(' + conta + ')) IN ' +
        ' (SELECT DISTINCT bancos_1.nbanco   FROM  bancos bancos_1, placon placon3 '
        + ' WHERE        bancos_1.contab = placon3.numconta AND (bancos_1.contab <> ''''))) ';

      strdebitomov := 'SELECT  movfin.data, movfin.valor, ' + conta +
        ' as Conta, ' + contrapartida + ' as CONTRA,  movfin.hist, movfin.doc '
        + ' FROM  movfin ' + ' WHERE ' + conta + ' = ' + QUotedStr(tdesc2) +
        ' AND ( ' + '(' + condicaogeral + ' AND (' + contrapartida +
        ' = '''')) OR  ' + '(' + condicaogeral + ' AND (SUBS(' + contrapartida +
        ',1,1) <> ''*'') AND ' + '(' + contrapartida +
        ' IN (SELECT DISTINCT desc2 FROM  placon Placon_2 ' +
        ' WHERE (SUBS(numconta, 6, 3) <> ''000''))))) ' +
        ' ORDER BY movfin.data, movfin.doc ';

      contrapartida := 'DEBITO';
      conta := 'CREDITO';
      condicaogeral := '( LEN(ALLTRIM(' + conta + ')) = 2) AND ' +
        '(movfin.data BETWEEN ctod(' + inicio + ') AND ctod(' + fim + ')) AND '
        + ' (Val(alltrim(' + conta + ')) IN ' +
        ' (SELECT DISTINCT bancos_1.nbanco   FROM  bancos bancos_1, placon placon3 '
        + ' WHERE        bancos_1.contab = placon3.numconta AND (bancos_1.contab <> ''''))) ';

      strcreditomov := 'SELECT  movfin.data, movfin.valor, ' + conta +
        ' as Conta,' + contrapartida + ' as CONTRA,  movfin.hist, movfin.doc ' +
        ' FROM  movfin ' + ' WHERE ' + conta + ' = ' + QUotedStr(tdesc2) +
        ' AND ( ' + '(' + condicaogeral + ' AND (' + contrapartida +
        ' = '''')) OR  ' + '(' + condicaogeral + ' AND (SUBS(' + contrapartida +
        ',1,1) <> ''*'') AND ' + '(' + contrapartida +
        ' IN (SELECT DISTINCT desc2 FROM  placon Placon_2 ' +
        ' WHERE (SUBS(numconta, 6, 3) <> ''000'')))) ) ' +
        ' ORDER BY movfin.data, movfin.doc ';

    end
    else
    begin
      tdesc2 := oFiltro.oTable.FieldByName('DESC2').AsString;

      contrapartida := 'credito';
      conta := 'debito';
      { condicaogeral := '(' + conta + ' = ' + QUotedStr(tdesc2) + ') AND ' +
        '(alltrim(' + conta + ') <> '''') AND ' + '(movfin.data BETWEEN ctod(' +
        inicio + ') AND ctod(' + fim + ')) AND ' +
        '(subs(placon.numconta, 6,3) <> ''000'')'; }

      condicaogeral := '(' + conta + ' = ' + QUotedStr(tdesc2) + ') AND ' +
        '(movfin.data BETWEEN ctod(' + inicio + ') AND ctod(' + fim + ')) AND '
        + '(subs(placon.numconta, 6,3) <> ''000'')';

      strdebitomov :=
        'SELECT  movfin.data, movfin.valor, placon.numconta as Conta,' +
        contrapartida + ' as CONTRA,  movfin.hist, movfin.doc ' +
        ' FROM   movfin, placon ' + ' WHERE   ' + conta +
        ' = placon.desc2 AND ( ' +
      // contas financeiras
        '(' + condicaogeral + ' AND (LEN(alltrim(' + contrapartida +
        '))=2)   AND (Val(alltrim(' + contrapartida +
        ')) IN (SELECT bancos.nbanco FROM  bancos, placon placon3 ' +
        ' WHERE        bancos.contab = placon3.numconta AND (bancos.contab <> '''')))) OR '
        +
      //
        '(' + condicaogeral + ' AND (SUBS(' + contrapartida +
        ',1,1) <> ''*'') AND (' + contrapartida +
        ' IN (SELECT desc2 FROM  placon placon2 WHERE ' +
        '(subs(numconta, 6, 3) <> ''000''))) ) ' +

        ' OR ' + '(' + condicaogeral + ' AND (alltrim(' + contrapartida +
        ') = '''')) ) ' +

        ' ORDER BY movfin.data, movfin.doc ';

      conta := 'credito';
      contrapartida := 'debito';
      condicaogeral := '(' + conta + ' = ' + QUotedStr(tdesc2) + ') AND ' +
        '(movfin.data BETWEEN ctod(' + inicio + ') AND ctod(' + fim + ')) AND '
        + '(subs(placon.numconta, 6,3) <> ''000'')';

      strcreditomov :=
        'SELECT  movfin.data, movfin.valor, placon.numconta as Conta,' +
        contrapartida + ' as CONTRA,  movfin.hist, movfin.doc ' +
        ' FROM   movfin, placon ' + ' WHERE    ' + conta +
        ' = placon.desc2 AND ( ' +
      // contas financeiras
        '(' + condicaogeral + ' AND (LEN(alltrim(' + contrapartida +
        '))=2)   AND (Val(alltrim(' + contrapartida +
        ')) IN (SELECT bancos.nbanco FROM  bancos, placon placon3 ' +
        ' WHERE        bancos.contab = placon3.numconta AND (bancos.contab <> '''')))) OR '
        +
      //
        '(' + condicaogeral + ' AND (SUBS(' + contrapartida +
        ',1,1) <> ''*'') AND (' + contrapartida +
        ' IN (SELECT desc2 FROM  placon placon2 WHERE ' +
        '(subs(numconta, 6, 3) <> ''000'')))) ' +

        ' OR ' + '(' + condicaogeral + ' AND (alltrim(' + contrapartida +
        ') = '''')) ) ' + ' ORDER BY movfin.data, movfin.doc ';

    end;
    adoDebito := TadoDAtaSet.Create(nil);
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
      adoResult.FieldByName('VALORDEB').AsFloat :=
        adoResult.FieldByName('VALOR').AsFloat;
      adoResult.FieldByName('TIPO').AsString := 'D';
      adoResult.POst;
      adoDebito.Next;
    end;

    adoCredito := TadoDAtaSet.Create(nil);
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
      adoResult.FieldByName('VALORCRE').AsFloat :=
        adoResult.FieldByName('VALOR').AsFloat;
      adoResult.FieldByName('TIPO').AsString := 'C';
      adoResult.POst;
      adoCredito.Next;
    end;
    adoDebito.Destroy;
    adoCredito.Destroy;

    adoResult.Sort := 'DATA,TIPO,DOC';
    adoResult.First;
    if adoResult.RecordCount = 0 then
      exit;

    sdoCalc := oFiltro.oTable.FieldByName('VAL1').AsFloat;
    // adoResult.POst;

    try

      try
        LockWindowUpdate(Handle);
        ofrmRazao := TfrmRazao.Create(Application);
        ofrmRazao.FormStyle := fsNormal;
        ofrmRazao.Visible := false;

        ofrmRazao.Position := PoDesigned;
        ofrmRazao.Top := self.Top + (self.Height div 8);
        ofrmRazao.Left := self.Left - (self.width div 20);

        ofrmRazao.Caption := 'Razão';
        // ofrmRazao.setor := setor;

        // ofrmRazao.dtData1.date := dtData1.date;
        // ofrmRazao.dtData2.date := UltimoPonto;
        oFiltroRAz := TAdoFiltroEspecial.Create(self);
        oFiltroRAz.oTable := adoResult;

        ofrmRazao.oFiltro := oFiltroRAz;
        ofrmRazao.oFiltro.DBGrid := ofrmRazao.DBRazao;
        ofrmRazao.dsRazao.DataSet := ofrmRazao.oFiltro.oTable;
        ofrmRazao.oFiltro.DBGrid.DataSource := ofrmRazao.dsRazao;
        ofrmRazao.oFiltro.sbTotal := ofrmRazao.sbTotal;

        with ofrmRazao.oFiltro do
        begin

          Campos.Add('DATA');
          Campos.Cabecalho[Campos.Count - 1] := 'Data';
          Campos.Tamanho[Campos.Count - 1] := 12;

          Campos.Add('DOC');
          Campos.Cabecalho[Campos.Count - 1] := ' DOC ';
          Campos.Tamanho[Campos.Count - 1] := 20;

          Campos.Add('VALORDEB');
          Campos.Cabecalho[Campos.Count - 1] := 'D e b i t o  ';
          Campos.Tamanho[Campos.Count - 1] := 18;
          Campos.Soma[Campos.Count - 1] := true;

          Campos.Add('VALORCRE');
          Campos.Cabecalho[Campos.Count - 1] := 'C r e d i t o ';
          Campos.Tamanho[Campos.Count - 1] := 18;
          Campos.Soma[Campos.Count - 1] := true;

          Campos.Add('SDO');
          Campos.Cabecalho[Campos.Count - 1] := 'Saldo      ';
          Campos.Tamanho[Campos.Count - 1] := 18;

          Campos.Add('HIST');
          Campos.Cabecalho[Campos.Count - 1] := 'Historico';
          Campos.Tamanho[Campos.Count - 1] := 50;

          Campos.Add('CONTRA');
          Campos.Cabecalho[Campos.Count - 1] := '     Contra_Partida         ';
          Campos.Tamanho[Campos.Count - 1] := 35;
        end;
        ofrmRazao.oFiltro.ConfigureDBGrid;
        if (ofrmRazao.oFiltro.DBGrid.width > ofrmRazao.ClientWidth) then
          ofrmRazao.ClientWidth := ofrmRazao.oFiltro.DBGrid.width + 10;

        ofrmRazao.oFiltro.oTable.First;
        while not ofrmRazao.oFiltro.oTable.eof do
        begin
          ofrmRazao.oFiltro.oTable.Edit;
          if ofrmRazao.oFiltro.oTable.FieldByName('tipo').AsString = 'D' then
            sdoCalc := sdoCalc + ofrmRazao.oFiltro.oTable.FieldByName
              ('VALOR').AsFloat
          else
            sdoCalc := sdoCalc - ofrmRazao.oFiltro.oTable.FieldByName
              ('VALOR').AsFloat;
          ofrmRazao.oFiltro.oTable.FieldByName('SDO').AsFloat := sdoCalc;
          ofrmRazao.oFiltro.oTable.POst;

          FuncaoSoma(ofrmRazao.oFiltro.Campos, ofrmRazao.oFiltro.oTable, false);
          ofrmRazao.oFiltro.oTable.Next;
        end;
        ofrmRazao.oFiltro.oTable.First;
        ofrmRazao.lbTituloConta.Caption := Descricao(oFiltro.oTable);
        ofrmRazao.lbSdoInicial.Caption := 'SDO INICIAL:' +
          trim(floattostrf(oFiltro.oTable.FieldByName('VAL1').AsFloat,
          ffNumber, 15, 2));
        ofrmRazao.lbEmpresa.Caption := Nome_Empresa;
        ofrmRazao.oFiltro.ColocaTotal;
        with ofrmRazao.oFiltro.oTable do
        begin
          with FieldByName('VALORDEB') as TBCDField do
          begin
            DisplayFormat := '######,###,##0.00';
          end;
          with FieldByName('VALORCRE') as TBCDField do
          begin
            DisplayFormat := '######,###,##0.00';
          end;
          with FieldByName('SDO') as TBCDField do
          begin
            DisplayFormat := '######,###,##0.00';
          end;
        end;

      finally
        LockWindowUpdate(0);
      end;
      Screen.Cursor := vCursor;
      ofrmRazao.ShowModal;

    finally
      adoResult.Destroy;
      oFiltroRAz.Destroy;

    end;
  finally
    Screen.Cursor := vCursor;
  end;

end;

procedure TFrmBalancoNovo.PlaconGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  Text := Descricao((Sender as TField).DataSet);
end;

procedure TFrmBalancoNovo.rgTipoBalancoClick(Sender: TObject);
var
  filtro: string;
begin
  if sbConsulta.Visible = false then
  begin
    filtro := '';
    if rgTipoBalanco.ItemIndex = 1 then
      filtro := '(GRAU4 = 1)';

    if rgTodasContas.ItemIndex = 0 then
    begin
      if filtro <> '' then
        filtro := filtro + ' AND ';

      filtro := filtro + 'Zerado = 0';
    end;

    if EdGrupoContas.Text <> '' then
    begin
      if filtro <> '' then
        filtro := filtro + ' AND ';
      filtro := filtro + '(NUMCONTA LIKE ' +
        QUotedStr(EdGrupoContas.Text + '%') + ')';
    end;

    if filtro = '' then
    begin
      oFiltro.oTable.filter := '';
      oFiltro.oTable.filtered := false;
    end
    else
    begin
      oFiltro.oTable.filter := filtro;
      oFiltro.oTable.filtered := true;
    end;

  end;

end;

procedure TFrmBalancoNovo.rgTodasContasClick(Sender: TObject);
var
  filtro: string;
begin
  if sbConsulta.Visible = false then
  begin
    filtro := '';
    if rgTipoBalanco.ItemIndex = 1 then
      filtro := '(GRAU4 = 1)';;

    if rgTodasContas.ItemIndex = 0 then
    begin
      if filtro <> '' then
        filtro := filtro + ' AND ';

      filtro := filtro + 'Zerado = 0';
    end;

    if EdGrupoContas.Text <> '' then
    begin
      if filtro <> '' then
        filtro := filtro + ' AND ';
      filtro := filtro + '(NUMCONTA LIKE ' +
        QUotedStr(EdGrupoContas.Text + '%') + ')';
    end;

    if filtro = '' then
    begin
      oFiltro.oTable.filter := '';
      oFiltro.oTable.filtered := false;
    end
    else
    begin
      oFiltro.oTable.filter := filtro;
      oFiltro.oTable.filtered := true;
    end;

  end;

  { if rgTodasContas.ItemIndex = 0 then
    begin
    filtro := 'Zerado = 0';
    end
    else
    filtro := '';
    if EdGrupoContas.Text <> '' then
    begin
    if filtro <> '' then
    filtro := filtro + ' AND ';
    filtro := filtro + '(NUMCONTA LIKE ' +
    QUotedStr(EdGrupoContas.Text + '%') + ')';
    end;
    if filtro = '' then
    begin
    oFiltro.oTable.Filter := '';
    oFiltro.oTable.Filtered := false;
    end
    else
    begin
    oFiltro.oTable.Filter := filtro;
    oFiltro.oTable.Filtered := true;
    end;

    end; }
end;

function TFrmBalancoNovo.Descricao(DataSet: TDAtaSet): String;
var
  lit: string;
  n, n1: integer;
  Descricao: string;
begin
  lit := '';
  Descricao := DataSet.FieldByName('DESCRICAO').AsString;
  if rgTipoBalanco.ItemIndex = 0 then
  begin
    n := 50;
    n1 := 13;
  end
  else
  begin
    n := 40;
    n1 := 4;
  end;
  result := StringofChar(' ', n); // space(n);
  if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 6, 3) <> '000') then
    lit := FormatMaskText('9.9.9.99.999;0', DataSet.FieldByName('NUMCONTA')
      .AsString) + ' ' + Copy(Descricao, 1, n - n1)
  else if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 4, 2) <> '00') then
    lit := FormatMaskText('9.9.9.99;0',
      Copy(DataSet.FieldByName('NUMCONTA').AsString, 1, 5)) + ' ' +
      Copy(Descricao, 1, n - n1)
  else if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 3, 1) <> '0') then
    lit := FormatMaskText('9.9.9;0',
      Copy(DataSet.FieldByName('NUMCONTA').AsString, 1, 3)) + ' ' +
      Copy(Descricao, 1, n - n1)
  else if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 2, 1) <> '0') then
    lit := FormatMaskText('9.9;0',
      Copy(DataSet.FieldByName('NUMCONTA').AsString, 1, 2)) + ' ' +
      Copy(Descricao, 1, n - n1)
  else if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 1, 1) <> '0') then
    lit := FormatMaskText('9', Copy(DataSet.FieldByName('NUMCONTA').AsString, 1,
      1)) + ' ' + Copy(Descricao, 1, n - n1);
  result := lit;
end;

procedure TFrmBalancoNovo.dtData1Change(Sender: TObject);
begin
  sbConsulta.Visible := true;
end;

procedure TFrmBalancoNovo.dtData2Click(Sender: TObject);
begin
  sbConsulta.Visible := true;
end;

procedure TFrmBalancoNovo.EdGrupoContasChange(Sender: TObject);
var
  filtro: string;
begin
  if sbConsulta.Visible = false then
  begin
    filtro := '';
    if rgTipoBalanco.ItemIndex = 1 then
      filtro := '(GRAU4 = 1)';

    if rgTodasContas.ItemIndex = 0 then
    begin
      if filtro <> '' then
        filtro := filtro + ' AND ';

      filtro := filtro + 'Zerado = 0';
    end;

    if EdGrupoContas.Text <> '' then
    begin
      if filtro <> '' then
        filtro := filtro + ' AND ';
      filtro := filtro + '(NUMCONTA LIKE ' +
        QUotedStr(EdGrupoContas.Text + '%') + ')';
    end;

    if filtro = '' then
    begin
      oFiltro.oTable.filter := '';
      oFiltro.oTable.filtered := false;
    end
    else
    begin
      oFiltro.oTable.filter := filtro;
      oFiltro.oTable.filtered := true;
    end;

  end;

  { if rgTodasContas.ItemIndex = 0 then
    begin
    filtro := 'Zerado = 0';
    end
    else
    filtro := '';
    if (Sender as TEdit).Text <> '' then
    begin
    if filtro <> '' then
    filtro := filtro + ' AND ';
    filtro := filtro + '(NUMCONTA LIKE ' +
    QUotedStr((Sender as TEdit).Text + '%') + ')';
    end;
    if filtro = '' then
    begin
    oFiltro.oTable.Filter := '';
    oFiltro.oTable.Filtered := false;
    end
    else
    begin
    oFiltro.oTable.Filter := filtro;
    oFiltro.oTable.Filtered := true;
    end;

    end; }

end;

procedure TFrmBalancoNovo.sbConsultaClick(Sender: TObject);
  procedure MontePesquisa;
  var
    strdebitomov, strcreditomov, strdebitoant, strcreditoant: string;
    strBcodebitomov, strBcocreditomov, strBcodebitoant,
      strBcocreditoant: string;
    inicio, fim: string;
  begin
    inicio := QUotedStr(formatDateTime('mm/dd/yyyy', dtData1.Date));
    fim := QUotedStr(formatDateTime('mm/dd/yyyy', dtData2.Date));

    strdebitomov := 'SELECT        placon.numconta, SUM(movfin.valor) AS valor1'
      + ' FROM            movfin, placon' +

      ' WHERE  movfin.debito = placon.desc2 AND ' +

      '( ((alltrim(movfin.debito) <> '''') AND ' + '(movfin.data BETWEEN ctod('
      + inicio + ') AND ctod(' + fim + ')) ' +
      'AND (subs(placon.numconta, 6, 3) <> ''000'') AND ' +
      ' (LEN(ALLTRIM(CREDITO)) = 2) AND ' + '(Val(alltrim(movfin.credito)) ' +
      ' IN (SELECT bancos.nbanco FROM bancos, placon placon3 ' +
      ' WHERE bancos.contab = placon3.numconta AND (bancos.contab <> '''')))) OR '
      +

      ' ((alltrim(movfin.debito) <> '''') AND ' + '(movfin.data BETWEEN ctod(' +
      inicio + ') AND ctod(' + fim + ')) AND ' +
      '(subs(placon.numconta, 6, 3) <> ''000'') ' +
      ' AND (SUBS(CREDITO,1,1) <> ''*'')  ' + 'AND (movfin.credito IN ' +
      ' (SELECT  desc2  FROM  placon placon2' +
      ' WHERE        (subs(numconta, 6, 3) <> ''000''))) ' +
      'AND (alltrim(movfin.debito) <> '''') ' + 'AND (movfin.data BETWEEN ctod('
      + inicio + ') AND ctod(' + fim + ')) AND ' +
      '(subs(placon.numconta, 6, 3) <> ''000'')) OR ' +

      ' ((alltrim(movfin.debito) <> '''') AND ' + '(movfin.data BETWEEN ctod(' +
      inicio + ') AND ctod(' + fim + ')) AND ' +
      '(subs(placon.numconta, 6, 3) <> ''000'') AND (alltrim(movfin.credito) = ''''))) '
      +

      ' GROUP BY placon.numconta' + ' ORDER BY placon.numconta';

    strcreditomov :=
      'SELECT        placon.numconta, SUM(movfin.valor) AS valor1' +
      ' FROM            movfin, placon' +

      ' WHERE  movfin.credito = placon.desc2 AND ' +

      '( ((alltrim(movfin.credito) <> '''') AND ' + '(movfin.data BETWEEN ctod('
      + inicio + ') AND ctod(' + fim + ')) ' +
      'AND (subs(placon.numconta, 6, 3) <> ''000'') AND ' +
      ' (LEN(ALLTRIM(DEBITO)) = 2) AND ' + '(Val(alltrim(movfin.debito)) ' +
      ' IN (SELECT bancos.nbanco FROM bancos, placon placon3 ' +
      ' WHERE bancos.contab = placon3.numconta AND (bancos.contab <> '''')))) OR '
      +

      ' ((alltrim(movfin.credito) <> '''') AND ' + '(movfin.data BETWEEN ctod('
      + inicio + ') AND ctod(' + fim + ')) AND ' +
      '(subs(placon.numconta, 6, 3) <> ''000'') AND ' +
      '  (SUBS(DEBITO,1,1) <> ''*'')  AND ' + '(movfin.debito IN ' +
      ' (SELECT  desc2  FROM  placon placon2' +
      ' WHERE        (subs(numconta, 6, 3) <> ''000''))) AND (alltrim(movfin.credito) <> '''') '
      + 'AND (movfin.data BETWEEN ctod(' + inicio + ') AND ctod(' + fim +
      ')) AND ' + '(subs(placon.numconta, 6, 3) <> ''000'')) OR ' +

      ' ((alltrim(movfin.credito) <> '''') AND ' + '(movfin.data BETWEEN ctod('
      + inicio + ') AND ctod(' + fim + ')) AND ' +
      '(subs(placon.numconta, 6, 3) <> ''000'') AND (alltrim(movfin.debito) = ''''))) '
      +

      ' GROUP BY placon.numconta' + ' ORDER BY placon.numconta';

    inicio := QUotedStr(formatDateTime('mm/dd/yyyy', ultimaAtual_Balanco + 1));
    fim := QUotedStr(formatDateTime('mm/dd/yyyy', dtData1.Date - 1));

    strdebitoant := 'SELECT        placon.numconta, SUM(movfin.valor) AS valor1'
      + ' FROM            movfin, placon' +

      ' WHERE  movfin.debito = placon.desc2 AND ' +

      '( ((alltrim(movfin.debito) <> '''') AND ' + '(movfin.data BETWEEN ctod('
      + inicio + ') AND ctod(' + fim + ')) ' +
      'AND (subs(placon.numconta, 6, 3) <> ''000'') AND ' +
      ' (LEN(ALLTRIM(CREDITO)) = 2) AND ' + ' (Val(alltrim(movfin.credito)) ' +
      ' IN (SELECT bancos.nbanco FROM bancos, placon placon3 ' +
      ' WHERE bancos.contab = placon3.numconta AND (bancos.contab <> '''')))) OR '
      +

      ' ((alltrim(movfin.debito) <> '''') AND ' + '(movfin.data BETWEEN ctod(' +
      inicio + ') AND ctod(' + fim + ')) AND ' +
      '(subs(placon.numconta, 6, 3) <> ''000'') AND ' +
      '  (SUBS(CREDITO,1,1) <> ''*'')  AND ' + ' (movfin.credito IN ' +
      ' (SELECT  desc2  FROM  placon placon2' +
      ' WHERE        (subs(numconta, 6, 3) <> ''000''))) AND (alltrim(movfin.debito) <> '''') '
      + 'AND (movfin.data BETWEEN ctod(' + inicio + ') AND ctod(' + fim +
      ')) AND ' + '(subs(placon.numconta, 6, 3) <> ''000'')) OR ' +

      ' ((alltrim(movfin.debito) <> '''') AND ' + '(movfin.data BETWEEN ctod(' +
      inicio + ') AND ctod(' + fim + ')) AND ' +
      '(subs(placon.numconta, 6, 3) <> ''000'') AND (alltrim(movfin.credito) = ''''))) '
      +

      ' GROUP BY placon.numconta' + ' ORDER BY placon.numconta';

    strcreditoant :=
      'SELECT        placon.numconta, SUM(movfin.valor) AS valor1' +
      ' FROM            movfin, placon' +

      ' WHERE  movfin.credito = placon.desc2 AND ' +

      '( ((alltrim(movfin.credito) <> '''') AND ' + '(movfin.data BETWEEN ctod('
      + inicio + ') AND ctod(' + fim + ')) ' +
      'AND (subs(placon.numconta, 6, 3) <> ''000'') AND ' +
      ' (LEN(ALLTRIM(DEBITO)) = 2) AND ' + '(Val(alltrim(movfin.debito)) ' +
      ' IN (SELECT bancos.nbanco FROM bancos, placon placon3 ' +
      ' WHERE bancos.contab = placon3.numconta AND (bancos.contab <> '''')))) OR '
      +

      ' ((alltrim(movfin.credito) <> '''') AND ' + '(movfin.data BETWEEN ctod('
      + inicio + ') AND ctod(' + fim + ')) AND ' +
      '(subs(placon.numconta, 6, 3) <> ''000'') AND ' +
      '  (SUBS(DEBITO,1,1) <> ''*'')  AND ' + '(movfin.debito IN ' +
      ' (SELECT  desc2  FROM  placon placon2' +
      ' WHERE        (subs(numconta, 6, 3) <> ''000''))) AND (alltrim(movfin.credito) <> '''') '
      + 'AND (movfin.data BETWEEN ctod(' + inicio + ') AND ctod(' + fim +
      ')) AND ' + '(subs(placon.numconta, 6, 3) <> ''000'')) OR ' +

      ' ((alltrim(movfin.credito) <> '''') AND ' + '(movfin.data BETWEEN ctod('
      + inicio + ') AND ctod(' + fim + ')) AND ' +
      '(subs(placon.numconta, 6, 3) <> ''000'') AND (alltrim(movfin.debito) = ''''))) '
      +

      ' GROUP BY placon.numconta' + ' ORDER BY placon.numconta';

    adoDebitoMov := DEvolveQuery(strdebitomov, dmadofinan.PATH_CONTAB, '',
      adoDebitoMov);
    AdoCreditoMov := DEvolveQuery(strcreditomov, dmadofinan.PATH_CONTAB, '',
      AdoCreditoMov);
    AdoDebitoAnt := DEvolveQuery(strdebitoant, dmadofinan.PATH_CONTAB, '',
      AdoDebitoAnt);
    AdoCreditoAnt := DEvolveQuery(strcreditoant, dmadofinan.PATH_CONTAB, '',
      AdoCreditoAnt);

    inicio := QUotedStr(formatDateTime('mm/dd/yyyy', dtData1.Date));
    fim := QUotedStr(formatDateTime('mm/dd/yyyy', dtData2.Date));
    strBcodebitomov := ' SELECT debito as CONTA, SUM(valor) AS valor1 ' +
      ' FROM  movfin ' + ' WHERE ((data BETWEEN ctod(' + inicio + ') AND ctod('
      + fim + ')) AND (LEN(ALLTRIM(DEBITO)) = 2) AND (Val(alltrim(debito)) IN '
      + ' (SELECT DISTINCT bancos_1.nbanco   FROM  bancos bancos_1, placon placon3 '
      + ' WHERE        bancos_1.contab = placon3.numconta AND (bancos_1.contab <> ''''))) AND '
      + '  (credito = '''')) OR  ' + ' ((data BETWEEN ctod(' + inicio +
      ') AND ctod(' + fim +
      ')) AND (LEN(ALLTRIM(DEBITO)) = 2) AND (Val(alltrim(debito)) IN ' +
      ' (SELECT DISTINCT bancos_1.nbanco FROM bancos bancos_1, placon placon3 '
      + ' WHERE        bancos_1.contab = placon3.numconta AND (bancos_1.contab <> ''''))) AND '
      + ' (SUBS(CREDITO,1,1) <> ''*'') AND ' +
      '(credito IN (SELECT DISTINCT desc2 FROM  placon Placon_2 ' +
      ' WHERE (SUBS(numconta, 6, 3) <> ''000'')))) ' + ' GROUP BY debito ' +
      ' ORDER BY debito ';

    BcoDebitoMov := DEvolveQuery(strBcodebitomov, dmadofinan.PATH_CONTAB, '',
      BcoDebitoMov);

    strBcocreditomov := ' SELECT credito as CONTA , SUM(valor) AS valor1 ' +
      ' FROM  movfin ' + ' WHERE ((data BETWEEN ctod(' + inicio + ') AND ctod('
      + fim + ')) AND (LEN(ALLTRIM(CREDITO)) = 2) AND (Val(alltrim(credito)) IN '
      + ' (SELECT DISTINCT bancos_1.nbanco   FROM  bancos bancos_1, placon placon3 '
      + ' WHERE        bancos_1.contab = placon3.numconta AND (bancos_1.contab <> ''''))) AND '
      + '  (debito = '''')) OR  ' + ' ((data BETWEEN ctod(' + inicio +
      ') AND ctod(' + fim +
      ')) AND (LEN(ALLTRIM(CREDITO)) = 2) AND (Val(alltrim(credito)) IN ' +
      ' (SELECT DISTINCT bancos_1.nbanco FROM bancos bancos_1, placon placon3 '
      + ' WHERE        bancos_1.contab = placon3.numconta AND (bancos_1.contab <> ''''))) AND '
      + ' (SUBS(DEBITO,1,1) <> ''*'') AND ' +
      '(debito IN (SELECT DISTINCT desc2 FROM  placon Placon_2 ' +
      ' WHERE (SUBS(numconta, 6, 3) <> ''000'')))) ' + ' GROUP BY credito ' +
      ' ORDER BY credito ';

    BcoCreditoMov := DEvolveQuery(strBcocreditomov, dmadofinan.PATH_CONTAB, '',
      BcoCreditoMov);

    inicio := QUotedStr(formatDateTime('mm/dd/yyyy', ultimaAtual_Balanco + 1));
    fim := QUotedStr(formatDateTime('mm/dd/yyyy', dtData1.Date - 1));
    strBcodebitoant := ' SELECT debito as CONTA, SUM(valor) AS valor1 ' +
      ' FROM  movfin ' + ' WHERE ((data BETWEEN ctod(' + inicio + ') AND ctod('
      + fim + ')) AND (LEN(ALLTRIM(DEBITO)) = 2)  AND (Val(alltrim(debito)) IN '
      + ' (SELECT DISTINCT bancos_1.nbanco   FROM  bancos bancos_1, placon placon3 '
      + ' WHERE        bancos_1.contab = placon3.numconta AND (bancos_1.contab <> ''''))) AND '
      + '  (credito = '''')) OR  ' + ' ((data BETWEEN ctod(' + inicio +
      ') AND ctod(' + fim +
      ')) AND (LEN(ALLTRIM(DEBITO)) = 2) and (Val(alltrim(debito)) IN ' +
      ' (SELECT DISTINCT bancos_1.nbanco FROM bancos bancos_1, placon placon3 '
      + ' WHERE        bancos_1.contab = placon3.numconta AND (bancos_1.contab <> ''''))) AND '
      + ' (SUBS(CREDITO,1,1) <> ''*'') AND ' +
      '(credito IN (SELECT DISTINCT desc2 FROM  placon Placon_2 ' +
      ' WHERE (SUBS(numconta, 6, 3) <> ''000'')))) ' + ' GROUP BY debito ' +
      ' ORDER BY debito ';

    BcoDebitoAnt := DEvolveQuery(strBcodebitoant, dmadofinan.PATH_CONTAB, '',
      BcoDebitoAnt);

    strBcocreditoant := ' SELECT credito as CONTA, SUM(valor) AS valor1 ' +
      ' FROM  movfin ' + ' WHERE ((data BETWEEN ctod(' + inicio + ') AND ctod('
      + fim + ')) AND (LEN(ALLTRIM(CREDITO)) = 2) AND (Val(alltrim(credito)) IN '
      + ' (SELECT DISTINCT bancos_1.nbanco   FROM  bancos bancos_1, placon placon3 '
      + ' WHERE        bancos_1.contab = placon3.numconta AND (bancos_1.contab <> ''''))) AND '
      + '  (debito = '''')) OR  ' + ' ((data BETWEEN ctod(' + inicio +
      ') AND ctod(' + fim +
      ')) AND (LEN(ALLTRIM(CREDITO)) = 2) AND (Val(alltrim(credito)) IN ' +
      ' (SELECT DISTINCT bancos_1.nbanco FROM bancos bancos_1, placon placon3 '
      + ' WHERE        bancos_1.contab = placon3.numconta AND (bancos_1.contab <> ''''))) AND '
      + ' (SUBS(DEBITO,1,1) <> ''*'') AND ' +
      '(debito IN (SELECT DISTINCT desc2 FROM  placon Placon_2 ' +
      ' WHERE (SUBS(numconta, 6, 3) <> ''000'')))) ' + ' GROUP BY credito ' +
      ' ORDER BY credito ';

    BcoCreditoAnt := DEvolveQuery(strBcocreditoant, dmadofinan.PATH_CONTAB, '',
      BcoCreditoAnt);

  end;

var
  str, filtro: string;
  AdoMinDataPLacon: TadoDAtaSet;
  vCursor: TCursor;
begin

  //
  sbConsulta.Visible := false;
  DBGrid1.Visible := false;
  vCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  AdoMinDataPLacon := TadoDAtaSet.Create(self);
  AdoMinDataPLacon := DEvolveQuery
    ('SELECT DATA as ULT_ATUAL,DESCRICAO FROM PLACON where (numconta = ''00000000'') and (DATA <> ctod(''''))',
    dmadofinan.PATH_CONTAB, '', AdoMinDataPLacon);
  if (AdoMinDataPLacon.RecordCount > 0) then
  begin
    ultimaAtual_Balanco := AdoMinDataPLacon.FieldByName('ULT_ATUAL').AsDateTime;
    Nome_Empresa := AdoMinDataPLacon.FieldByName('DESCRICAO').AsString;
  end
  else
  begin
    ShowMessage('Falta registro Nome da Empresa');
    sbConsulta.Visible := true;
    Screen.Cursor := vCursor;
    AdoMinDataPLacon.Destroy;
    exit;
  end;
  AdoMinDataPLacon.Destroy;

  str := 'SELECT PLACON.*,iif(SUBS(NUMCONTA,6,3)=''000'',1,0) as grau4 , 0 as zerado,(VAL1+VAL2-VAL3) as SDOVIRTUAL FROM PLACON '
    + 'WHERE (NUMCONTA <> '''') and (NUMCONTA <> ''00000000'') ORDER BY NUMCONTA';
  with oFiltro do
  begin
    oTable.DisableControls;
    oTable := DEvolveQuery(str, dmadofinan.PATH_CONTAB, '', oTable);
  end;

  { if oFiltro.oTable.FieldByName('NUMCONTA').asString = '00000000' then
    begin
    Nome_Empresa := oFiltro.oTable.FieldByName('DESCRICAO').asString;
    oFiltro.oTable.Edit;
    oFiltro.oTable.FieldByName('zerado').AsInteger := 1;
    oFiltro.oTable.POst;
    oFiltro.oTable.Next;
    end; }

  if EdGrupoContas.Text = '' then
    Grupo_Balanco := Copy(oFiltro.oTable.FieldByName('NUMCONTA')
      .AsString, 1, 1);

  MontePesquisa;

  // ultimaAtual_Balanco := strtodate('01/01/2012');
  { str := 'SELECT DATA,DEBITO,CREDITO,VALOR,DOC FROM MOVFIN WHERE (DATA > CTOD(''' +
    FormatDateTime('mm/dd/yyyy', ultimaAtual_Balanco) + ''') ) and ' +
    '(DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy', dtData2.Date) + ''') ) '+
    ' AND (subs(debito, 1, 1) <> ''*'') AND (subs(credito, 1, 1) <> ''*'')';

    adoMovFIn := DEvolveQuery(str, dmadofinan.PATH_CONTAB, '', adoMovFIn);
  }
  //
  while not oFiltro.oTable.eof do
  begin
    Sele_Balanco;
    oFiltro.oTable.Next;
  end;
  DescarregaTotais(Mat_Sint);

  filtro := '';
  if rgTipoBalanco.ItemIndex = 1 then
    filtro := '(GRAU4 = 1)';

  if rgTodasContas.ItemIndex = 0 then
  begin
    if filtro <> '' then
      filtro := filtro + ' AND ';

    filtro := filtro + 'Zerado = 0';
  end;

  if EdGrupoContas.Text <> '' then
  begin
    if filtro <> '' then
      filtro := filtro + ' AND ';
    filtro := filtro + '(NUMCONTA LIKE ' +
      QUotedStr(EdGrupoContas.Text + '%') + ')';
  end;

  if filtro = '' then
  begin
    oFiltro.oTable.filter := '';
    oFiltro.oTable.filtered := false;
  end
  else
  begin
    oFiltro.oTable.filter := filtro;
    oFiltro.oTable.filtered := true;
  end;

  { if rgTodasContas.ItemIndex = 0 then
    begin
    filtro := 'Zerado = 0';
    end
    else
    filtro := '';

    if EdGrupoContas.Text <> '' then
    begin
    if filtro <> '' then
    filtro := filtro + ' AND ';
    filtro := filtro + '(NUMCONTA LIKE ' +
    QUotedStr(EdGrupoContas.Text + '%') + ')';
    end;
    if filtro = '' then
    begin
    oFiltro.oTable.Filter := '';
    oFiltro.oTable.Filtered := false;
    end
    else
    begin
    oFiltro.oTable.Filter := filtro;
    oFiltro.oTable.Filtered := true;
    end;
  }
  // oFiltro.oTable.Filter := 'Zerado = 0';
  // oFiltro.oTable.Filtered := true;
  MonteGrids;
  oFiltro.ConfigureDBGrid;
  with oFiltro do
  begin
    with oTable.FieldByName('VAL1') as TBCDField do
    begin
      // EditFormat := '####,##0.0000';
      DisplayFormat := '###,###,###,##0.00';
    end;
    with oTable.FieldByName('VAL2') as TBCDField do
    begin
      DisplayFormat := '###,###,###,##0.00';
    end;
    with oTable.FieldByName('VAL3') as TBCDField do
    begin
      DisplayFormat := '###,###,###,##0.00';
    end;
    with oTable.FieldByName('SDOVIRTUAL') as TBCDField do
    begin
      DisplayFormat := '###,###,###,##0.00';
    end;

  end;

  oFiltro.oTable.EnableControls;
  Screen.Cursor := vCursor;
  DBGrid1.Visible := true;

end;

procedure TFrmBalancoNovo.sbInterrompeExcelClick(Sender: TObject);
begin
  if (ExportExcel <> nil) then
  begin
    if not ExportExcel.Finished then
    begin
      ExportExcel.Terminate;
    end;
  end;

end;

{ function TFrmBalancoNovo.DescarregaTotais(oLista_Sint: TStrings): Boolean;
  var
  i: integer;
  soma: TobjSoma;
  bMark: TBytes;
  begin
  for i := 0 TO oLista_Sint.Count - 1 do
  begin
  bMark := oFiltro.oTable.GetBookmark;
  soma := TobjSoma(oLista_Sint.Objects[i]);
  if (soma.val1 = 0.0) and (soma.val2 = 0.0) and (soma.val3 = 0.0) then
  begin
  oFiltro.oTable.GotoBookmark(soma.oMark);
  oFiltro.oTable.Edit;
  oFiltro.oTable.FieldByName('ZERADO').AsInteger := 1;
  oFiltro.oTable.Post;
  end
  else
  begin
  oFiltro.oTable.GotoBookmark(soma.oMark);
  oFiltro.oTable.Edit;
  oFiltro.oTable.FieldbyName('VAL1').asFloat :=
  oFiltro.oTable.FieldbyName('VAL1').asFloat + soma.val1;
  oFiltro.oTable.FieldbyName('VAL2').asFloat :=
  oFiltro.oTable.FieldbyName('VAL2').asFloat + soma.val2;
  oFiltro.oTable.FieldbyName('VAL3').asFloat :=
  oFiltro.oTable.FieldbyName('VAL3').asFloat + soma.val3;
  oFiltro.oTable.FieldbyName('SDOVIRTUAL').asFloat :=
  oFiltro.oTable.FieldbyName('VAL1').asFloat + oFiltro.oTable.FieldbyName
  ('VAL2').asFloat - oFiltro.oTable.FieldbyName('VAL3').asFloat;

  oFiltro.oTable.Post;
  end;

  end;

  end;
}

procedure TFrmBalancoNovo.acExcelExecute(Sender: TObject);
var
  tperiodo: string;
  ListaTotal: TStrings;
  ultimafolha: integer;
  vCursor: TCursor;
  orelBalancete: TExcel_Balancete;
    oE:OleVariant;

begin
{  vCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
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
    try
      if (BalanceteExportaExcel(Nome_Empresa, 'BALANCETE ANALITICO', tperiodo,
        ultimafolha, oFiltro.oTable, oFiltro.DBGrid, SaveDialog1,
        ExcelApplication1, ListaTotal) = false) then
        ShowMessage('Feche o Excel Ativo e Tente Outra Vez');

    except
      ShowMessage('Erro no Excel');
    end;
  finally
    Screen.Cursor := vCursor;
  end;
  // repete cabecalhos...  }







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

  try
  oE := GetActiveOleObject('Excel.Application');
  oE.Quit;
  //oE.Workbooks.Quit;
 // ShowMessage('Feche a conexão Excel e tente outra vez');
 // exit;

  except
                    //  oE := CreateOleObject('Excel.Application');
  end;



  {  if FileExists(SaveDialog1.FileName) then
  begin
     if (MessageDlg('O Excel irá Sobreescrever este aquivo!!',TmsgDlgType.mtConfirmation,
        [mbYes,mbNo],0) = mrNo) then
        exit;

  end;
 }
    tperiodo := uppercase(formatDateTime('mmmm/yyyy', dtData2.Date));

  ultimafolha := 0;
  if EdUltimaPagina.Text <> '' then
  begin
    try
      ultimafolha := strtoint(EdUltimaPagina.Text);
    except

    end;
  end;
//  ListaTotal := TStringList.Create;
  // func_Excel_Contab
  try
    //ProgressBar1.Visible := true;

    try

      ExportExcel := TExportExcel.Create(true);

      ExportExcel.CreateTExcel_Balancete(oFiltro.oTable, oFiltro.DBGrid,rgTipoBalanco.ItemIndex);
      ExportExcel.FileName := SaveDialog1.FileName;
      ExportExcel.tperiodo := tperiodo;
      ExportExcel.ultimafolha := ultimafolha;
      ExportExcel.titulo :=     'BALANCETE ANALITICO';
      ExportExcel.Nome_Empresa := Nome_Empresa;
     // sbInterrompeExcel.Visible := true;

    //  ExportExcel.FreeOnTerminate := true; // true
      ExportExcel.Resume;

    except
      ShowMessage('Erro no Excel');
    end;
  finally
    // Screen.Cursor := vCursor;
    // ProgressBar1.Visible := false;
  end;



end;

procedure TFrmBalancoNovo.acExcelUpdate(Sender: TObject);
begin
  if DBGrid1.Visible = false then
  begin
    (Sender as TAction).Enabled := false;
  end
  else
  begin
    if (oFiltro.oTable.State in [dsBrowse]) and (oFiltro.oTable.RecordCount > 0)
    then
      (Sender as TAction).Enabled := true
    else
      (Sender as TAction).Enabled := false;
  end;

end;

procedure TFrmBalancoNovo.acEncerraBalExecute(Sender: TObject);
begin
//  MonteDiario;
//FUNCTION Encerra_balanco(oFil)
  // LOCAL oBro := .oFil:Brow[1], nreg := RECNO(), nreg2
  // LOCAL atual_valor := .oBro:Atual, tvalor, i, tsele := SELECT()
  // LOCAL tconta, valor_conta := 0 , tc
  // IF !Confirmas(20,40,"Gera Lancamentos p/Zerar Contas de Resultado?")
   //   RETURN(NIL)
  // ENDIF
   {FOR i = 1 TO LEN(.oBro:Buffer)/4
       SELE &tsele
       .oBro:Leia(i)
       IF SUBS(NUMCONTA,1,1) == "3"
          IF SUBS(NUMCONTA,6,3) <> "000"
             IF  (VAL1 + VAL2 - VAL3) # 0
                 tvalor :=  (VAL1 + VAL2 - VAL3)
                 tconta := DESC2
                 IF (SUBS(NUMCONTA,1,5) < "31340") .OR. (SUBS(NUMCONTA,1,5) > "31400")
                    .Arquivos[_MOVFIN]:Inicia_Arq()
                    APPEND BLANK
                  //  DO WHILE !RLOCK(); ENDDO
                    FIELD->DATA  := .oFil:var[1,2]
                    IF tvalor < 0
                       tvalor := tvalor * -1
                       FIELD->DEBITO := tconta
                       FIELD->CREDITO := "23398001"
                    ELSE
                       FIELD->CREDITO := tconta
                       FIELD->DEBITO := "23398001"
                    ENDIF
                    FIELD->VALOR := tvalor
                    FIELD->HIST := "TRANSF ENCERRAMENTO BALANCO"
                    FIELD->DOC := "SIST_BAL"
                   // UNLOCK
                 ELSE
                    nreg2 := RECNO()
                    tc := NUMCONTA
                    SEEK SUBS(tc,1,5)+"090"
                    IF EOF()
                       tc := "Falta Informar Conta"
                    ELSE
                       tc := DESC2
                    ENDIF
                    GOTO nreg2
                    IF SUBS(NUMCONTA,6,3) <> "090"
                       .Arquivos[_MOVFIN]:Inicia_Arq()
                       APPEND BLANK
                     //  DO WHILE !RLOCK(); ENDDO
                       FIELD->DATA  := .oFil:var[1,2]
                       IF tvalor < 0
                          tvalor := tvalor * -1
                          FIELD->DEBITO := tconta
                          FIELD->CREDITO := SUBS(tc,1,5)+"090"
                       ELSE
                          FIELD->CREDITO := tconta
                          FIELD->DEBITO  := SUBS(tc,1,5)+"090"
                       ENDIF
                       FIELD->VALOR := tvalor
                       FIELD->HIST := "TRANSF ENCERRAMENTO BALANCO"
                       FIELD->DOC := "SIST_BAL"
                       //UNLOCK
                    ENDIF
                 ENDIF
             ENDIF
          ENDIF
       ENDIF

   NEXT

   SELE &tsele
   .oBro:Atual := atual_valor
   GOTO nreg
RETURN(NIL)
    }


end;

procedure TFrmBalancoNovo.acEncerraBalUpdate(Sender: TObject);
begin
  if DBGrid1.Visible = false then
  begin
    (Sender as TAction).Enabled := false;
  end
  else
  begin
    if (oFiltro.oTable.State in [dsBrowse]) and (oFiltro.oTable.RecordCount > 0)
    then
      (Sender as TAction).Enabled := true
    else
      (Sender as TAction).Enabled := false;
  end;

end;

procedure TFrmBalancoNovo.acRazaoExecute(Sender: TObject);
begin
  MonteRazao(oFiltro.oTable.FieldByName('NUMCONTA').AsString);
end;

procedure TFrmBalancoNovo.acRazaoUpdate(Sender: TObject);
begin
  if DBGrid1.Visible = false then
  begin
    (Sender as TAction).Enabled := false;
  end
  else
  begin
    if (oFiltro.oTable.State in [dsBrowse]) and (oFiltro.oTable.RecordCount > 0)
      and (Copy(oFiltro.oTable.FieldByName('NUMCONTA').AsString, 6, 3) <> '000')
    then
      (Sender as TAction).Enabled := true
    else
      (Sender as TAction).Enabled := false;
  end;

end;

function TFrmBalancoNovo.DescarregaTotais(oLista_Sint: TStrings): Boolean;
var
  i, ind: integer;
  Soma, outrasoma: TobjSoma;
  bMark: TBytes;
  ListaAux: TStrings;
begin
  bMark := oFiltro.oTable.GetBookmark;
  ListaAux := TStringList.Create;
  // pesquisa os 4. graus que tiveram movimento
  for i := 0 TO oLista_Sint.Count - 1 do
  begin
    if Length(oLista_Sint[i]) <> 5 then
      continue;
    Soma := TobjSoma(oLista_Sint.Objects[i]);
    if (Soma.val1 = 0.0) and (Soma.val2 = 0.0) and (Soma.val3 = 0.0) then
    begin
      oFiltro.oTable.GotoBookmark(Soma.oMark);
      oFiltro.oTable.Edit;
      oFiltro.oTable.FieldByName('ZERADO').AsInteger := 1;
      oFiltro.oTable.POst;
    end
    else
    begin
      ListaAux.Add(oLista_Sint[i]);
    end;
  end;

  for i := 0 to ListaAux.Count - 1 do
  begin
    ind := oLista_Sint.IndexOf(ListaAux[i]);
    Soma := TobjSoma(oLista_Sint.Objects[ind]);
    /// grava o 4 grau;;
    oFiltro.oTable.GotoBookmark(Soma.oMark);
    oFiltro.oTable.Edit;
    oFiltro.oTable.FieldByName('VAL1').AsFloat :=
      oFiltro.oTable.FieldByName('VAL1').AsFloat + Soma.val1;
    oFiltro.oTable.FieldByName('VAL2').AsFloat :=
      oFiltro.oTable.FieldByName('VAL2').AsFloat + Soma.val2;
    oFiltro.oTable.FieldByName('VAL3').AsFloat :=
      oFiltro.oTable.FieldByName('VAL3').AsFloat + Soma.val3;
    oFiltro.oTable.FieldByName('SDOVIRTUAL').AsFloat :=
      oFiltro.oTable.FieldByName('VAL1').AsFloat + oFiltro.oTable.FieldByName
      ('VAL2').AsFloat - oFiltro.oTable.FieldByName('VAL3').AsFloat;
    oFiltro.oTable.POst;
    // e procura o grau superior (3) e soma
    ind := oLista_Sint.IndexOf(Copy(ListaAux[i], 1, 3));
    if ind <> -1 then
    begin
      outrasoma := TobjSoma(oLista_Sint.Objects[ind]);
      outrasoma.val1 := outrasoma.val1 + Soma.val1;
      outrasoma.val2 := outrasoma.val2 + Soma.val2;
      outrasoma.val3 := outrasoma.val3 + Soma.val3;
      oLista_Sint.Objects[ind] := outrasoma;
      // este retorno não é necessarioa,porem....
    end;

  end;
  // repete a operaçao para o 3. grau e soma o 2;;
  ListaAux.Clear;
  for i := 0 TO oLista_Sint.Count - 1 do
  begin
    if Length(oLista_Sint[i]) <> 3 then
      continue;
    Soma := TobjSoma(oLista_Sint.Objects[i]);
    if (Soma.val1 = 0.0) and (Soma.val2 = 0.0) and (Soma.val3 = 0.0) then
    begin
      oFiltro.oTable.GotoBookmark(Soma.oMark);
      oFiltro.oTable.Edit;
      oFiltro.oTable.FieldByName('ZERADO').AsInteger := 1;
      oFiltro.oTable.POst;
    end
    else
    begin
      ListaAux.Add(oLista_Sint[i]);
    end;
  end;
  for i := 0 to ListaAux.Count - 1 do
  begin
    ind := oLista_Sint.IndexOf(ListaAux[i]);
    Soma := TobjSoma(oLista_Sint.Objects[ind]);
    /// grava o 3 grau;;
    oFiltro.oTable.GotoBookmark(Soma.oMark);
    oFiltro.oTable.Edit;
    oFiltro.oTable.FieldByName('VAL1').AsFloat :=
      oFiltro.oTable.FieldByName('VAL1').AsFloat + Soma.val1;
    oFiltro.oTable.FieldByName('VAL2').AsFloat :=
      oFiltro.oTable.FieldByName('VAL2').AsFloat + Soma.val2;
    oFiltro.oTable.FieldByName('VAL3').AsFloat :=
      oFiltro.oTable.FieldByName('VAL3').AsFloat + Soma.val3;
    oFiltro.oTable.FieldByName('SDOVIRTUAL').AsFloat :=
      oFiltro.oTable.FieldByName('VAL1').AsFloat + oFiltro.oTable.FieldByName
      ('VAL2').AsFloat - oFiltro.oTable.FieldByName('VAL3').AsFloat;
    oFiltro.oTable.POst;
    // e procura o grau superior (2) e soma
    ind := oLista_Sint.IndexOf(Copy(ListaAux[i], 1, 2));
    if ind <> -1 then
    begin
      outrasoma := TobjSoma(oLista_Sint.Objects[ind]);
      outrasoma.val1 := outrasoma.val1 + Soma.val1;
      outrasoma.val2 := outrasoma.val2 + Soma.val2;
      outrasoma.val3 := outrasoma.val3 + Soma.val3;
      oLista_Sint.Objects[ind] := outrasoma;
      // este retorno não é necessarioa,porem....
    end;
  end;

  // repete a operaçao para o 2. grau e soma o 1;;
  ListaAux.Clear;
  for i := 0 TO oLista_Sint.Count - 1 do
  begin
    if Length(oLista_Sint[i]) <> 2 then
      continue;
    Soma := TobjSoma(oLista_Sint.Objects[i]);
    if (Soma.val1 = 0.0) and (Soma.val2 = 0.0) and (Soma.val3 = 0.0) then
    begin
      oFiltro.oTable.GotoBookmark(Soma.oMark);
      oFiltro.oTable.Edit;
      oFiltro.oTable.FieldByName('ZERADO').AsInteger := 1;
      oFiltro.oTable.POst;
    end
    else
    begin
      ListaAux.Add(oLista_Sint[i]);
    end;
  end;
  for i := 0 to ListaAux.Count - 1 do
  begin
    ind := oLista_Sint.IndexOf(ListaAux[i]);
    Soma := TobjSoma(oLista_Sint.Objects[ind]);
    /// grava o 2 grau;;
    oFiltro.oTable.GotoBookmark(Soma.oMark);
    oFiltro.oTable.Edit;
    oFiltro.oTable.FieldByName('VAL1').AsFloat :=
      oFiltro.oTable.FieldByName('VAL1').AsFloat + Soma.val1;
    oFiltro.oTable.FieldByName('VAL2').AsFloat :=
      oFiltro.oTable.FieldByName('VAL2').AsFloat + Soma.val2;
    oFiltro.oTable.FieldByName('VAL3').AsFloat :=
      oFiltro.oTable.FieldByName('VAL3').AsFloat + Soma.val3;
    oFiltro.oTable.FieldByName('SDOVIRTUAL').AsFloat :=
      oFiltro.oTable.FieldByName('VAL1').AsFloat + oFiltro.oTable.FieldByName
      ('VAL2').AsFloat - oFiltro.oTable.FieldByName('VAL3').AsFloat;
    oFiltro.oTable.POst;
    // e procura o grau superior (1) e soma
    ind := oLista_Sint.IndexOf(Copy(ListaAux[i], 1, 1));
    if ind <> -1 then
    begin
      outrasoma := TobjSoma(oLista_Sint.Objects[ind]);
      outrasoma.val1 := outrasoma.val1 + Soma.val1;
      outrasoma.val2 := outrasoma.val2 + Soma.val2;
      outrasoma.val3 := outrasoma.val3 + Soma.val3;
      oLista_Sint.Objects[ind] := outrasoma;
      // este retorno não é necessarioa,porem....
    end;
  end;
  // repete a operaçao para o 1. grau e soma;
  ListaAux.Clear;
  for i := 0 TO oLista_Sint.Count - 1 do
  begin
    if Length(oLista_Sint[i]) <> 1 then
      continue;
    // soma := TobjSoma(oLista_Sint.Objects[i]);
    ListaAux.Add(oLista_Sint[i]);
  end;
  for i := 0 to ListaAux.Count - 1 do
  begin
    ind := oLista_Sint.IndexOf(ListaAux[i]);
    Soma := TobjSoma(oLista_Sint.Objects[ind]);
    /// grava o 1 grau;;
    oFiltro.oTable.GotoBookmark(Soma.oMark);
    oFiltro.oTable.Edit;
    oFiltro.oTable.FieldByName('VAL1').AsFloat :=
      oFiltro.oTable.FieldByName('VAL1').AsFloat + Soma.val1;
    oFiltro.oTable.FieldByName('VAL2').AsFloat :=
      oFiltro.oTable.FieldByName('VAL2').AsFloat + Soma.val2;
    oFiltro.oTable.FieldByName('VAL3').AsFloat :=
      oFiltro.oTable.FieldByName('VAL3').AsFloat + Soma.val3;
    oFiltro.oTable.FieldByName('SDOVIRTUAL').AsFloat :=
      oFiltro.oTable.FieldByName('VAL1').AsFloat + oFiltro.oTable.FieldByName
      ('VAL2').AsFloat - oFiltro.oTable.FieldByName('VAL3').AsFloat;
    oFiltro.oTable.POst;

  end;

  oFiltro.oTable.GotoBookmark(bMark);

  {
    soma := TobjSoma(oLista_Sint.Objects[i]);
    if (soma.val1 = 0.0) and (soma.val2 = 0.0) and (soma.val3 = 0.0) then
    begin
    oFiltro.oTable.GotoBookmark(soma.oMark);
    oFiltro.oTable.Edit;
    oFiltro.oTable.FieldByName('ZERADO').AsInteger := 1;
    oFiltro.oTable.Post;
    end
    else
    begin
    oFiltro.oTable.GotoBookmark(soma.oMark);
    oFiltro.oTable.Edit;
    oFiltro.oTable.FieldByName('VAL1').asFloat :=
    oFiltro.oTable.FieldByName('VAL1').asFloat + soma.val1;
    oFiltro.oTable.FieldByName('VAL2').asFloat :=
    oFiltro.oTable.FieldByName('VAL2').asFloat + soma.val2;
    oFiltro.oTable.FieldByName('VAL3').asFloat :=
    oFiltro.oTable.FieldByName('VAL3').asFloat + soma.val3;
    oFiltro.oTable.FieldByName('SDOVIRTUAL').asFloat :=
    oFiltro.oTable.FieldByName('VAL1').asFloat + oFiltro.oTable.FieldByName
    ('VAL2').asFloat - oFiltro.oTable.FieldByName('VAL3').asFloat;

    oFiltro.oTable.Post;
    end; }

end;

function TFrmBalancoNovo.Sele_Balanco: Boolean;

var
  numconta, tconta: string;
  // Mat_Sint := [ [], [], [] ]
  Mat_Cop: TStrings;
  Soma, outrosoma: TobjSoma;
  i: integer;
  bMark: TBytes;
begin
  result := true;
  Mat_Cop := TStringList.Create;
  /// * Verifica a data da ultima atualizacao do Balanco. Isto para cada registro*/
  // /* Se a data da ultima atualizacao for menor
  // que a data1 do periodo. OK. Realize oPeracao.
  // Caso Contrario, avise: Dados de Balanco ja atualizados,e,encerre*/

  oFiltro.oTable.Edit;
  oFiltro.oTable.FieldByName('VAL1').AsFloat := 0;
  oFiltro.oTable.FieldByName('VAL2').AsFloat := 0;
  oFiltro.oTable.FieldByName('VAL3').AsFloat := 0;
  oFiltro.oTable.FieldByName('SDOVIRTUAL').AsFloat := 0;
  oFiltro.oTable.FieldByName('INDICE').AsString := '';
  oFiltro.oTable.POst;

  numconta := oFiltro.oTable.FieldByName('NUMCONTA').AsString;
  { IF Grupo_Balanco <> Copy(numconta, 1, length(Grupo_Balanco)) then
    begin
    Grupo_Balanco := Copy(numconta, 1, length(Grupo_Balanco));
    DescarregaTotais(Mat_Sint);
    Mat_Sint.Clear;
    end; }
  IF Copy(numconta, 6, 3) = '000' then
  begin
    Soma := TobjSoma.Create;
    Soma.oMark := oFiltro.oTable.GetBookmark;
    if (Copy(numconta, 2, 7) = '0000000') then
      Mat_Sint.AddObject(Copy(numconta, 1, 1), Soma)
    else if Copy(numconta, 3, 6) = '000000' then
      Mat_Sint.AddObject(Copy(numconta, 1, 2), Soma)
    else if Copy(numconta, 4, 5) = '00000' then
      Mat_Sint.AddObject(Copy(numconta, 1, 3), Soma)
    else
      Mat_Sint.AddObject(Copy(numconta, 1, 5), Soma);
    exit;
  end;
  // * Pesquisa se Numconta eh uma conta financeira oficial */

  outrosoma := TobjSoma.Create;
  outrosoma.val1 := 0.0;
  outrosoma.val2 := 0.0;
  outrosoma.val3 := 0.0;

  adoBancos.filter := 'CONTAB =  ' +
    QUotedStr(oFiltro.oTable.FieldByName('NUMCONTA').AsString);
  adoBancos.filtered := true;
  if (adoBancos.RecordCount > 0) then
  begin
    tconta := adoBancos.FieldByName('BANCONUM').AsString +
      StringofChar(' ', 23);
    BcoDebitoMov.filter := 'CONTA = ' + QUotedStr(tconta);
    BcoDebitoMov.filtered := true;
    if BcoDebitoMov.RecordCount > 0 then
      outrosoma.val2 := outrosoma.val2 + BcoDebitoMov.FieldByName
        ('VALOR1').AsFloat;

    BcoDebitoAnt.filter := 'CONTA = ' + QUotedStr(tconta);
    BcoDebitoAnt.filtered := true;
    if BcoDebitoAnt.RecordCount > 0 then
      outrosoma.val1 := outrosoma.val1 + BcoDebitoAnt.FieldByName
        ('VALOR1').AsFloat;

    BcoCreditoMov.filter := 'CONTA = ' + QUotedStr(tconta);
    BcoCreditoMov.filtered := true;
    if BcoCreditoMov.RecordCount > 0 then
      outrosoma.val3 := outrosoma.val3 + BcoCreditoMov.FieldByName
        ('VALOR1').AsFloat;

    BcoCreditoAnt.filter := 'CONTA = ' + QUotedStr(tconta);
    BcoCreditoAnt.filtered := true;
    if BcoCreditoAnt.RecordCount > 0 then
      outrosoma.val1 := outrosoma.val1 - BcoCreditoAnt.FieldByName
        ('VALOR1').AsFloat;

  end
  else
  begin
    adoDebitoMov.filter := 'NUMCONTA = ' +
      QUotedStr(oFiltro.oTable.FieldByName('NUMCONTA').AsString);
    adoDebitoMov.filtered := true;
    if adoDebitoMov.RecordCount > 0 then
      outrosoma.val2 := outrosoma.val2 + adoDebitoMov.FieldByName
        ('VALOR1').AsFloat;

    AdoDebitoAnt.filter := 'NUMCONTA = ' +
      QUotedStr(oFiltro.oTable.FieldByName('NUMCONTA').AsString);
    AdoDebitoAnt.filtered := true;
    if AdoDebitoAnt.RecordCount > 0 then
      outrosoma.val1 := outrosoma.val1 + AdoDebitoAnt.FieldByName
        ('VALOR1').AsFloat;

    AdoCreditoMov.filter := 'NUMCONTA = ' +
      QUotedStr(oFiltro.oTable.FieldByName('NUMCONTA').AsString);
    AdoCreditoMov.filtered := true;
    if AdoCreditoMov.RecordCount > 0 then
      outrosoma.val3 := outrosoma.val3 + AdoCreditoMov.FieldByName
        ('VALOR1').AsFloat;

    AdoCreditoAnt.filter := 'NUMCONTA = ' +
      QUotedStr(oFiltro.oTable.FieldByName('NUMCONTA').AsString);
    AdoCreditoAnt.filtered := true;
    if AdoCreditoAnt.RecordCount > 0 then
      outrosoma.val1 := outrosoma.val1 - AdoCreditoAnt.FieldByName
        ('VALOR1').AsFloat;

  end;

  outrosoma.val1 := outrosoma.val1 + oFiltro.oTable.FieldByName('SDO').AsFloat;

  if (outrosoma.val1 = 0.0) AND (outrosoma.val2 = 0.0) AND (outrosoma.val3 = 0.0)
  then
  begin
    result := false;
    oFiltro.oTable.Edit;
    oFiltro.oTable.FieldByName('ZERADO').AsInteger := 1;
    oFiltro.oTable.POst;
    exit;
  end;

  // outrosoma.val1 := outrosoma.val1 + oFiltro.oTable.FieldByName('SDO').AsFloat;
  oFiltro.oTable.Edit;
  oFiltro.oTable.FieldByName('VAL1').AsFloat :=
    oFiltro.oTable.FieldByName('VAL1').AsFloat + outrosoma.val1;
  oFiltro.oTable.FieldByName('VAL2').AsFloat :=
    oFiltro.oTable.FieldByName('VAL2').AsFloat + outrosoma.val2;
  oFiltro.oTable.FieldByName('VAL3').AsFloat :=
    oFiltro.oTable.FieldByName('VAL3').AsFloat + outrosoma.val3;
  oFiltro.oTable.FieldByName('SDOVIRTUAL').AsFloat :=
    oFiltro.oTable.FieldByName('VAL1').AsFloat + oFiltro.oTable.FieldByName
    ('VAL2').AsFloat - oFiltro.oTable.FieldByName('VAL3').AsFloat;

  oFiltro.oTable.POst;

  i := Mat_Sint.IndexOf(Copy(oFiltro.oTable.FieldByName('NUMCONTA')
    .AsString, 1, 5));
  if i <> -1 then
  begin
    // bMark := oFiltro.oTable.GetBookMark;
    Soma := TobjSoma(Mat_Sint.Objects[i]);
    Soma.val1 := Soma.val1 + oFiltro.oTable.FieldByName('VAL1').AsFloat;
    Soma.val2 := Soma.val2 + oFiltro.oTable.FieldByName('VAL2').AsFloat;
    Soma.val3 := Soma.val3 + oFiltro.oTable.FieldByName('VAL3').AsFloat;
    Mat_Sint.Objects[i] := Soma;
  end;

  { Mat_Cop.Clear;
    for i := 0 to Mat_Sint.Count - 1 do
    begin
    soma := TobjSoma(Mat_Sint.Objects[i]);
    if (Mat_Sint[i] = Copy(oFiltro.oTable.FieldbyName('NUMCONTA').asString, 1,
    length(Mat_Sint[i]))) then
    begin
    soma.val1 := soma.val1 + outrosoma.val1;
    soma.val2 := soma.val2 + outrosoma.val2;
    soma.val3 := soma.val3 + outrosoma.val3;
    Mat_Cop.AddObject(Mat_Sint[i], soma);
    end
    else if (soma.val1 = 0) AND (soma.val2 = 0) AND (soma.val3 = 0) then
    begin
    bMark := oFiltro.oTable.GetBookmark;
    oFiltro.oTable.GotoBookmark(soma.oMark);
    oFiltro.oTable.Edit;
    oFiltro.oTable.FieldbyName('zerado').AsInteger := 1;
    oFiltro.oTable.Post;
    // oFiltro.oTable.Delete;
    oFiltro.oTable.GotoBookmark(bMark);
    end
    else
    begin
    bMark := oFiltro.oTable.GetBookmark;
    oFiltro.oTable.GotoBookmark(soma.oMark);
    oFiltro.oTable.Edit;
    oFiltro.oTable.FieldbyName('VAL1').asFloat :=
    oFiltro.oTable.FieldbyName('VAL1').asFloat + soma.val1;
    oFiltro.oTable.FieldbyName('VAL2').asFloat :=
    oFiltro.oTable.FieldbyName('VAL2').asFloat + soma.val2;
    oFiltro.oTable.FieldbyName('VAL3').asFloat :=
    oFiltro.oTable.FieldbyName('VAL3').asFloat + soma.val3;
    oFiltro.oTable.FieldbyName('SDOVIRTUAL').asFloat :=
    oFiltro.oTable.FieldbyName('VAL1').asFloat + oFiltro.oTable.FieldbyName
    ('VAL2').asFloat - oFiltro.oTable.FieldbyName('VAL3').asFloat;

    oFiltro.oTable.Post;
    oFiltro.oTable.GotoBookmark(bMark);
    end;
    end;
    Mat_Sint.Clear;
    for i := 0 to Mat_Cop.Count - 1 do
    Mat_Sint.AddObject(Mat_Cop[i], Mat_Cop.Objects[i]);
    result := true; }
end;

{ function TFrmBalancoNovo.Sele_Balanco: Boolean;

  var
  numconta, tconta: string;
  // Mat_Sint := [ [], [], [] ]
  Mat_Cop: TStrings;
  soma, outrosoma: TobjSoma;
  i: integer;
  bMark: TBytes;
  begin
  result := true;
  Mat_Cop := TStringList.Create;
  /// * Verifica a data da ultima atualizacao do Balanco. Isto para cada registro*/
  // /* Se a data da ultima atualizacao for menor
  // que a data1 do periodo. OK. Realize oPeracao.
  // Caso Contrario, avise: Dados de Balanco ja atualizados,e,encerre*/

  oFiltro.oTable.Edit;
  oFiltro.oTable.FieldbyName('VAL1').asFloat := 0;
  oFiltro.oTable.FieldbyName('VAL2').asFloat := 0;
  oFiltro.oTable.FieldbyName('VAL3').asFloat := 0;
  oFiltro.oTable.FieldbyName('SDOVIRTUAL').asFloat := 0;
  oFiltro.oTable.FieldbyName('INDICE').asString := '';
  oFiltro.oTable.Post;

  numconta := oFiltro.oTable.FieldbyName('NUMCONTA').asString;
  IF Grupo_Balanco <> Copy(numconta, 1, length(Grupo_Balanco)) then
  begin
  Grupo_Balanco := Copy(numconta, 1, length(Grupo_Balanco));
  DescarregaTotais(Mat_Sint);
  Mat_Sint.Clear;
  end;
  { IF inkey() == 27
  KEYBOARD(CHR(27))
  RETURN(.F.)
  ENDIF ]
  // guarda as contas_sinteticas
  IF Copy(numconta, 6, 3) = '000' then
  begin
  soma := TobjSoma.Create;
  soma.oMark := oFiltro.oTable.GetBookmark;
  if (Copy(numconta, 2, 7) = '0000000') then
  Mat_Sint.AddObject(Copy(numconta, 1, 1), soma)
  else if Copy(numconta, 3, 6) = '000000' then
  Mat_Sint.AddObject(Copy(numconta, 1, 2), soma)
  else if Copy(numconta, 4, 5) = '00000' then
  Mat_Sint.AddObject(Copy(numconta, 1, 3), soma)
  else
  Mat_Sint.AddObject(Copy(numconta, 1, 5), soma);
  exit;
  end;
  // * Pesquisa se Numconta eh uma conta financeira oficial */


  IF (trim(tconta) = '') then
  begin
  if (oFiltro.oTable.FieldbyName('SDO').asFloat <> 0) then
  // So opera o saldo, quando a conta nao existe no desc2.
  begin
  Mat_Cop.Clear; // := [[],[],[]]
  FOR i := 0 TO Mat_Sint.Count - 1 do
  begin
  soma := TobjSoma(Mat_Sint.Objects[i]); // LEN(Mat_Sint[2])
  if Mat_Sint[i] = Copy(numconta, 1, length(Mat_Sint[i])) then
  begin
  soma.val1 := soma.val1 + oFiltro.oTable.FieldbyName('SDO').asFloat;
  Mat_Cop.AddObject(Mat_Sint[i], soma);
  end
  else if (soma.val1 = 0) and (soma.val2 = 0) and (soma.val3 = 0) then
  begin
  bMark := oFiltro.oTable.GetBookmark;
  oFiltro.oTable.GotoBookmark(soma.oMark);
  oFiltro.oTable.Edit;
  oFiltro.oTable.FieldbyName('zerado').AsInteger := 1;
  oFiltro.oTable.Post;
  oFiltro.oTable.GotoBookmark(bMark);

  end
  else
  begin
  bMark := oFiltro.oTable.GetBookmark;
  oFiltro.oTable.GotoBookmark(soma.oMark);
  oFiltro.oTable.Edit;
  oFiltro.oTable.FieldbyName('VAL1').asFloat :=
  oFiltro.oTable.FieldbyName('VAL1').asFloat + soma.val1;
  oFiltro.oTable.FieldbyName('VAL2').asFloat :=
  oFiltro.oTable.FieldbyName('VAL2').asFloat + soma.val2;
  oFiltro.oTable.FieldbyName('VAL3').asFloat :=
  oFiltro.oTable.FieldbyName('VAL3').asFloat + soma.val3;
  oFiltro.oTable.FieldbyName('SDOVIRTUAL').asFloat :=
  oFiltro.oTable.FieldbyName('VAL1').asFloat +
  oFiltro.oTable.FieldbyName('VAL2').asFloat -
  oFiltro.oTable.FieldbyName('VAL3').asFloat;

  oFiltro.oTable.Post;
  oFiltro.oTable.GotoBookmark(bMark);

  end;

  end;

  // DO WHILE !RLOCK(); ENDDO
  oFiltro.oTable.Edit;
  oFiltro.oTable.FieldbyName('VAL1').asFloat :=
  oFiltro.oTable.FieldbyName('SDO').asFloat;
  oFiltro.oTable.Post;
  Mat_Sint.Clear;
  for i := 0 to Mat_Cop.Count - 1 do
  Mat_Sint.AddObject(Mat_Cop[i], Mat_Cop.Objects[i]);
  result := true;
  exit;
  end
  else
  begin
  result := false;
  exit;
  end;
  end;

  adoDebitoMov.Filter := 'NUMCONTA = '+oFiltro.oTable.FieldByName('NUMCONTA').AsString;
  adoDebitoMov.Filtered := true;
  if adoDebitoMov.RecordCount > 0 then
  outrosoma.val2 := outrosoma.val2+adoDebitoMov.FieldbyName('VALOR1').AsFloat;

  adoDebitoANt.Filter := 'NUMCONTA = '+oFiltro.oTable.FieldByName('NUMCONTA').AsString;
  adoDebitoAnt.Filtered := true;
  if adoDebitoAnt.RecordCount > 0 then
  outrosoma.val2 := outrosoma.val2+adoDebitoAnt.FieldbyName('VALOR1').AsFloat;

  adoCreditoMov.Filter := 'NUMCONTA = '+oFiltro.oTable.FieldByName('NUMCONTA').AsString;
  adoCreditoMov.Filtered := true;
  if adoCreditoMov.RecordCount > 0 then
  outrosoma.val3 := outrosoma.val3+adoCreditoMov.FieldbyName('VALOR1').AsFloat;

  adoCreditoANt.Filter := 'NUMCONTA = '+oFiltro.oTable.FieldByName('NUMCONTA').AsString;
  adoCreditoAnt.Filtered := true;
  if adoCreditoAnt.RecordCount > 0 then
  outrosoma.val3 := outrosoma.val3+adoCreditoAnt.FieldbyName('VALOR1').AsFloat;


  [  if rgAntiBalanco.ItemIndex = 0 then
  begin
  outrosoma := Verifique_Sdos(tconta, dtData1.Date, dtData2.Date,
  oFiltro.oTable.FieldbyName('DATA').AsDateTime + 1);
  end
  else
  begin
  outrosoma := Anti_Verifique(tconta, dtData1.Date, dtData2.Date,
  oFiltro.oTable.FieldbyName('DATA').AsDateTime + 1);
  end;]


  if (outrosoma.val1 = 0) AND (outrosoma.val2 = 0) AND (outrosoma.val3 = 0) AND
  (oFiltro.oTable.FieldbyName('SDO').asFloat = 0.0) then
  begin
  result := false;
  exit;
  end;


  outrosoma.val1 := outrosoma.val1 + oFiltro.oTable.FieldbyName('SDO').asFloat;
  oFiltro.oTable.Edit;
  oFiltro.oTable.FieldbyName('VAL1').asFloat :=
  oFiltro.oTable.FieldbyName('VAL1').asFloat + outrosoma.val1;
  oFiltro.oTable.FieldbyName('VAL2').asFloat :=
  oFiltro.oTable.FieldbyName('VAL2').asFloat + outrosoma.val2;
  oFiltro.oTable.FieldbyName('VAL3').asFloat :=
  oFiltro.oTable.FieldbyName('VAL3').asFloat + outrosoma.val3;
  oFiltro.oTable.FieldbyName('SDOVIRTUAL').asFloat :=
  oFiltro.oTable.FieldbyName('VAL1').asFloat + oFiltro.oTable.FieldbyName
  ('VAL2').asFloat - oFiltro.oTable.FieldbyName('VAL3').asFloat;

  oFiltro.oTable.Post;

  Mat_Cop.Clear;
  for i := 0 to Mat_Sint.Count - 1 do
  begin
  soma := TobjSoma(Mat_Sint.Objects[i]);
  if (Mat_Sint[i] = Copy(oFiltro.oTable.FieldbyName('NUMCONTA').asString, 1,
  length(Mat_Sint[i]))) then
  begin
  soma.val1 := soma.val1 + outrosoma.val1;
  soma.val2 := soma.val2 + outrosoma.val2;
  soma.val3 := soma.val3 + outrosoma.val3;
  Mat_Cop.AddObject(Mat_Sint[i], soma);
  end
  else if (soma.val1 = 0) AND (soma.val2 = 0) AND (soma.val3 = 0) then
  begin
  bMark := oFiltro.oTable.GetBookmark;
  oFiltro.oTable.GotoBookmark(soma.oMark);
  oFiltro.oTable.Edit;
  oFiltro.oTable.FieldbyName('zerado').AsInteger := 1;
  oFiltro.oTable.Post;
  // oFiltro.oTable.Delete;
  oFiltro.oTable.GotoBookmark(bMark);
  end
  else
  begin
  bMark := oFiltro.oTable.GetBookmark;
  oFiltro.oTable.GotoBookmark(soma.oMark);
  oFiltro.oTable.Edit;
  oFiltro.oTable.FieldbyName('VAL1').asFloat :=
  oFiltro.oTable.FieldbyName('VAL1').asFloat + soma.val1;
  oFiltro.oTable.FieldbyName('VAL2').asFloat :=
  oFiltro.oTable.FieldbyName('VAL2').asFloat + soma.val2;
  oFiltro.oTable.FieldbyName('VAL3').asFloat :=
  oFiltro.oTable.FieldbyName('VAL3').asFloat + soma.val3;
  oFiltro.oTable.FieldbyName('SDOVIRTUAL').asFloat :=
  oFiltro.oTable.FieldbyName('VAL1').asFloat + oFiltro.oTable.FieldbyName
  ('VAL2').asFloat - oFiltro.oTable.FieldbyName('VAL3').asFloat;

  oFiltro.oTable.Post;
  oFiltro.oTable.GotoBookmark(bMark);
  end;
  end;
  Mat_Sint.Clear;
  for i := 0 to Mat_Cop.Count - 1 do
  Mat_Sint.AddObject(Mat_Cop[i], Mat_Cop.Objects[i]);
  result := true;
  end;
}

{ fin_oficial[1] = tbanco)
  fin_oficial[2] = BA->CONTAB)
  fin_oficial[3] := PLA->DESC2)
  contas_fin[1] := tbanco
  contas_fin[2] := DESC2
}

{
  function TFrmBalancoNovo.AtualizaPlano: Boolean;
  begin
  LOCAL atual_valor := .oBro:Atual, i, tsele := SELECT()
  IF MONTH(.oFil:var[1,1] - 1) ==  MONTH(.oFil:var[1,1])
  Disp_Msg("Tem que Ser o 1. dia do Mes",20)
  RETURN(NIL)
  ENDIF
  IF MONTH(.oFil:var[1,2] + 1) ==  MONTH(.oFil:var[1,2])
  Disp_Msg("Tem que Ser o ultimo dia do Mes",20)
  RETURN(NIL)
  ENDIF
  IF !EMPTY(.oFil:Var[2,1])
  Disp_Msg("Tem que Ser o Plano Inteiro",20)
  RETURN(NIL)
  ENDIF
  IF !Confirmas(20,40,"Atualiza Plano de Contas?")
  RETURN(NIL)
  ENDIF
  .Arquivos[_PLACON]:Inicia_Arq()
  FOR i = 1 TO LEN(.oBro:Buffer)/4
  .oBro:Leia(i)
  // salva valores ultima atualizacao
  DO WHILE !RLOCK(); ENDDO
  FIELD->ANT_SDO   := SDO
  FIELD->DATA_ANT  := DATA
  FIELD->DATA      := .oFil:var[1,2]
  FIELD->SDO     := VAL1 + VAL2 - VAL3
  UNLOCK
  NEXT
  GOTO TOP
  DO WHILE !EOF()
  IF DATA <> .oFil:var[1,2]
  DO WHILE !RLOCK(); ENDDO
  FIELD->DATA_ANT  := DATA
  FIELD->DATA      := .oFil:var[1,2]
  UNLOCK
  ENDIF
  SKIP
  ENDDO
  SELE &tsele
  .oBro:Atual := atual_valor

  end; }

{ function TFrmBalancoNovo.Check_Conta(campodbf: string): Boolean;
  begin
  result := false;
  if campodbf = '' then
  exit;
  adoBancos.Filter := 'BancoNum = ' + QuotedStr(trim(campodbf));
  adoBancos.Filtered := true;
  if adoBancos.RecordCount > 0 then
  result := true
  else
  begin
  //result := false;
  adoPesqPlacon.Filter := 'DESC2 = ' + QuotedStr(campodbf);
  adoPesqPlacon.Filtered := true;
  if (adoPesqPlacon.RecordCount > 0) then
  If (Copy(adoPesqPlacon.FieldbyName('NUMCONTA').asString, 6, 3) <> '000')
  then
  result := true;
  end;
  end; }
{
  FUNCTION check_conta(campodbf)
  LOCAL ret := .F. , tsele, nreg, torder2
  IF EMPTY(campodbf)
  RETURN(.T.)
  ENDIF
  /* Verifica se Registro eh do tipo financeiro */
  IF ASCAN(Fin_Oficial[1],ALLTRIM(campodbf)) # 0
  ret := .T.
  ELSEIF ASCAN(Contas_Fin[1],ALLTRIM(campodbf)) == 0 // nao eh conta financeira
  tsele := SELECT()
  .Arquivos[_PLACON]:Inicia_Arq()
  nreg := RECNO()
  torder2 := INDEXORD()
  SET ORDER TO 2
  SEEK campodbf
  IF !EOF()
  IF SUBS(NUMCONTA,6,3) <> "000"
  ret := .T.
  ENDIF
  ENDIF
  GOTO nreg
  SET ORDER TO torder2
  SELE &tsele
  ENDIF
  RETURN(ret)

}
{ fin_oficial[1] = tbanco)
  fin_oficial[2] = BA->CONTAB)
  fin_oficial[3] := PLA->DESC2)
  contas_fin[1] := tbanco
  contas_fin[2] := DESC2
}

{ function TFrmBalancoNovo.Anti_Verifique(tconta: string;
  data1, data2, ult_data_bal: TDate): TobjSoma;
  var
  campo1, campo2: TList;
  oMark: TMark;
  odata: TDataCompara;
  Listdata1, Listdata2: TList;
  num1, num2: integer;
  begin
  result := TobjSoma.Create;
  // Rotina p/ debitos
  adoMovFIn.Filter := '(DEBITO = ' + QuotedStr(tconta) + ') and (DATA >= #' +
  FormatDateTime('dd/mm/yyyy', data1) + '#) ';
  adoMovFIn.Filtered := true;
  adoMovFIn.Sort := 'DATA,DOC';

  while not(adoMovFIn.eof) and (adoMovFIn.FieldbyName('DATA').AsDateTime <=
  data2) AND (tconta = adoMovFIn.FieldbyName('DEBITO').asString) do
  begin
  if Check_Conta(adoMovFIn.FieldbyName('CREDITO').asString) then
  begin
  result.val2 := result.val2 + adoMovFIn.FieldbyName('VALOR').asFloat;
  result.val1 := result.val1 - adoMovFIn.FieldbyName('VALOR').asFloat;
  end;
  adoMovFIn.Next;
  end;

  while not(adoMovFIn.eof) and (adoMovFIn.FieldbyName('DATA').AsDateTime <
  ult_data_bal) AND (tconta = adoMovFIn.FieldbyName('DEBITO').asString) do
  begin
  if Check_Conta(adoMovFIn.FieldbyName('CREDITO').asString) then
  result.val1 := result.val1 - adoMovFIn.FieldbyName('VALOR').asFloat;
  adoMovFIn.Next;
  end;

  adoMovFIn.Filter := '(CREDITO = ' + QuotedStr(tconta) + ') and (DATA >= #' +
  FormatDateTime('dd/mm/yyyy', ult_data_bal) + '#) ';
  adoMovFIn.Filtered := true;
  adoMovFIn.Sort := 'DATA';

  while not(adoMovFIn.eof) and (adoMovFIn.FieldbyName('DATA').AsDateTime <=
  data2) AND (tconta = adoMovFIn.FieldbyName('CREDITO').asString) do
  begin
  if Check_Conta(adoMovFIn.FieldbyName('DEBITO').asString) then
  begin
  result.val3 := result.val3 + adoMovFIn.FieldbyName('VALOR').asFloat;
  result.val1 := result.val1 + adoMovFIn.FieldbyName('VALOR').asFloat;
  end;
  adoMovFIn.Next;
  end;

  while not(adoMovFIn.eof) and (adoMovFIn.FieldbyName('DATA').AsDateTime <
  ult_data_bal) AND (tconta = adoMovFIn.FieldbyName('CREDITO').asString) do
  begin
  if Check_Conta(adoMovFIn.FieldbyName('DEBITO').asString) then
  result.val1 := result.val1 + adoMovFIn.FieldbyName('VALOR').asFloat;
  adoMovFIn.Next;
  end;

  end;
}
{ function TFrmBalancoNovo.Verifique_Sdos(tconta: string;
  data1, data2, ult_data_bal: TDate): TobjSoma;
  var
  campo1, campo2: TList;
  oMark: TMark;
  odata: TDataCompara;
  Listdata1, Listdata2: TList;
  num1, num2: integer;
  begin
  result := TobjSoma.Create;

  // Rotina p/ debitos
  adoMovFIn.Filter := '(DEBITO = ' + QuotedStr(tconta) + ') and (DATA >= #' +
  FormatDateTime('dd/mm/yyyy', ult_data_bal) + '#) ';
  adoMovFIn.Filtered := true;
  adoMovFIn.Sort := 'DATA';

  while not(adoMovFIn.eof) and (adoMovFIn.FieldbyName('DATA').AsDateTime <
  data1) AND (tconta = adoMovFIn.FieldbyName('DEBITO').asString) do
  begin
  if Check_Conta(adoMovFIn.FieldbyName('CREDITO').asString) then
  result.val1 := result.val1 + adoMovFIn.FieldbyName('VALOR').asFloat;
  adoMovFIn.Next;
  end;

  while not(adoMovFIn.eof) and (adoMovFIn.FieldbyName('DATA').AsDateTime <=
  data2) AND (tconta = adoMovFIn.FieldbyName('DEBITO').asString) do
  begin
  if Check_Conta(adoMovFIn.FieldbyName('CREDITO').asString) then
  begin
  result.val2 := result.val2 + adoMovFIn.FieldbyName('VALOR').asFloat;
  end;
  adoMovFIn.Next;
  end;

  adoMovFIn.Filter := '(CREDITO = ' + QuotedStr(tconta) + ') and (DATA >= #' +
  FormatDateTime('dd/mm/yyyy', ult_data_bal) + '#) ';
  adoMovFIn.Filtered := true;
  adoMovFIn.Sort := 'DATA';
  while not(adoMovFIn.eof) and (adoMovFIn.FieldbyName('DATA').AsDateTime <
  data1) AND (tconta = adoMovFIn.FieldbyName('CREDITO').asString) do
  begin
  if Check_Conta(adoMovFIn.FieldbyName('DEBITO').asString) then
  result.val1 := result.val1 - adoMovFIn.FieldbyName('VALOR').asFloat;
  adoMovFIn.Next;
  end;

  while not(adoMovFIn.eof) and (adoMovFIn.FieldbyName('DATA').AsDateTime <=
  data2) AND (tconta = adoMovFIn.FieldbyName('CREDITO').asString) do
  begin
  if Check_Conta(adoMovFIn.FieldbyName('DEBITO').asString) then
  begin
  result.val3 := result.val3 + adoMovFIn.FieldbyName('VALOR').asFloat;
  end;
  adoMovFIn.Next;
  end;

  end; }

end.

{
  #define LI_SEPH CHR(196)
  #define LI_SEPV CHR(179)

  #include "INKEY.ch"
  #include "GetExit.ch"


  #include "\nclass\Class.ch"
  #include "\nclass\FilClass.ch"
  #include "\nclass\LinClass.ch"
  #include "\nclass\ArqClass.ch"
  #include "\nclass\BroClass.ch"
  #include "\nclass\TekClass.ch"
  #include "\nclass\ImpClass.ch"
  #include "\nclass\PrmClass.ch"
  #include "\nclass\EdiClass.ch"
  #include "NumArq.Ch"



  FUNCTION Cx_balanc()
  LOCAL ofil, oArq, oBro, oImp , cores_filtro, oPrm
  LOCAL  tsele := SELECT(), nreg := RECNO(), firma
  .Arquivos[_PLACON]:Inicia_Arq()
  SEEK "00000000"
  IF !EOF()
  firma := DESCRICAO
  ENDIF
  SELE &tsele
  IF !EMPTY(nreg)
  GOTO nreg
  ENDIF
  IF ISCOLOR()
  cores_filtro := "N/BG,R/BG,B/W,R/W"
  ELSE
  cores_filtro := "N+/W,W+/N,N/N,N/N"
  ENDIF


  ofil := FiltNew({10,20,20,75 } , cores_filtro,
{ |ofil|Ajude_Dbf(ofil) } ,; NIL, { |oFil|Abert(oFil) } , ).oFil: oArq :=
  _PLACON.Arquivos[_PLACON]: Inicia_Arq()

// marg_esq, max_lin, Sep_Lin ,titulos
  oImp := ImpNew(0, 60, LI_SEPH, { |ofil|func_titulos(ofil,firma) } ,
{ |primeira_vez|quebra_linha(primeira_vez) } ).oImp: Impressora := NIL
// este comando eh usado p/ habilitar o sistema a pedir a escolha de uma das impressora
  .oImp: Marg_Esq := 4. oFil: AddImp(oImp)

  Cria_Linhas(oFil)

  Cria_Brow(oFil).oFil: partida()SELE &tsele IF ! EMPTY(nreg) GOTO nreg ENDIF

  RETURN(NIL)

  STATIC FUNCTION quebra_Linha(primeira_vez)LOCAL ret :=
  .F.STATIC que_bra IF primeira_vez que_bra := SUBS(numconta, 1,
  1)ret := .T.ENDIF IF que_bra <> SUBS(numconta, 1, 1)que_bra := SUBS(numconta,
  1, 1)ret := .T.ENDIF RETURN(ret)

  * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * *
  * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * *
  * * * * * Edicao do filtro com os Campos DE SELECAO * * * * * * * * * * * * *
  * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * *
  * * * * * * * * * * * * * * * * * * * * * * * * * * *

  STATIC FUNCTION Cria_Linhas(oFil)LOCAL olinha, GetLin := { ], oPrm
  // 1. Linha

  GetLin := {]
  // 1.Coluna
  AADD(GetLin,GetNew())
  GetLin[1]:block := { |valor|IF( PCOUNT() >0 ,;
  .ofil:var[1,1] := valor,.ofil:var[1,1] ) ]


  GetLin[1]:postblock := {||Seta_Periodo(oFil) ]

  // 2.Coluna
  AADD(GetLin,GetNew())
  GetLin[2]:block := { |valor|IF( PCOUNT() >0 ,;
  .ofil:var[1,2] := valor,.ofil:var[1,2] ) ]


  GetLin[2]:postblock := {||Seta_2Periodo(oFil)]


  olinha := LinNew("~Periodo.......:",{DATE(),CTOD("  /  /  ")],GetLin,;
  {||.T.],;
  {|ofil|IIF(EMPTY(.ofil:var[1,1]),.F.,.T.)] )
  .ofil:AddLin(olinha)
  // 2.Linha    ** Pesquisa Documento
  GetLin := {]
  AADD(GetLin,GetNew())
  GetLin[1]:block := { |valor|IF( PCOUNT() >0 ,;
  .ofil:var[2,1] := valor,.ofil:var[2,1] ) ]

  GetLin[1]:picture := "@!"
  // um leitor diferente quando o campo for caractere
  GetLin[1]:reader := { |x| leitor(x) ]


  olinha := LinNew("~Grupo Contas..:","", GetLin,;
  {|ofil| Sele_Balanco(oFil)] ,;
  {|ofil|IIF(!EMPTY(.ofil:var[2,1]),.T.,.T.)] )

  .ofil:AddLin(olinha)

  //3.Linha
  GetLin := {]
  // 1.Coluna
  AADD(GetLin,GetNew())

  GetLin[1]:block := { |valor|IF( PCOUNT() >0 ,;
  .ofil:var[3,1] := valor,.ofil:var[3,1] ) ]

  GetLin[1]:picture := "!"

  *** UM oBjeto Prompt sera guardado no Cargo , o Reader (Edita_Prompt)
  *** Fara que este Objeto _get atue como a Pesquisa Prompt

  oPrm := PrmNew( {"5","4"], ;  // prm_VAR (variaveis)
  {] ,;  // janela
  .T.  ) // indica Vertical e Horizontal(.F.)

  ** quando houver necessidade de Mensagem
  .oPrm:Prm_Msg :=   { {"Balanco Analitico",; // prm_MSG, formado de
  "Balanco Sintetico 4.Grau"], ; // e {ln,col,cor]
  { 20, 20+16 , "B+/W"]            ]


  *** poe Objeto/Prompt no Cargo, e Reader adequado
  GetLin[1]:Cargo := oPrm
  GetLin[1]:reader := { |oGet| Edita_Prompt(oGet) ]




  olinha := LinNew("~Grau Balanco..:",{"5"], GetLin,;
  {||Selecao_grau(.oFil:var[3,1])] ,;
  {|ofil|IIF(!EMPTY(.ofil:var[3,1]),.T.,.F.)] )

  .ofil:AddLin(olinha)
  //4.Linha
  GetLin := {]
  // 1.Coluna
  AADD(GetLin,GetNew())

  GetLin[1]:block := { |valor|IF( PCOUNT() >0 ,;
  .ofil:var[4,1] := valor,.ofil:var[4,1] ) ]

  GetLin[1]:picture := "9999"


  olinha := LinNew("~Ult.Pagina....:",{0], GetLin,;
  {||.T.] ,;
  {||.T.] )

  .ofil:AddLin(olinha)

  GetLin := {]
  // 1.Coluna
  AADD(GetLin,GetNew())

  GetLin[1]:block := { |valor|IF( PCOUNT() >0 ,;
  .ofil:var[5,1] := valor,.ofil:var[5,1] ) ]

  GetLin[1]:picture := "!"

  *** UM oBjeto Prompt sera guardado no Cargo , o Reader (Edita_Prompt)
  *** Fara que este Objeto _get atue como a Pesquisa Prompt

  oPrm := PrmNew( {"*","A"], ;  // prm_VAR (variaveis)
  {] ,;  // janela
  .T.  ) // indica Vertical e Horizontal(.F.)

  ** quando houver necessidade de Mensagem
  .oPrm:Prm_Msg :=   { {"Normal    ",; // prm_MSG, formado de
  "Anti_Balanco"], ; // e {ln,col,cor]
  { 20, 20+16 , "B+/W"]            ]


  *** poe Objeto/Prompt no Cargo, e Reader adequado
  GetLin[1]:Cargo := oPrm
  GetLin[1]:reader := { |oGet| Edita_Prompt(oGet) ]




  olinha := LinNew("~Grau Balanco..:",{"*"], GetLin,;
  {||.T.] ,;
  {|ofil|IIF(!EMPTY(.ofil:var[5,1]),.T.,.F.)] )

  .ofil:AddLin(olinha)


  RETURN(NIL)

  STATIC FUNCTION Ajude_Dbf(ofil)
  LOCAL   i := 1, tarq
  LOCAL   Sinal_Verde := .T.
  PUBLIC  Mat_Sint := {  {], {], {]  ]
  PUBLIC  Grupo_Balanco := ""
  PUBLIC  NInd := 1
  PUBLIC tbuffer := ""
  /* Erase os possiveis arquivos provisorios auxiliares do RAzao */
  FOR i = 1 TO 9
  tarq := "ind"+STR(i,1)
  IF FILE(tarq)
  ERASE &tarq
  ELSE
  EXIT
  ENDIF
  NEXT
  IF !EMPTY(.ofil:var[2,1])
  Grupo_Balanco :=  .ofil:var[2,1]
  SET ORDER TO 1
  SEEK ALLTRIM(.ofil:var[2,1])
  .ofil:fim_jet := {|ofil|Fim_Rotina(oFil,Sinal_Verde) ]
  IF .oFil:Var[5,1] == "*"
  IF DATA >= .oFil:var[1,1]
  sinal_verde := .F.
  ENDIF
  ELSE
  IF DATA <= .oFil:var[1,2]   //mudei 12.94
  sinal_verde := .F.
  ENDIF
  ENDIF
  ELSE
  SET ORDER TO 1
  GOTO TOP
  SKIP
  IF .oFil:Var[5,1] == "*"
  IF DATA >= .oFil:var[1,1]
  sinal_verde := .F.
  ENDIF
  ELSE
  IF DATA <= .oFil:var[1,2]   //mudei 12.94
  sinal_verde := .F.
  ENDIF
  ENDIF
  Grupo_Balanco := SUBS(NUMCONTA,1,1)
  .ofil:fim_jet := {|ofil|Fim_Rotina(oFil,Sinal_verde) ]
  ENDIF
  RETURN NIL


  STATIC FUNCTION Fim_Rotina(oFil,Sinal_verde)
  LOCAL ret := .T.
  DO CASE
  CASE !Sinal_Verde
  ret := .F.
  CASE (EMPTY(.oFIl:var[2,1]) .AND. EOF())  .OR. (INKEY() = 27)
  Descarrega_Totais(oFil)
  Mat_Sint := { {], {], {] ,{] ]
  ret := .F.
  CASE !EMPTY(.oFil:var[2,1]) .AND. ( ( SUBS(NUMCONTA,1,LEN(ALLTRIM(.ofil:var[2,1]))) ;
  <> ALLTRIM(.ofil:var[2,1]) ) .OR. EOF() )
  Descarrega_Totais(oFil)
  Mat_Sint := { {], {], {] ]
  ret := .F.
  ENDCASE
  IF !ret
  IF !EMPTY(tbuffer)
  MEMOWRIT("ind"+STR(Nind,1),tbuffer)
  ENDIF
  RELEASE Grupo_Balanco
  RELEASE Mat_Sint
  RELEASE Nind
  RELEASE tbuffer
  ENDIF

  RETURN(ret)

  STATIC FUNCTION Selecao_Grau(grau)
  IF grau == "5"
  RETURN(.T.)
  ENDIF
  IF grau = "4" .AND.  SUBS(NUMCONTA,6,3) <> "000"
  RETURN(.F.)
  ENDIF
  RETURN(.T.)




  FUNCTION Sele_Balanco(oFil)
  LOCAL tconta, vet := { 0, 0 ,0 ], nreg, i, mat_cop
  /* Verifica a data da ultima atualizacao do Balanco. Isto para cada registro*/
  /* Se a data da ultima atualizacao for menor
  que a data1 do periodo. OK. Realize oPeracao.
  Caso Contrario, avise: Dados de Balanco ja atualizados,e,encerre*/

  DO WHILE !RLOCK(); ENDDO
  FIELD->VAL1 := 0
  FIELD->VAL2 := 0
  FIELD->VAL3 := 0
  FIELD->INDICE := ""
  UNLOCK

  IF Grupo_Balanco <> SUBS(NUMCONTA,1,LEN(Grupo_Balanco))
  Grupo_Balanco := SUBS(NUMCONTA,1,LEN(Grupo_Balanco))
  Descarrega_Totais(oFil)
  Mat_Sint := { {], {], {] ]
  ENDIF
  IF inkey() == 27
  KEYBOARD(CHR(27))
  RETURN(.F.)
  ENDIF
  IF SUBS(NUMCONTA,6,3) == "000"
  DO CASE
  CASE SUBS(NUMCONTA,2,7) = "0000000"
  AADD(Mat_Sint[2], SUBS(NUMCONTA,1,1) )
  CASE SUBS(NUMCONTA,3,6) = "000000"
  AADD(Mat_Sint[2], SUBS(NUMCONTA,1,2) )
  CASE SUBS(NUMCONTA,4,5) = "00000"
  AADD(Mat_Sint[2], SUBS(NUMCONTA,1,3) )
  OTHERWISE
  AADD(Mat_Sint[2], SUBS(NUMCONTA,1,5) )
  ENDCASE
  AADD(Mat_Sint[1],  RECNO()  )  // posicao ocupada no buffer
  AADD(Mat_Sint[3], { 0 , 0 , 0 ] )
  // poderia colocar estas contas sinteticas num buffer de espera, para verificar se terao lancamentos no periodo
  RETURN(.T.)
  ENDIF
  /* Pesquisa se Numconta eh uma conta financeira oficial */
  /* Portanto, DA PRIORIDADE a CONTA FINANCEIRA PELO NUMERO DELA */
  tconta := ASCAN(Fin_Oficial[2],NUMCONTA)
  IF tconta # 0
  tconta := Fin_Oficial[1,tconta] + SPACE(23)  // pega o mnemonico correspondente
  ELSE
  tconta := DESC2
  ENDIF
  IF EMPTY(tconta)
  IF !EMPTY(SDO) // So opera o saldo, quando a conta nao existe no desc2.
  mat_cop := {{],{],{]]
  FOR i = 1 TO LEN(Mat_Sint[2])
  IF Mat_Sint[2,i] == SUBS(NUMCONTA,1,LEN(Mat_Sint[2,i]))
  Mat_Sint[3,i,1] += SDO
  AADD(mat_cop[1], Mat_Sint[1,i] )
  AADD(mat_cop[2], Mat_Sint[2,i] )
  AADD(mat_cop[3], ACLONE(Mat_Sint[3,i]) )
  ELSE
  IF EMPTY(Mat_Sint[3,i,1]) .AND. EMPTY(Mat_Sint[3,i,2]) .AND. ;
  EMPTY(Mat_Sint[3,i,3])
  // Retire do .obro:buffer os registro que nao tiveram saldo
  ..oFil:Brow[1]:buffer := Deleta_Buffer(..oFil:Brow[1]:buffer,;
  L2BIN(Mat_Sint[1,i])    )
  ELSE
  nreg := RECNO()
  GOTO Mat_Sint[1,i]
  DO WHILE !RLOCK(); ENDDO
  FIELD->VAL1 += Mat_Sint[3,i,1]
  FIELD->VAL2 += Mat_Sint[3,i,2]
  FIELD->VAL3 += Mat_Sint[3,i,3]
  UNLOCK
  GOTO nreg
  ENDIF
  ENDIF
  NEXT
  DO WHILE !RLOCK(); ENDDO
  FIELD->VAL1 := SDO
  UNLOCK
  Mat_Sint := ACLONE(Mat_cop)
  Mat_Cop := {]
  RETURN(.T.)
  ENDIF
  RETURN(.F.)
  ENDIF
  IF .oFil:Var[5,1] == "*"
  vet := Verifique_Sdos(tconta, .ofil:var[1,1], ;
  IIF(EMPTY(.ofil:var[1,2]),.oFil:var[1,1],.oFil:var[1,2]) ,DATA+1)
  ELSE
  vet := Anti_Verifique(tconta, .ofil:var[1,1], ;
  IIF(EMPTY(.ofil:var[1,2]),.oFil:var[1,1],.oFil:var[1,2]) ,DATA+1)
  ENDIF
  IF EMPTY(vet[1]) .AND. EMPTY(vet[2]) .AND. EMPTY(vet[3]) .AND. EMPTY(SDO)
  RETURN(.F.)
  ENDIF

  vet[1] += SDO
  DO WHILE !RLOCK(); ENDDO
  FIELD->VAL1 := vet[1]
  FIELD->VAL2 := vet[2]
  FIELD->VAL3 := vet[3]
  UNLOCK
  mat_cop := {{],{],{]]
  FOR i = 1 TO LEN(Mat_Sint[2])
  IF Mat_Sint[2,i] == SUBS(NUMCONTA,1,LEN(Mat_Sint[2,i]))
  Mat_Sint[3,i,1] += vet[1]
  Mat_Sint[3,i,2] += vet[2]
  Mat_Sint[3,i,3] += vet[3]
  AADD(mat_cop[1], Mat_Sint[1,i] )
  AADD(mat_cop[2], Mat_Sint[2,i] )
  AADD(mat_cop[3], ACLONE(Mat_Sint[3,i]) )
  ELSE
  IF EMPTY(Mat_Sint[3,i,1]) .AND. EMPTY(Mat_Sint[3,i,2]) .AND. ;
  EMPTY(Mat_Sint[3,i,3])
  // Retire do .obro:buffer os registro que nao tiveram saldo
  ..oFil:Brow[1]:buffer := Deleta_Buffer(..oFil:Brow[1]:buffer,;
  L2BIN(Mat_Sint[1,i])    )
  ELSE
  nreg := RECNO()
  GOTO Mat_Sint[1,i]
  DO WHILE !RLOCK(); ENDDO
  FIELD->VAL1 += Mat_Sint[3,i,1]
  FIELD->VAL2 += Mat_Sint[3,i,2]
  FIELD->VAL3 += Mat_Sint[3,i,3]
  UNLOCK
  GOTO nreg
  ENDIF
  ENDIF
  NEXT
  Mat_Sint := ACLONE(Mat_cop)
  Mat_Cop := {]
  RETURN(.T.)


  STATIC FUNCTION Descarrega_Totais(oFil)
  LOCAL i , nreg
  FOR i = 1 TO LEN(Mat_Sint[1])
  IF EMPTY(Mat_Sint[3,i,1]) .AND. EMPTY(Mat_Sint[3,i,2]) .AND. ;
  EMPTY(Mat_Sint[3,i,3])
  // Retire do .obro:buffer os registro que nao tiveram saldo
  ..oFil:Brow[1]:buffer := Deleta_Buffer(..oFil:Brow[1]:buffer,;
  L2BIN(Mat_Sint[1,i])  )
  ELSE
  nreg := RECNO()
  GOTO Mat_Sint[1,i]
  DO WHILE !RLOCK(); ENDDO
  FIELD->VAL1 += Mat_Sint[3,i,1]
  FIELD->VAL2 += Mat_Sint[3,i,2]
  FIELD->VAL3 += Mat_Sint[3,i,3]
  UNLOCK
  GOTO nreg
  ENDIF
  NEXT

  RETURN NIL



  STATIC FUNCTION Verifique_Sdos(tconta,data1,data2,ult_data_bal)
  LOCAL  tsele
  LOCAL  vet := { 0.00 , 0.00 , 0.00 ]
  LOCAL campo1:= "", campo2 :="", v_data1 := {], v_data2 := {]
  LOCAL  num1 := 1 , num2 := 1, campo := ""
  LOCAL  max1 , max2, i
  LOCAL tarq                      //, tbuffer

  tsele := SELECT()
  .Arquivos[_MOVFIN]:Inicia_Arq()
  // Rotina p/ debitos
  SET ORDER TO 2
  SET SOFTSEEK ON
  SEEK tconta + DTOS(ult_data_bal)

  DO WHILE !EOF() .AND. (DATA < data1) .AND. (tconta == DEBITO)
  IF check_conta(CREDITO)
  vet[1] += VALOR
  ENDIF
  SKIP
  ENDDO
  DO WHILE !EOF() .AND. (DATA <= data2)  .AND. (tconta == DEBITO)
  IF check_conta(CREDITO)
  vet[2] += VALOR
  campo1 +=  L2BIN( RECNO() )
  AADD(v_data1,DATA)
  ENDIF
  SKIP
  ENDDO

  SET ORDER TO 3
  SEEK tconta + DTOS(ult_data_bal)
  DO WHILE !EOF() .AND. (DATA < data1) .AND. (tconta == CREDITO)
  IF check_conta(DEBITO)
  vet[1] -= VALOR
  ENDIF
  SKIP
  ENDDO
  DO WHILE !EOF() .AND. (DATA <= data2) .AND. (tconta == CREDITO)
  IF check_conta(DEBITO)
  vet[3] += VALOR
  campo2 +=  L2BIN( RECNO() )

  IF LEN(v_data2) < 4000
  AADD(v_data2,DATA)       // existe um internal error que esta instrucao provoca.Pesquisar (25/03/94)
  // Disp_Msg("Chegou a 4000",20)
  ENDIF
  ENDIF
  SKIP
  ENDDO

  SET SOFTSEEK OFF
  SELE &tsele
  SET ORDER TO 1
  IF !EMPTY(campo1) .AND. !EMPTY(campo2)

  ///// inicio rotina de memo - Balance line entre deb e cre
  max1 := LEN(campo1)/4
  max2 := LEN(campo2)/4
  IF max1 < 4000 .AND. max2 < 4000
  DO WHILE (num1 <= max1) .AND. (num2 <= max2)
  IF v_data2[num2] < v_data1[num1]
  campo += SUBS(campo2,(num2* 4)-3,4)
  num2++
  ELSE
  campo += SUBS(campo1,(num1* 4)-3,4)
  num1++
  ENDIF
  ENDDO
  IF num1 <= max1
  FOR i = num1 TO max1
  campo += SUBS(campo1,(i* 4)-3,4)
  NEXT
  ELSEIF num2 <= max2
  FOR i = num2 TO max2
  campo += SUBS(campo2,(i* 4)-3,4)
  NEXT
  ENDIF
  ENDIF
  //////////// fim da rotina de memo //////
  ELSEIF !EMPTY(campo1)
  campo := campo1
  ELSEIF !EMPTY(campo2)
  campo := campo2
  ENDIF
  IF !EMPTY(campo)
  IF LEN(tbuffer) + LEN(campo) > 65000
  tarq := "ind"+STR(Nind,1)
  MEMOWRIT(tarq,tbuffer)
  tbuffer := ""
  Nind++
  ENDIF
  tarq := "ind"+STR(Nind,1)
  DO WHILE !PLA->(RLOCK()); ENDDO
  PLA->INDICE := tarq + STR(LEN(tbuffer)+1,5) + STR(LEN(campo),5)
  UNLOCK
  tbuffer += campo
  ENDIF
  RETURN( ACLONE(vet) )

  STATIC FUNCTION Anti_Verifique(tconta,data1,data2,ult_data_bal)
  LOCAL  tsele
  LOCAL  vet := { 0.00 , 0.00 , 0.00 ]
  LOCAL campo1:= "", campo2 :="", v_data1 := {], v_data2 := {]
  LOCAL  num1 := 1 , num2 := 1, campo := ""
  LOCAL  max1 , max2, i
  LOCAL tarq                      //, tbuffer

  tsele := SELECT()
  .Arquivos[_MOVFIN]:Inicia_Arq()
  // Rotina p/ debitos
  SET ORDER TO 2
  SET SOFTSEEK ON
  SEEK tconta + DTOS(data1)
  DO WHILE !EOF() .AND. (DATA <= data2)  .AND. (tconta == DEBITO)
  IF check_conta(CREDITO)
  vet[2] += VALOR
  vet[1] -= VALOR
  campo1 +=  L2BIN( RECNO() )
  AADD(v_data1,DATA)
  ENDIF
  SKIP
  ENDDO
  DO WHILE !EOF() .AND. (DATA < ult_data_bal) .AND. (tconta == DEBITO)
  IF check_conta(CREDITO)
  vet[1] -= VALOR
  ENDIF
  SKIP
  ENDDO

  SET ORDER TO 3
  SEEK tconta + DTOS(data1)
  DO WHILE !EOF() .AND. (DATA <= data2) .AND. (tconta == CREDITO)
  IF check_conta(DEBITO)
  vet[3] += VALOR
  vet[1] += VALOR
  campo2 +=  L2BIN( RECNO() )
  AADD(v_data2,DATA)                // existe um internal error que esta instrucao provoca.Pesquisar (25/03/94)
  ENDIF
  SKIP
  ENDDO
  DO WHILE !EOF() .AND. (DATA < ult_data_bal) .AND. (tconta == CREDITO)
  IF check_conta(DEBITO)
  vet[1] += VALOR
  ENDIF
  SKIP
  ENDDO


  SET SOFTSEEK OFF
  SELE &tsele
  SET ORDER TO 1
  IF !EMPTY(campo1) .AND. !EMPTY(campo2)

  ///// inicio rotina de memo - Balance line entre deb e cre
  max1 := LEN(campo1)/4
  max2 := LEN(campo2)/4
  DO WHILE (num1 <= max1) .AND. (num2 <= max2)
  IF v_data2[num2] < v_data1[num1]
  campo += SUBS(campo2,(num2* 4)-3,4)
  num2++
  ELSE
  campo += SUBS(campo1,(num1* 4)-3,4)
  num1++
  ENDIF
  ENDDO
  IF num1 <= max1
  FOR i = num1 TO max1
  campo += SUBS(campo1,(i* 4)-3,4)
  NEXT
  ELSEIF num2 <= max2
  FOR i = num2 TO max2
  campo += SUBS(campo2,(i* 4)-3,4)
  NEXT
  ENDIF
  //////////// fim da rotina de memo //////
  ELSEIF !EMPTY(campo1)
  campo := campo1
  ELSEIF !EMPTY(campo2)
  campo := campo2
  ENDIF

  IF !EMPTY(campo)
  IF LEN(tbuffer) + LEN(campo) > 65000
  tarq := "ind"+STR(Nind,1)
  MEMOWRIT(tarq,tbuffer)
  tbuffer := ""
  Nind++
  ENDIF
  tarq := "ind"+STR(Nind,1)
  DO WHILE !PLA->(RLOCK()); ENDDO
  PLA->INDICE := tarq + STR(LEN(tbuffer)+1,5) + STR(LEN(campo),5)
  UNLOCK
  tbuffer += campo
  ENDIF
  RETURN( ACLONE(vet) )













  FUNCTION check_conta(campodbf)
  LOCAL ret := .F. , tsele, nreg, torder2
  IF EMPTY(campodbf)
  RETURN(.T.)
  ENDIF
  /* Verifica se Registro eh do tipo financeiro */
  IF ASCAN(Fin_Oficial[1],ALLTRIM(campodbf)) # 0
  ret := .T.
  ELSEIF ASCAN(Contas_Fin[1],ALLTRIM(campodbf)) == 0 // nao eh conta financeira
  tsele := SELECT()
  .Arquivos[_PLACON]:Inicia_Arq()
  nreg := RECNO()
  torder2 := INDEXORD()
  SET ORDER TO 2
  SEEK campodbf
  IF !EOF()
  IF SUBS(NUMCONTA,6,3) <> "000"
  ret := .T.
  ENDIF
  ENDIF
  GOTO nreg
  SET ORDER TO torder2
  SELE &tsele
  ENDIF
  RETURN(ret)

  STATIC FUNCTION Deleta_Buffer(buffer,reg)
  LOCAL tcampo := "", i
  FOR i = 1 TO LEN(buffer)/4
  IF SUBS(buffer,(i*4)-3,4) <> reg
  tcampo +=  SUBS(buffer,(i*4)-3,4)
  ENDIF
  NEXT
  RETURN(tcampo)

  *******************************************************************************
  ***********  Criacao do Tbrowse_Especial com Filtro e Campo de Edicao e
  ***********  Totalizacao Automatica.
  *******************************************************************************


  STATIC FUNCTION Cria_Brow(oFil)

  LOCAL  oBro, oTek, i


  oBro := BroNew( , {03,,18,], "B/W,W+/B" )
  /*
  nome
  cab
  pict
  colPos      vetor c/ posicoes das colunas que serao totalizadas
  */
  .oBro:Bro_Nome := {{||Descricao(oFil)],"VAL1","VAL2","VAL3",{||VAL1+VAL2-VAL3] ]
  .oBro:Bro_Pict := { "@!",;
  "@E 9999999,999,999.99", "@E 999999,999,999.99","@E 999999,999,999.99",;
  "@E 9999999,999,999.99"]
  .oBro:Bro_Cab  := {"Descricao  ", "     Sdo Anterior", "          Debito" ,;
  "         Credito",   "         Sdo Atual"]

  .oBro:Cria_Obj()
  .oBro:Alinha_Brow()
  .oBro:Bro_Obj:Freeze := 1
  ***
  ***      Para a Edicao Do Browse Especial
  ***

  // Teclas Especiais e Comuns
  otek := TekNew( ,,,,,)

  .otek:tek_divs :=  {  { K_F4 ,K_F5, K_F6, K_F8 ,K_F7,K_F9    ] ,; //vetor c/ teclas
  { {|| Razao()] ,{|| Raz_Ger(.oFil:var[1,1],.oFil:var[1,2])], {|| Absorcao_Custo(" ")],;
  {|| Atualiz_Pla(oFil)] , {||AProp_Custo(.oFil:var[1,1],.oFil:var[1,2],.oFil:var[2,1])],;
  {||Encerra_balanco(oFil)],;
  ]     ] // vetor com blocos correspondentes aas teclas



  .obro:bro_tek := otek

  .oFil:AddBro(oBro)

  RETURN(NIL)


  STATIC FUNCTION Descricao(oFil)
  LOCAL n, n1
  n := IIF(.oFil:var[3,1] == "5",50,40)
  n1 := IIF(.oFil:var[3,1] == "5",13,4)
  lit := SPACE(n)

  DO CASE
  CASE SUBS(NUMCONTA,6,3) <> "000"
  lit := TRANSFORM(NUMCONTA,"@R X.X.X.XX.XXX") + " " + SUBS(DESCRICAO,1,n - n1)
  CASE SUBS(NUMCONTA,4,2) <> "00"
  lit := IIF(.oFil:var[3,1] == "5",TRANSFORM(SUBS(NUMCONTA,1,5),"@R X.X.X.XX"),SPACE(4));
  + " " + SUBS(DESCRICAO,1,n - n1)
  CASE SUBS(NUMCONTA,3,1) <> "0"
  lit := IIF(.oFil:var[3,1] == "5",TRANSFORM(SUBS(NUMCONTA,1,3),"@R X.X.X"),"   ");
  + " " + SUBS(DESCRICAO,1,n - n1)
  CASE SUBS(NUMCONTA,2,1) <> "0"
  lit := IIF(.oFil:var[3,1] == "5",TRANSFORM(SUBS(NUMCONTA,1,2),"@R X.X")," ");
  + " " + SUBS(DESCRICAO,1,n - n1)
  CASE SUBS(NUMCONTA,1,1) <> "0"
  lit := IIF(.oFil:var[3,1] == "5",TRANSFORM(SUBS(NUMCONTA,1,1),"@R X"),"");
  + SPACE(1) + SUBS(DESCRICAO,1,n - n1)
  ENDCASE

  IF LEN(lit) < n
  lit := lit + SPACE(n - LEN(lit) )
  ELSEIF LEN(lit) > n
  lit := SUBS(lit,1,n)
  ENDIF

  RETURN(lit)

  STATIC FUNCTION Conta_Mne()
  LOCAL tvalor := SPACE(35)
  tvalor := SPACE(5)+NUMCONTA
  IF NUMCONTA <> ALLTRIM(DESC2)
  tvalor += "/ "+SUBS(DESC2,1,20)
  ELSE
  tvalor += SPACE(22)
  ENDIF
  RETURN(tvalor)


  STATIC FUNCTION Atualiz_Pla(oFil)
  LOCAL atual_valor := .oBro:Atual, i, tsele := SELECT()
  IF MONTH(.oFil:var[1,1] - 1) ==  MONTH(.oFil:var[1,1])
  Disp_Msg("Tem que Ser o 1. dia do Mes",20)
  RETURN(NIL)
  ENDIF
  IF MONTH(.oFil:var[1,2] + 1) ==  MONTH(.oFil:var[1,2])
  Disp_Msg("Tem que Ser o ultimo dia do Mes",20)
  RETURN(NIL)
  ENDIF
  IF !EMPTY(.oFil:Var[2,1])
  Disp_Msg("Tem que Ser o Plano Inteiro",20)
  RETURN(NIL)
  ENDIF
  IF !Confirmas(20,40,"Atualiza Plano de Contas?")
  RETURN(NIL)
  ENDIF
  .Arquivos[_PLACON]:Inicia_Arq()
  FOR i = 1 TO LEN(.oBro:Buffer)/4
  .oBro:Leia(i)
  // salva valores ultima atualizacao
  DO WHILE !RLOCK(); ENDDO
  FIELD->ANT_SDO   := SDO
  FIELD->DATA_ANT  := DATA
  FIELD->DATA      := .oFil:var[1,2]
  FIELD->SDO     := VAL1 + VAL2 - VAL3
  UNLOCK
  NEXT
  GOTO TOP
  DO WHILE !EOF()
  IF DATA <> .oFil:var[1,2]
  DO WHILE !RLOCK(); ENDDO
  FIELD->DATA_ANT  := DATA
  FIELD->DATA      := .oFil:var[1,2]
  UNLOCK
  ENDIF
  SKIP
  ENDDO
  SELE &tsele
  .oBro:Atual := atual_valor
  RETURN(NIL)

  ** Rotina do Usuario Criada com a Finalidade Especifica de Abrir este Browse
  STATIC FUNCTION Abert(oFil)
  LOCAL cor, oBro, brilho
  cor := SETCOLOR()
  obro := .oFil:Brow[1]
  SETCOLOR(.oBro:Bro_Cor)
  Cab_Padrao("Balancete "+IF(EMPTY(.oFil:var[1,2]),;
  "em "+ DTOC(.oFil:var[1,1]),;
  "de "+DTOC(.oFil:var[1,1])+" a "+DTOC(.oFil:var[1,2])),oBro )
  Limpe_Padrao(oBro)
  Box_Padrao(.oFil:brow[1])
  SETCOLOR(.oFil:Cor)
  @24,00 SAY SPACE(80)
  @24,00 SAY "F4"+;    // maximo de 50 caracteres
  "->Razao F5->Raz_Ger F6->Absorc F7->APropria F8->Atualiza F9->Encerra_Balanc"

  SETCOLOR(cor)
  RETURN NIL






  /** Informacoes p/ a Impressao de Titulos de um Relatorio **/
  STATIC FUNCTION Func_Titulos(oFil,firma)
  LOCAL i, ln:= 2, vet:={,], oImp, mes := {"JANEIRO","FEVEREIRO","MARCO",;
  "ABRIL","MAIO","JUNHO","JULHO","AGOSTO","SETEMBRO","OUTUBRO","NOVEMBRO","DEZEMBRO"]
  .oFil:var[4,1]++
  vet[1] :=  firma
  vet[1] += space(59-LEN(vet[1]))+"BALANCETE "+IIF(.oFil:var[3,1]=="5","ANALITICO ","SINTETICO ")

  vet[2] := mes[MONTH(.oFil:var[1,2])] + "/" +;
  ALLTRIM(STR(YEAR(.oFil:var[1,2])))
  vet[2] += space(125-LEN(vet[2])-12) + "folha N.:"+STR(.oFil:var[4,1],3)
  oImp := .oFIl:Imp[1]

  IF .oImp:Impressora = "EPSON"
  ?? CHR(27) + "E"  && enfatizado
  //     ?? CHR(27) + "W" + "1" && expandido
  ENDIF
  FOR i = 1 TO LEN(vet) //imprime titulos
  @ ln , .oImp:Marg_Esq  SAY vet[i]
  ln++
  NEXT
  IF .oImp:Impressora = "EPSON"
  ?? CHR(27) + "F" && desativa enfatizado
  //      ?? CHR(27) + "W" + "0" && desativa expandido
  ENDIF
  RETURN(ln)






  FUNCTION Encerra_balanco(oFil)
  LOCAL oBro := .oFil:Brow[1], nreg := RECNO(), nreg2
  LOCAL atual_valor := .oBro:Atual, tvalor, i, tsele := SELECT()
  LOCAL tconta, valor_conta := 0 , tc
  IF !Confirmas(20,40,"Gera Lancamentos p/Zerar Contas de Resultado?")
  RETURN(NIL)
  ENDIF
  FOR i = 1 TO LEN(.oBro:Buffer)/4
  SELE &tsele
  .oBro:Leia(i)
  IF SUBS(NUMCONTA,1,1) == "3"
  IF SUBS(NUMCONTA,6,3) <> "000"
  IF  (VAL1 + VAL2 - VAL3) # 0
  tvalor :=  (VAL1 + VAL2 - VAL3)
  tconta := DESC2
  IF (SUBS(NUMCONTA,1,5) < "31340") .OR. (SUBS(NUMCONTA,1,5) > "31400")
  .Arquivos[_MOVFIN]:Inicia_Arq()
  APPEND BLANK
  //  DO WHILE !RLOCK(); ENDDO
  FIELD->DATA  := .oFil:var[1,2]
  IF tvalor < 0
  tvalor := tvalor * -1
  FIELD->DEBITO := tconta
  FIELD->CREDITO := "23398001"
  ELSE
  FIELD->CREDITO := tconta
  FIELD->DEBITO := "23398001"
  ENDIF
  FIELD->VALOR := tvalor
  FIELD->HIST := "TRANSF ENCERRAMENTO BALANCO"
  FIELD->DOC := "SIST_BAL"
  // UNLOCK
  ELSE
  nreg2 := RECNO()
  tc := NUMCONTA
  SEEK SUBS(tc,1,5)+"090"
  IF EOF()
  tc := "Falta Informar Conta"
  ELSE
  tc := DESC2
  ENDIF
  GOTO nreg2
  IF SUBS(NUMCONTA,6,3) <> "090"
  .Arquivos[_MOVFIN]:Inicia_Arq()
  APPEND BLANK
  //  DO WHILE !RLOCK(); ENDDO
  FIELD->DATA  := .oFil:var[1,2]
  IF tvalor < 0
  tvalor := tvalor * -1
  FIELD->DEBITO := tconta
  FIELD->CREDITO := SUBS(tc,1,5)+"090"
  ELSE
  FIELD->CREDITO := tconta
  FIELD->DEBITO  := SUBS(tc,1,5)+"090"
  ENDIF
  FIELD->VALOR := tvalor
  FIELD->HIST := "TRANSF ENCERRAMENTO BALANCO"
  FIELD->DOC := "SIST_BAL"
  //UNLOCK
  ENDIF
  ENDIF
  ENDIF
  ENDIF
  ENDIF

  NEXT

  SELE &tsele
  .oBro:Atual := atual_valor
  GOTO nreg
  RETURN(NIL)



}
