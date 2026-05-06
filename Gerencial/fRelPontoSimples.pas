unit fRelPontoSimples;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.ComCtrls, Vcl.StdCtrls,
  Vcl.ExtCtrls, Vcl.Buttons, Vcl.Grids, Vcl.DBGrids,
  Data.DB, Data.Win.ADODB, funcoes_trab_Cliente,
  funcoes_uti, funcoes_server, json, System.DateUtils, funcoes_ponto_Thread,
  fservidor_Ponto_Thread,
  ntableado, eventos_setget_text, funcoes_excel, funcoes_conversao, ExcelXp,
  DBXJSON;

type
  TfrmRelPontoSimples = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    PageControl1: TPageControl;
    tsAtividade: TTabSheet;
    tsTrabalhadores: TTabSheet;
    Panel3: TPanel;
    DBGAtividade: TDBGrid;
    sbTotal: TStatusBar;
    btnAborte: TButton;
    MemoLog: TMemo;
    sbExcel: TSpeedButton;
    rgDemitidos: TRadioGroup;
    sbAtividade: TSpeedButton;
    dtData2: TDateTimePicker;
    dtData1: TDateTimePicker;
    dsDados: TDataSource;
    SaveDialog1: TSaveDialog;
    Panel4: TPanel;
    DBGTrabalhadores: TDBGrid;
    sbTotalTRab: TStatusBar;
    dsDetalhe: TDataSource;
    procedure FormCreate(Sender: TObject);
    procedure sbAtividadeClick(Sender: TObject);
    procedure sbExcelClick(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure tsTrabalhadoresEnter(Sender: TObject);
    procedure PageControl1Change(Sender: TObject);
  private
    { Private declarations }
    adosalgeral, adocltcad: TADODataSet;
    ofolha: TAtualizaFolha_Cliente;
    oFiltro, oDetalhe: TAdoFiltroEspecial;
    ExcelApplication1: TExcelApplication;
    titulo: string;
    Volte: Boolean;
    IsProcessing, DoAbort: Boolean;
    procedure filtrodetalhe(DataSet: TDataSet);

  public
    { Public declarations }
  end;

  TobjMeses = Class(TObject)
    primeirodia, ultimodia: Tdate;
    anomes: string;
  End;

  TobjSalario = Class(TObject)
    salbase, diareal: double;
  End;

  TUpdateBar = reference to function(etapa: string): Boolean;

  TProgressBarCallback = class(TDBXCallback)
  private
    UpdateMethod: TUpdateBar;
  public
    constructor Create(LUpdateMethod: TUpdateBar);
    function Execute(const Args: TJSONValue): TJSONValue; override;
  end;

var
  frmRelPontoSimples: TfrmRelPontoSimples;

implementation

{$R *.dfm}

uses U_dmAdoFinan;

procedure TfrmRelPontoSimples.filtrodetalhe(DataSet: TDataSet);
var
  i: integer;
begin
  with oDetalhe do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  end;

  if (DataSet <> nil) then
  begin
    oDetalhe.oTable.Filter := 'ID_OUTRO = ' +
      Inttostr(DataSet.FieldbyName('ID').AsInteger);
    oDetalhe.oTable.Filtered := true;

    oDetalhe.oTable.DisableControls;
    with oDetalhe.oTable do
    begin
      first;
      while not eof do
      begin
        Funcaosoma(oDetalhe.Campos, oDetalhe.oTable, false);
        next;
      end;
      first;
    end;
    oDetalhe.oTable.EnableControls;

  end
  else
  begin
    oDetalhe.oTable.Filter := 'ID_OUTRO = ' + Inttostr(0);
    oDetalhe.oTable.Filtered := true;
  end;
  oDetalhe.ColocaTotal;
end;

procedure TfrmRelPontoSimples.FormCreate(Sender: TObject);
begin
  MemoLog.Visible := false;
  btnAborte.Visible := false;
  dtData1.Date := PrimeiroDiames(Date);
  dtData2.Date := Ultimodiames(Date);
  sbExcel.Enabled := false;
  ExcelApplication1 := TExcelApplication.Create(self);
  pageControl1.TabIndex := 0;
end;

procedure TfrmRelPontoSimples.FormDestroy(Sender: TObject);
begin
  ExcelApplication1.Destroy;

end;

procedure TfrmRelPontoSimples.PageControl1Change(Sender: TObject);
begin
if (sender as TPageControl).TabIndex = 1 then
   filtroDetalhe(oFiltro.oTable);
end;

procedure TfrmRelPontoSimples.sbAtividadeClick(Sender: TObject);
var
  adoFolhaCalc: TADODataSet;
  ttrab, anomes: string;
  oPesqP: TPesquisaPonto;

  oPesqPServer: TPesquisaPonto_Server;
  adoOrganizado: TADODataSet;
  adoGeral: TADODataSet;
  campo: TField;
  velhocursor: TCursor;
  UpdateProc: TUpdateBar;
begin

  UpdateProc := function(a: string): Boolean
    begin
      // BytesSent := BytesSent + a;
      // ProgressBar1.Position := (Trunc(100*(BytesSent/ImageStream.Size)));
      if a <> 'null' then
        MemoLog.Lines.Add(a);
      Application.ProcessMessages;
      Result := DoAbort;
    end;

  velhocursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  btnAborte.Enabled := true;
  sbTotal.Visible := false;
  sbExcel.Enabled := false;
  dsDados.DataSet := nil;
  DBGAtividade.Visible := false;
  titulo := 'Relatório Custo Mão de Obra por Atividade';
  (Sender as TSpeedButton).Enabled := false;

  IsProcessing := true;
  DoAbort := false;
  MemoLog.Lines.Clear;

  { if rgThread.ItemIndex = 1 then
    begin
    oPesqP := TPesquisaPonto.Create(nil);
    if rgDemitidos.ItemIndex = 1 then
    oPesqP.IncluiDemitidos := True;

    adoFolhaCalc := oPesqP.SalariosAtividade(dtData1.Date, dtData2.Date);
    adoOrganizado := oPesqP.OrganizeAtividade(adoFolhaCalc);
    end
    else
    if rgThread.ItemIndex = 0 then

    begin
    oPesqPServer := TPesquisaPonto_Server.Create(self);
    if rgDemitidos.ItemIndex = 1 then
    oPesqPServer.IncluiDemitidos := True;
    oPesqPServer.diretorio := dmadofinan.UD_MAPCLIENTE+'\DADOS';
    oPesqPServer.FArgs := TProgressBarCallback.Create(UpdateProc);
    oPesqPServer.FHoraInicio := Now;
    oPesqPServer.ChameTodosProcedimentos(dtData1.Date, dtData2.Date);
    adoOrganizado := oPesqPServer.AdoOrganizado;
    if oPesqPServer.DoAbort then
    begin
    adoOrganizado := nil;
    end;
    end
    else
    begin }
  { adoOrganizado := PegAtividadeCLTPONTO(dtData1.Date, dtData2.Date,dmadofinan.PATH_TRABALHO,
    (rgDemitidos.ItemIndex = 1),false); // false (nao Organiza) // true organiza no "service"
    adoOrganizado :=  TPesquisaPonto_Server.OrganizeAtividade(adoOrganizado); }

  { adoOrganizado := PegAtividadeCLTPONTO(TProgressBarCallback.Create(UpdateProc),
    dtData1.Date, dtData2.Date, dmadofinan.PATH_TRABALHO,
    (rgDemitidos.ItemIndex = 1), true);
  }

  adoGeral := PegAtividadeCLTPONTO(TProgressBarCallback.Create(UpdateProc),
    dtData1.Date, dtData2.Date, dmadofinan.PATH_TRABALHO,
    (rgDemitidos.ItemIndex = 1), false);
  // false (nao Organiza) // true organiza no "service"

  oPesqPServer := TPesquisaPonto_Server.Create(self);

  adoOrganizado := oPesqPServer.OrganizeAtividade(adoGeral);


  // false (nao Organiza) // true organiza no "service"

  if adoOrganizado <> nil then
  begin
    oFiltro := TAdoFiltroEspecial.Create(nil);
    oFiltro.oTable := adoOrganizado;
    dsDados.DataSet := oFiltro.oTable;
    oFiltro.DbGrid := DBGAtividade;
    oFiltro.DbGrid.DataSource := dsDados;
    oFiltro.sbTotal := sbTotal;
    with oFiltro do
    begin
      campo := oTable.FindField('NUM_MOD');
      if campo <> nil then
      begin

        campo.OnGetText := TGetSet.ModeloDescGetText;

      end;

      campo := oTable.FindField('CODSER');
      if campo <> nil then
      begin

        campo.OnGetText := TGetSet.ServicoDescGetText;
      end;

      Campos.AddValores('SETOR', 'Setor', 5, false, 0);
      Campos.AddValores('GLEBA', 'Gleba', 5, false, 0);
      Campos.AddValores('QUADRA', 'Qua', 5, false, 0);

      Campos.AddValores('NUM_MOD', 'Modelo Apropriado', 20, false, 0);

      Campos.AddValores('CODSER', 'Atividade', 35, false, 0);
      Campos.AddValores('INICIO', 'Inicio', 10, false, 0);
      Campos.AddValores('FIM', 'Fim', 10, false, 0);

      Campos.AddValores('EFETIVAS', 'Efetivas', 12, true, 0);
      Campos.AddValores('SALBRUTO', 'Sal.Bruto', 13, true, 0);

    end;
    oFiltro.ConfigureDBGrid;

    oDetalhe := TAdoFiltroEspecial.Create(self);

    oDetalhe.oTable := adoGeral;
    dsDetalhe.DataSet := oDetalhe.oTable;
    oDetalhe.DbGrid := DBGTrabalhadores;
    oDetalhe.DbGrid.DataSource := dsDetalhe;
    oDetalhe.sbTotal := sbTotalTRab;
    with oDetalhe do
    begin
      campo := oTable.FindField('TRAB');
      if campo <> nil then
      begin

        campo.OnGetText := TGetSet.CODCAD_NOMECADGetText;

      end;

      { campo := oTable.FindField('CODSER');
        if campo <> nil then
        begin

        campo.OnGetText := TGetSet.ServicoDescGetText;
        end;

        { Campos.AddValores('SETOR', 'Setor', 5, false, 0);
        Campos.AddValores('GLEBA', 'Gleba', 5, false, 0);
        Campos.AddValores('QUADRA', 'Qua', 5, false, 0);

        Campos.AddValores('NUM_MOD', 'NUM_MOD', 20, false, 0);

        Campos.AddValores('CODSER', 'CodSer', 25, false, 0); }
      Campos.AddValores('TRAB', 'Trabalhador', 45, false, 0);

      Campos.AddValores('INICIO', 'Inicio', 10, false, 0);
      Campos.AddValores('FIM', 'Fim', 10, false, 0);
      Campos.AddValores('OK', 'Ok', 2, false, 0);
      Campos.AddValores('EFETIVAS', 'Efetivas', 8, true, 0);
      Campos.AddValores('SALARIO', 'Salario', 11, true, 0);
      Campos.AddValores('HORASEXTRA', 'Horas', 11, true, 0);
      Campos.AddValores('VDIAS_ADC', 'Gratif', 11, true, 0);
    end;
    oDetalhe.ConfigureDBGrid;
    oDetalhe.oTable.DisableControls;

    oFiltro.oTable.DisableControls;
    with oFiltro.oTable do
    begin
      first;
      while not eof do
      begin
        Funcaosoma(oFiltro.Campos, oFiltro.oTable, false);
        next;
      end;
      first;
    end;
 //   oFiltro.oTable.AfterScroll := filtrodetalhe;

    oFiltro.oTable.Sort := 'SETOR,GLEBA,QUADRA,NUM_MOD,CODSER,INICIO';
    ofiltro.oTable.First;

    oFiltro.oTable.EnableControls;
    oDetalhe.oTable.EnableControls;
    DBGAtividade.Visible := true;
    sbTotal.Visible := true;
    oFiltro.ColocaTotal;

    sbExcel.Enabled := true;
  end
  else
    ShowMessage('Abortado');

  (Sender as TSpeedButton).Enabled := true;
  Screen.Cursor := velhocursor;
end;

procedure TfrmRelPontoSimples.sbExcelClick(Sender: TObject);
var
  ListaTotal: TStrings;
  ogenerico: TExcel_Generico;
  velhocursor: TCursor;
  periodo: string;
begin
  velhocursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  try
    //
    if oFiltro.oTable.RecordCount < 1 then
      exit;
    ogenerico := TExcel_Generico.Create;
    ogenerico.fatorfonte := 7 / 8;

    try
      FecheExcel;
    except

    end;
    periodo := DataExtendida(dtData1.Date) + '  a  ' +
      DataExtendida(dtData2.Date);

    ogenerico.SuperGenericoExportaExcel(titulo, periodo, oFiltro.oTable,
      oFiltro.DbGrid, SaveDialog1, ExcelApplication1, nil);

  finally
    Screen.Cursor := velhocursor;
  end;

end;

procedure TfrmRelPontoSimples.tsTrabalhadoresEnter(Sender: TObject);
begin

end;

{ TProgressBarCallback }

constructor TProgressBarCallback.Create(LUpdateMethod: TUpdateBar);
begin
  UpdateMethod := LUpdateMethod;
end;

function TProgressBarCallback.Execute(const Args: TJSONValue): TJSONValue;
var
  DoAbort: Boolean;
begin
  DoAbort := UpdateMethod(Args.ToString);
  // Result := TJSONString.Create('Sent '+ Args.Value + ' bytes');
  Result := TJSONObject.Create;
  if DoAbort then
    TJSONObject(Result).AddPair(TJSONPair.Create('Abort', TJSONTrue.Create))
  else
    TJSONObject(Result).AddPair(TJSONPair.Create('Abort', TJSONFalse.Create));
end;

end.
