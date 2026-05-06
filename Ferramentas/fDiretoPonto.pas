unit fDiretoPonto;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.Grids, Vcl.DBGrids, Vcl.ExtCtrls,
  Data.DB, Data.Win.ADODB, funcoes_trab_Cliente, Vcl.Buttons, Vcl.ComCtrls,
  funcoes_uti, funcoes_server, json, System.DateUtils, funcoes_ponto_Thread,
  fservidor_Ponto_Thread,
  ntableado, eventos_setget_text, Vcl.StdCtrls,funcoes_excel,funcoes_conversao,ExcelXp,
  DBXJSON;

type
  TFrmDiretoPonto = class(TForm)
    ADODataSet1: TADODataSet;
    dsDados: TDataSource;
    Panel1: TPanel;
    DBGrid1: TDBGrid;
    sbTotal: TStatusBar;
    Panel2: TPanel;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    sbAtividade: TSpeedButton;
    SpeedButton1: TSpeedButton;
    rgDemitidos: TRadioGroup;
    sbConsulte: TSpeedButton;
    sbExcel: TSpeedButton;
    SaveDialog1: TSaveDialog;
    rgThread: TRadioGroup;
    MemoLog: TMemo;
    btnAborte: TButton;

    // procedure sbConsulteClick(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure sbConsulteClick(Sender: TObject);
    procedure sbAtividadeClick(Sender: TObject);
    procedure sbExcelClick(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure btnAborteClick(Sender: TObject);

  private
    adosalgeral, adocltcad: TADODataSet;
    ofolha: TAtualizaFolha_Cliente;
      oFiltro: TAdoFiltroEspecial;
    ExcelApplication1: TExcelApplication;
    titulo:string;
    Volte:Boolean;
      IsProcessing, DoAbort: Boolean;
    { Private declarations }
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
  FrmDiretoPonto: TFrmDiretoPonto;



// procedure TFormMain.ButtonGetFilesClick(Sender: TObject);
// end;

implementation

uses u_dmadofinan;

{$R *.dfm}



{

  procedure LocalVclCall(LocalProc: TLocalVclProc; Param: INT_PTR = 0);
  function LocalAsyncVclCall(LocalProc: TLocalVclProc; Param: INT_PTR = 0): IAsyncCall;
  Example
  procedure TForm1.MainProc;




}

constructor TProgressBarCallback.Create(LUpdateMethod: TUpdateBar);
begin
  UpdateMethod := LUpdateMethod;
end;

function TProgressBarCallback.Execute(const Args: TJSONValue): TJSONValue;
var
  DoAbort: Boolean;
begin
  DoAbort := UpdateMethod(Args.ToString);
//  Result := TJSONString.Create('Sent '+ Args.Value + ' bytes');
  Result := TJSONObject.Create;
  if DoAbort then
    TJSONObject(Result).AddPair(TJSONPair.Create('Abort', TJSONTrue.Create))
  else
    TJSONObject(Result).AddPair(TJSONPair.Create('Abort', TJSONFalse.Create));
end;




procedure TFrmDiretoPonto.btnAborteClick(Sender: TObject);
begin
  if IsProcessing then
  begin
    DoAbort := True;
    //Label1.Caption := 'Aborting...';
    Application.ProcessMessages;
    (sender as TButton).Enabled := false;
  end;
  sbAtividade.Enabled := True;

end;

procedure TFrmDiretoPonto.FormCreate(Sender: TObject);
begin
  dtData1.Date := PrimeiroDiames(Date);
  dtData2.Date := Ultimodiames(Date);
  sbExcel.Enabled := false;
   ExcelApplication1:= TExcelApplication.Create(self);
end;

procedure TFrmDiretoPonto.FormDestroy(Sender: TObject);
begin
ExcelApplication1.Destroy;
end;


procedure TFrmDiretoPonto.sbAtividadeClick(Sender: TObject);

var
  adoFolhaCalc: TADODataSet;
  ttrab, anomes: string;
  oPesqP: TPesquisaPonto;

  oPesqPServer : TPesquisaPonto_Server;
  adoOrganizado: TADODataSet;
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

//  velhocursor := Screen.Cursor;
 // Screen.Cursor := crHourGlass;
  btnAborte.Enabled := true;
  sbTotal.Visible := False;
  sbExcel.Enabled := false;
  dsDados.DataSet := nil;
  DBGrid1.Visible := False;
  titulo:= 'Relatório Custo Mão de Obra por Atividade';
  (Sender as TSpeedButton).Enabled := false;

  IsProcessing := True;
  DoAbort := false;
  MemoLog.Lines.Clear;

 if rgThread.ItemIndex = 1 then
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
 begin
  { adoOrganizado := PegAtividadeCLTPONTO(dtData1.Date, dtData2.Date,dmadofinan.PATH_TRABALHO,
      (rgDemitidos.ItemIndex = 1),false); // false (nao Organiza) // true organiza no "service"
   adoOrganizado :=  TPesquisaPonto_Server.OrganizeAtividade(adoOrganizado);}


   adoOrganizado := PegAtividadeCLTPONTO(TProgressBarCallback.Create(UpdateProc),dtData1.Date, dtData2.Date,dmadofinan.PATH_TRABALHO,
      (rgDemitidos.ItemIndex = 1),true); // false (nao Organiza) // true organiza no "service"

 end;
 // self.WindowState := TwindowState.wsNormal;
 // self.Show;
 if adoorganizado <> nil then
 begin
  oFiltro := TAdoFiltroEspecial.Create(nil);
  oFiltro.oTable := adoOrganizado;
  dsDados.DataSet := oFiltro.oTable;
  oFiltro.DbGrid := DBGrid1;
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

    Campos.AddValores('SETOR', 'Setor', 5, False, 0);
    Campos.AddValores('GLEBA', 'Gleba', 5, False, 0);
    Campos.AddValores('QUADRA', 'Qua', 5, False, 0);

    Campos.AddValores('NUM_MOD', 'NUM_MOD',20, False, 0);

    Campos.AddValores('CODSER', 'CodSer', 25, False, 0);
    Campos.AddValores('INICIO', 'Inicio', 10, False, 0);
    Campos.AddValores('FIM', 'Fim', 10, False, 0);
  //  Campos.AddValores('OK', 'Ok',3 , False, 0);

    Campos.AddValores('EFETIVAS', 'Efetivas', 8, True, 0);
    Campos.AddValores('SALBRUTO', 'Sal.Bruto', 11, True, 0);
 //   Campos.AddValores('QUANT', 'Quant', 10, false, 0);


{    Campos.AddValores('SALARIO', 'Salario', 12, True, 0);
    Campos.AddValores('HORASEXTRA', 'H.EXTRAS', 12, True, 0);
    Campos.AddValores('VDIAS_ADC', 'Adic_Grat', 10, True, 0);}

    // Campos.AddValores('NOTURNO', 'N', 2, false, 0);
  end;
  oFiltro.ConfigureDBGrid;
  oFiltro.oTable.DisableControls;
  with oFiltro.oTable do
  begin
    first;
    while not eof do
    begin
     { if (FieldbyName('INICIO').AsDateTime > FieldbyName('FIM').AsDateTime) then
      begin
         ShowMessage('inicio > fim Quadra'+FieldbyName('QUADRA').asString)
      end;
      }


      Funcaosoma(oFiltro.Campos, oFiltro.oTable, False);
      next;
    end;
    first;
  end;
  oFiltro.oTable.Sort := 'SETOR,GLEBA,QUADRA,NUM_MOD,CODSER,INICIO';
  oFiltro.oTable.EnableControls;
  DBGrid1.Visible := True;
  sbTotal.Visible := True;
  oFiltro.ColocaTotal;
  //Screen.Cursor := velhocursor;
   sbExcel.Enabled := true;
 end
 else
    ShowMessage('Abortado');

  (Sender as TSpeedButton).Enabled := true;

end;

procedure TFrmDiretoPonto.sbConsulteClick(Sender: TObject);
var
  adoFolhaCalc: TADODataSet;
  ttrab, anomes: string;
  oPesqP: TPesquisaPonto;
  oFiltro: TAdoFiltroEspecial;
  velhocursor: TCursor;
begin
  velhocursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
     sbExcel.Enabled := false;
  dsDados.DataSet := nil;
  DBGrid1.Visible := False;
  sbTotal.Visible := False;
  titulo:= 'Relatório Remuneração Trabalhadores';

  oPesqP := TPesquisaPonto.Create(nil);
  adoFolhaCalc := oPesqP.SalariosAtividade(dtData1.Date, dtData2.Date);
  oFiltro := TAdoFiltroEspecial.Create(nil);
  oFiltro.oTable := adoFolhaCalc;
  dsDados.DataSet := oFiltro.oTable;
  oFiltro.DbGrid := DBGrid1;
  oFiltro.DbGrid.DataSource := dsDados;
  oFiltro.sbTotal := sbTotal;
  with oFiltro do
  begin
    Campos.AddValores('TRAB', 'Codigo', 6, False, 0);
    Campos.AddValores('NOME', 'Nome', 40, False, 0);
    Campos.AddValores('CODSER', 'CodSer', 20, False, 0);
    Campos.AddValores('DIAS', 'Dias', 12, True, 0);
    Campos.AddValores('SALARIO', 'Salario', 12, True, 0);
    Campos.AddValores('HORASEXTRA', 'H.EXTRAS', 12, True, 0);
    Campos.AddValores('VDIAS_ADC', 'Adic_Grat', 10, True, 0);
    Campos.AddValores('INICIO', 'Inicio', 10, False, 0);
    Campos.AddValores('FIM', 'Fim', 10, False, 0);

    // Campos.AddValores('NOTURNO', 'N', 2, false, 0);
  end;
  oFiltro.ConfigureDBGrid;
  oFiltro.oTable.DisableControls;
  with oFiltro.oTable do
  begin
    first;
    while not eof do
    begin
      Funcaosoma(oFiltro.Campos, oFiltro.oTable, False);
      next;
    end;
    first;
  end;
  oFiltro.oTable.EnableControls;
  DBGrid1.Visible := True;
  sbTotal.Visible := True;
  oFiltro.ColocaTotal;
  Screen.Cursor := velhocursor;
     sbExcel.Enabled := true;

end;

procedure TFrmDiretoPonto.sbExcelClick(Sender: TObject);
var
  ListaTotal: TStrings;
  ogenerico: TExcel_Generico;
  velhoCursor: TCursor;
  periodo : string;
begin
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
try
  //
  if oFiltro.oTable.RecordCount < 1 then
    exit;
  ogenerico := TExcel_Generico.Create;
  ogenerico.fatorfonte := 7/8;

  try
    FecheExcel;
  except

  end;
  periodo := DataExtendida(dtData1.Date) + '  a  ' +
    DataExtendida(dtData2.Date);

  ogenerico.SuperGenericoExportaExcel(titulo, periodo, oFiltro.oTable,
    oFiltro.DbGrid, SaveDialog1, ExcelApplication1, nil);

finally
  Screen.Cursor := velhoCursor;
end;


end;

procedure TFrmDiretoPonto.SpeedButton1Click(Sender: TObject);

var
  adoFolhaCalc: TADODataSet;
  ttrab, anomes: string;
  oPesqP: TPesquisaPonto;
//  oFiltro: TAdoFiltroEspecial;

  velhocursor: TCursor;
begin
  velhocursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  sbExcel.Enabled := false;
  dsDados.DataSet := nil;
  DBGrid1.Visible := False;

  oPesqP := TPesquisaPonto.Create(nil);
  if rgDemitidos.ItemIndex = 1 then
    oPesqP.IncluiDemitidos := True;

  adoFolhaCalc := oPesqP.SalariosTrab(dtData1.Date, dtData2.Date);
  oFiltro := TAdoFiltroEspecial.Create(nil);
  oFiltro.oTable := adoFolhaCalc;
  dsDados.DataSet := oFiltro.oTable;
  oFiltro.DbGrid := DBGrid1;
  oFiltro.DbGrid.DataSource := dsDados;
  oFiltro.sbTotal := sbTotal;
  with oFiltro do
  begin
    Campos.AddValores('TRAB', 'Codigo', 6, False, 0);
    Campos.AddValores('NOME', 'Nome', 40, False, 0);
    Campos.AddValores('DIAS', 'Dias', 12, True, 0);
    Campos.AddValores('SALARIO', 'Salario', 12, True, 0);
    Campos.AddValores('HORASEXTRA', 'H.EXTRAS', 12, True, 0);
    Campos.AddValores('VDIAS_ADC', 'Adic_Grat', 10, True, 0);
    // Campos.AddValores('DIAS_ADC', 'Dias_Grat', 10, false, 0);
    // Campos.AddValores('HORASFE', 'H.FEriado', 10, false, 0);
    // Campos.AddValores('HORAS50', 'H.50', 10, false, 0);
    Campos.AddValores('NOTURNO', 'N', 2, False, 0);
  end;
  oFiltro.ConfigureDBGrid;
  oFiltro.oTable.DisableControls;
  with oFiltro.oTable do
  begin
    first;
    while not eof do
    begin
      Funcaosoma(oFiltro.Campos, oFiltro.oTable, False);
      next;
    end;
    first;
  end;
  oFiltro.oTable.EnableControls;
  DBGrid1.Visible := True;
  oFiltro.ColocaTotal;
   Screen.Cursor := velhocursor;
   sbExcel.Enabled := true;
end;

end.
