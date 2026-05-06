unit fRelatorioContabilInsumos;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs
  , metodoexposto,
  ADODB, DBXJSON, funcoes_server, System.JSON,funcoes_classApi, Data.DB,
  Vcl.Grids, Vcl.DBGrids, Vcl.ComCtrls, Vcl.StdCtrls, Vcl.Buttons, Vcl.ExtCtrls
  ,ntableado,  funcoes_excel, ExcelXP, funcoes_uti, funcoes_conversao;

type
  TFrmRelatorioContabilInsumos = class(TForm)
    Panel1: TPanel;
    sbBotaoOk: TSpeedButton;
    Label1: TLabel;
    sbExcel: TSpeedButton;
    dtData1: TDateTimePicker;
    PageControl1: TPageControl;
    TabSheet1: TTabSheet;
    dbGridMestre: TDBGrid;
    TabSheet2: TTabSheet;
    DBGDetalhe: TDBGrid;
    dsMestre: TDataSource;
    sbTotal: TStatusBar;
    SaveDialog1: TSaveDialog;
    procedure sbBotaoOkClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure sbExcelClick(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
  private
     AdoMestre :TAdoDataset;
     oFiltro: TAdoFiltroEspecial;
     ExcelApplication1: TExcelApplication;
      procedure Montegrids();
    { Private declarations }
  public
    { Public declarations }
  end;


var
  FrmRelatorioContabilInsumos: TFrmRelatorioContabilInsumos;

implementation
uses u_dmadofinan;
{$R *.dfm}

procedure TFrmRelatorioContabilInsumos.sbBotaoOkClick(Sender: TObject);
var
  velhoCursor: TCursor;
   classserver: TServerMethods1Client;
  arrayjson, arraymensagens: TJSONArray;
  obool, cod: string;
  i: integer;
begin
  // local
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  try

  if not (dmadoFinan.UD_APIMODO) then
  begin
       ShowMessage('Só Acessivel comm API');
       Screen.Cursor := velhoCursor;
       exit;
  end;
    //

    //Alterado para StoreProedure 271 MARÇO 2024
    {
    [dbo].[InsumosAtualize_Novo]
	-- Add the parameters for the stored procedure here
    @DATAATUAL date =  GetDate,
	@cod nchar(4) = '',
	@alteraMOVEST int = 1 }

   sbExcel.Enabled := false;

    arrayjson := TJSONArray.Create;
    cod := '    '; // mesmo zerado tem que ter o mesmo tamanho esperado pelo param nchar(4)
    arrayjson.Add('DATAATUAL=' + formatdatetime('yyyy-mm-dd', dtdata1.date));
    //arrayjson.Add('fim=' + formatdatetime('yyyy-mm-dd', tdata2));
    arrayjson.Add('cod='+cod);
    //arrayjson.Add('AlteraMovest=' + InttoStr(1));

    arrayjson.Add('sp_numero=272');   // antes era a sp 217
                                //InsumosRelatorioInventario

    try

    AdoMestre := TAdoDataSet.Create(self);
    AdoMestre := Devolve_SP_SIMPLES(arrayjson, AdoMestre);

     AdoMestre.First;

  if (oFiltro <> nil) then
    oFiltro.Destroy;

  oFiltro := TAdoFiltroEspecial.Create(self);
  with oFiltro do
  begin
    otable := AdoMestre;
    dsMestre.DataSet := otable;
  end;

  Montegrids();
  oFiltro.DbGrid := dbGridMestre;
  oFiltro.sbTotal := sbTotal;

  oFiltro.DbGrid.DataSource := dsMestre;
  dbGridMestre.DataSource := dsMestre;

  oFiltro.ConfigureDBGrid;
   // Somar os campos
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
    oFiltro.oTable.EnableControls;




  oFiltro.ColocaTotal;
  dbGridMestre.Visible := true;

  TBCDField(AdoMestre.FieldByName('CustoMedio')).EditFormat := '#,###,##0.000';
  TBCDField(AdoMestre.FieldByName('VOLUME')).DisplayFormat := '#,###,##0.000';
  TBCDField(AdoMestre.FieldByName('VALORR$')).EditFormat := '#,###,##0.000';
  TBCDField(AdoMestre.FieldByName('Volume_COmpra')).DisplayFormat := '#,###,##0.000';
  TBCDField(AdoMestre.FieldByName('ENTRADAS')).EditFormat := '#,###,##0.000';
  TBCDField(AdoMestre.FieldByName('SAIDAS')).EditFormat := '#,###,##0.000';



    except
          raise;
    end;
    sbExcel.Enabled := true;


 {
   StoreProcedure 272 --
  [dbo].[InsumosAtualize_Novo]
	-- Add the parameters for the stored procedure here
    @DATAATUAL date =  GetDate,
	@cod nchar(4) = '',
	@alteraMOVEST int = 1
  }

except
  ShowMessage('Erro Atualização');
  Screen.Cursor := velhoCursor;

end;

Screen.Cursor := velhoCursor;



end;

procedure TFrmRelatorioContabilInsumos.sbExcelClick(Sender: TObject);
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
    periodo := DataExtendida(dtData1.Date);
      {/*+ '  a  ' +
      DataExtendida(dtData2.Date);
       }
    ogenerico.SuperGenericoExportaExcel('Relatório Insumos Contabil', periodo, oFiltro.oTable,
      oFiltro.DbGrid, SaveDialog1, ExcelApplication1, nil);

  finally
    Screen.Cursor := velhocursor;
  end;

end;

procedure TFrmRelatorioContabilInsumos.FormCreate(Sender: TObject);
begin
  dtdata1.Date := Now;
  sbExcel.Enabled := false;
  ExcelApplication1 := TExcelApplication.Create(self);
end;

procedure TFrmRelatorioContabilInsumos.FormDestroy(Sender: TObject);
begin
ExcelApplication1.Destroy();
end;

procedure TFrmRelatorioContabilInsumos.Montegrids();
begin
  with oFiltro do
  begin
    Campos.Clear;

    Campos.AddValores('COD', 'Codigo', 8, false, 0);
    Campos.AddValores('DESCRIcaO', 'Descrição', 40, false, 0);
    Campos.AddValores('UN', 'Unid', 4, false, 0);
    Campos.AddValores('CustoMedio', 'Custo Medio', 12, false, 0);
    Campos.AddValores('VOLUME', 'Volume', 12, false, 0);
    Campos.AddValores('VALORR$', 'Valor(R$)', 12, true, 0);
    Campos.AddValores('ULtCOmpra', 'Ult.Compra', 12, false, 0);
    Campos.AddValores('Volume_COmpra', 'Volume Compra', 12, false, 0);
    Campos.AddValores('ULtSaida', 'Ult.Saida', 12, false, 0);
    Campos.AddValores('Entradas', 'Entradas', 12, false, 0);
    Campos.AddValores('Saidas', 'Saidas', 12, false, 0);
  end;

end;





end.
