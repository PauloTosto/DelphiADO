unit fFrmCacauCortes;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.Grids, Vcl.DBGrids, Vcl.ExtCtrls,nTableado,
  Vcl.Buttons, Data.DB, Vcl.StdCtrls,ExcelXp,funcoes_excel;

type
  TFrmCortesCacau = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    Panel3: TPanel;
    DBGMestre: TDBGrid;
    DBGDetalhe: TDBGrid;
    dsMestre: TDataSource;
    dsDetalhe: TDataSource;
    SaveDialog1: TSaveDialog;
    Panel4: TPanel;
    DBGDetalhe2: TDBGrid;
    dsDetalhe2: TDataSource;
    pnCabecalho: TPanel;
    Label1: TLabel;
    EdSetor: TEdit;
    Label2: TLabel;
    EdQuadra: TEdit;
    rgCaixas: TRadioGroup;
    spConsulta: TSpeedButton;
    SpeedButton1: TSpeedButton;
    procedure spConsultaClick(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure rgCaixasClick(Sender: TObject);
  private
    { Private declarations }
    tfiltrocaixa : string;
    tfiltrocampos : string;
    ExcelApplication1: TExcelApplication;
  public
    { Public declarations }
    oMestre,oDetalhe,oDetalhe2 : TAdoFiltroEspecial;
    procedure FiltroMestreDetalhe(DataSet: TDataSet);


  end;

var
  FrmCortesCacau: TFrmCortesCacau;

implementation

{$R *.dfm}

procedure TFrmCortesCacau.FormCreate(Sender: TObject);
begin
  ExcelApplication1 := TExcelApplication.Create(self);
  tfiltrocaixa := '';
end;

procedure TFrmCortesCacau.FormDestroy(Sender: TObject);
begin
  ExcelApplication1.Destroy;
end;

procedure TFrmCortesCacau.rgCaixasClick(Sender: TObject);
begin
if (sender as TRadioGroup).ItemIndex = 0 then
   tfiltrocaixa := ''
else
   if (sender as TRadioGroup).ItemIndex = 1 then
        tfiltrocaixa := '(NO_CX = '+QuotedStr('')+') '
   else
        tfiltrocaixa := '(NO_CX = '+QuotedStr('X')+') ';

spConsulta.Click;
end;

procedure TFrmCortesCacau.spConsultaClick(Sender: TObject);
var
tfiltro : string;
begin
tfiltro := '';
if edsetor.Text <> ''  then
begin
   tfiltro := '(SETOR = '+QuotedStr(copy(edsetor.Text,1,2))+ ') ';
end;

if edQuadra.Text <> ''  then
begin
   if tfiltro <> '' then
      tfiltro := tfiltro + ' AND ';
   tfiltro := tfiltro + '(BL = '+QuotedStr(copy(edquadra.Text,1,3))+ ') ';
end;

if tfiltrocaixa <> '' then
begin
    if (tfiltro <> '') then
       tfiltro := tfiltro + ' AND '+tfiltrocaixa
    else
        tfiltro := tfiltrocaixa;
end;
if tfiltro <> '' then
begin
    oMestre.oTable.Filter := tfiltro;
   oMestre.oTable.Filtered := true;
end
else
  oMestre.oTable.Filtered := false;

end;


procedure TFrmCortesCacau.SpeedButton1Click(Sender: TObject);
var
  tperiodo: string;
  ListaTotal: TStrings;
begin
  ListaTotal := TStringList.Create;
  tperiodo := '';
  NovoGenericoExportaExcel('Relatorio Caixas Cacau ', tperiodo,
    oMestre.Otable, oMEstre.DBGrid,
    SaveDialog1, ExcelApplication1, ListaTotal,true);
                            // repete cabecalhos...

end;

procedure TFrmCortesCacau.FiltroMestreDetalhe(DataSet: TDataSet);
begin

  // with frmFiltroNovoProd do
  // begin

{  with oProdMov do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  end;

  with oProdCltPonto do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  end;
 }

  if DAtaSet.Eof  then exit;

  oDetalhe.oTable.filtered := false;
  oDetalhe.oTable.filter := 'ID_GRUPO = '+DAtaSet.FieldByName('ID').asString;
  oDetalhe.oTable.filtered := true;

   oDetalhe2.oTable.filtered := false;
  oDetalhe2.oTable.filter := 'ID_GRUPO = '+DAtaSet.FieldByName('ID').asString;
  oDetalhe2.oTable.filtered := true;



  // oProdMov.oTable.RecordSet := CloneRecordSet(adoGeralProd.RecordSet);

 { WITH oProdMov.oTable do
  begin
    with FieldByName('NQUANT') as TBCDField do
    begin
      EditFormat := '##,##0.00';
      DisplayFormat := '##,##0.00';
    end;
    with FieldByName('QUANT') as TBCDField do
    begin
      EditFormat := '##,##0.00';
      DisplayFormat := '##,##0.00';
    end;
    with FieldByName('DATAE') as TDateField do
    begin
      EditMask := '99/99/9999;1; '
    end;
  end;

  with oProdMov.oTable do
  begin

    first;
    while not(eof = true) do
    begin
      with oProdMov do
      begin
        for i := 0 to Campos.Count - 1 do
        begin
          if Campos.Soma[i] then
            Campos.Total[i] := Campos.Total[i] +
              FieldByName(oProdMov.Campos.Strings[i]).asFloat;
        end;
      end;
      next;
    end;
  end;

  with oProdMov do
  begin
    oTable.first;
    if not oTable.ControlsDisabled then
      ColocaTotal;
    oTable.EnableControls;
  end;

  end;}

  // end;
end;





end.
