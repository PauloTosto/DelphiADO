unit fDisponiveisLotes;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, nTableAdo, Vcl.ComCtrls, Vcl.Grids,
  Vcl.DBGrids, Vcl.ExtCtrls, Data.DB, Excel_mestreDetalhe, Vcl.StdCtrls,
  Vcl.Buttons, ExcelXP;

type
  TfrmDisponiveisLotes = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    Panel3: TPanel;
    DBGDisponivel: TDBGrid;
    sbDisponivel: TStatusBar;
    dsDisponivel: TDataSource;
    dsDetalhes: TDataSource;
    DBGDetalhes: TDBGrid;
    BitBtn1: TBitBtn;
    SaveDialog1: TSaveDialog;
    cbInclueZerados: TCheckBox;

    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure FormDestroy(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure BitBtn1Click(Sender: TObject);
    procedure cbInclueZeradosClick(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }

    oFrmFiltro, oFrmDetalhes: TAdoFiltroEspecial;
    procedure FiltrosFazendaDisp(DataSet: TDataSet);
  end;

var
  frmDisponiveisLotes: TfrmDisponiveisLotes;

implementation

{$R *.dfm}

procedure TfrmDisponiveisLotes.FormActivate(Sender: TObject);
begin
  if oFrmFiltro <> nil then
  begin
    if oFrmFiltro.oTable <> nil then
    begin
      oFrmFiltro.oTable.AfterScroll := FiltrosFazendaDisp;
      if oFrmFiltro.oTable.RecordCount >0 then
      begin
          oFrmFiltro.oTable.First;
      end;
      if oFrmFiltro.sbTotal <> nil then
        oFrmFiltro.ColocaTotal;
      oFrmFiltro.DbGrid.SetFocus;
    end;
  end;

end;

procedure TfrmDisponiveisLotes.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  Action := CAfree;
end;

procedure TfrmDisponiveisLotes.FormDestroy(Sender: TObject);
begin
  if oFrmFiltro <> nil then
  begin
    if oFrmFiltro.oTable <> nil then
      oFrmFiltro.oTable.Destroy;
    oFrmFiltro.Destroy;
    oFrmFiltro := nil;
  end;
  if oFrmDetalhes <> nil then
  begin
    if oFrmDetalhes.oTable <> nil then
      oFrmDetalhes.oTable.Destroy;
    oFrmDetalhes.Destroy;
    oFrmDetalhes := nil;
  end;

end;

procedure TfrmDisponiveisLotes.BitBtn1Click(Sender: TObject);

var
  oExcel: TExcel_MstDetalhe;
  BMark, BMarkDet: TBytes;
  olist: TStrings;
  ExcelApplication1: TexcelApplication;
begin
  //

  olist := TStringList.Create;
  olist.Add('SETOR');

  BMark := DBGDisponivel.DataSource.DataSet.GetBookmark();
  // BMarkDet := oEncapsulaVendas..DataSource.DataSet.GetBookmark();
  DBGDisponivel.DataSource.DataSet.DisableControls;
  // dbgLot_Venda.DataSource.DataSet.DisableControls;
  DBGDetalhes.DataSource.DataSet.DisableControls;

  // DBGVenda
  try
    ExcelApplication1 := TexcelApplication.Create(self);
    oExcel := TExcel_MstDetalhe.Create(DBGDisponivel, DBGDetalhes);

    oExcel.MestreDetalheModeloPastas('Mestre/Detalhe', 'Periodo', SaveDialog1,
      ExcelApplication1, olist, false);
  finally
    ExcelApplication1.Destroy;
  end;

  DBGDisponivel.DataSource.DataSet.GotoBookMark(BMark);
  DBGDisponivel.DataSource.DataSet.EnableControls;
  // dbgLot_venda.DataSource.DataSet.GotoBookMark(BMarkDet);
  // dbgLot_Venda.DataSource.DataSet.EnableControls;
  DBGDetalhes.DataSource.DataSet.EnableControls;

  oExcel.Destroy;

end;

procedure TfrmDisponiveisLotes.cbInclueZeradosClick(Sender: TObject);
begin
  oFrmFiltro.oTable.First;
end;

procedure TfrmDisponiveisLotes.FiltrosFazendaDisp(DataSet: TDataSet);
var
  tsetor: string;
 // filtro_: string;
begin
  tsetor := DataSet.FieldByName('SETOR').AsString;

  if cbInclueZerados.Checked then
  begin
     if (tsetor = ' 2') then
        oFrmDetalhes.oTable.Filter := '( (SETOR = ' + QuotedStr(tsetor) + ')'
          + '  OR ' + '(SETOR = ' + QuotedStr(' 1') + ') ) '
      else
      oFrmDetalhes.oTable.Filter := '(SETOR = ' + QuotedStr(tsetor) + ')';
   end
   else
   begin
     if (tsetor = ' 2') then
        oFrmDetalhes.oTable.Filter := '( (SETOR = ' + QuotedStr(tsetor) + ')'
          + '  OR ' + '(SETOR = ' + QuotedStr(' 1') + ') ) '
      else
      oFrmDetalhes.oTable.Filter := '(SETOR = ' + QuotedStr(tsetor) + ')';
    {if (tsetor = ' 2') then
      oFrmDetalhes.oTable.Filter := '( (SETOR = ' + QuotedStr(tsetor) + ') AND '
        + ' ((DALTON + BULK_KG  + FINO ) <> 0) ) OR ' + '((SETOR = ' + QuotedStr(' 1') + ') AND '
        + ' ((DALTON + BULK_KG  + FINO ) <> 0) )'
    else
      oFrmDetalhes.oTable.Filter := '(SETOR = ' + QuotedStr(tsetor) + ') AND ' +
        ' ((DALTON + BULK_KG  + FINO ) <> 0) ';
     }
  end;
  oFrmDetalhes.oTable.FilterED := TRUE;

end;

end.
