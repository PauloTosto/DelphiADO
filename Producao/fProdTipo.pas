unit fProdTipo;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
    Db, ExtCtrls, Grids, DBGrids, Buttons, System.JSON,
     StdCtrls,  ComCtrls, ToolWin, NTableAdo, funcoes_edite,
  funcoes_imprime, DBCtrls, DBActns, ActnList, ImgList, funcoes_obj,
  funcoes_server,adodb,DBXJSON,funcoes_uti,funcoes_conversao, System.Actions;//,U_DMADO;
type
  TfrmProdTipo = class(TForm)
    PnGrid: TPanel;
    DsProdTipo: TDataSource;
    DBGrid1: TDBGrid;
    Panel2: TPanel;
    ToolBar1: TToolBar;
    ToolInserte: TToolButton;
    ToolButton2: TToolButton;
    ToolButton3: TToolButton;
    ToolButton4: TToolButton;
    ToolButton5: TToolButton;
    ToolButton6: TToolButton;
    ToolButton7: TToolButton;
    ToolButton8: TToolButton;
    ToolButton9: TToolButton;
    ToolButton10: TToolButton;
    ToolButton13: TToolButton;
    ToolButton1: TToolButton;
    ToolButton14: TToolButton;
    ActionList1: TActionList;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    ImageList1: TImageList;
    Imprime: TDataSetInsert;
    Sair: TDataSetInsert;
    ADOProdTipo: TADODataSet;
    ADOProdTipoid: TIntegerField;
    ADOProdTipocod: TStringField;
    ADOProdTiponome_mat: TStringField;
    ADOProdTiponome_cont: TStringField;

    procedure FormClose(Sender: TObject; var Action: TCloseAction);

    procedure FormCreate(Sender: TObject);
    procedure DataSetEdit1Execute(Sender: TObject);
    procedure DataSetEdit1Update(Sender: TObject);
    procedure DataSetInsert1Execute(Sender: TObject);
    procedure DataSetInsert1Update(Sender: TObject);
    procedure DataSetDelete1Execute(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure DataSetPost1Execute(Sender: TObject);
    procedure DataSetPost1Update(Sender: TObject);
    procedure DataSetCancel1Execute(Sender: TObject);
    procedure DataSetCancel1Update(Sender: TObject);


    procedure ImprimeExecute(Sender: TObject);
    procedure ImprimeUpdate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure SairExecute(Sender: TObject);
    procedure Valide_CodProd(Sender: TField);

  private
    { Private declarations }
    procedure FiltroProdTipo;
    procedure MonteGrids;
    procedure MonteEdits;

   procedure tblClassMatBeforePost(DataSet: TDataSet);
   procedure tblClassMatBeforeDelete(DataSet: TDataSet);


  public
    oFiltroProdTipo : TAdoFiltroEspecial;
    Edite : boolean;
    EditeClassMat : TArmeEdicao;
    oImprime : TObjImprime;
    { Public declarations }
  end;
   NovoObj = class(TObject)
    cod : string;
  end;

const

CODPROD_A = 0;
DESCRICAOPROD_A = 1;

var
  frmProdTipo: TfrmProdTipo;

implementation
uses U_dmadofinan;
{$R *.DFM}



procedure TfrmProdTipo.FormClose(Sender: TObject; var Action: TCloseAction);
begin
Action := CAFREE;
end;

procedure TfrmProdTipo.FormCreate(Sender: TObject);
begin
  oImprime := TObjImprime.Create;
  edite := false;

  oFiltroProdTipo := TAdoFiltroEspecial.create(self);


  with oFiltroProdTipo do
  begin
   oTable := adoProdTipo;
   dsProdTipo.DataSet := oTable;
   oTable.BeforePost := tblClassMatBeforePost;
   oTable.BeforeDelete := tblClassMatBeforeDelete;
  end;
  MonteGrids;
 EditeClassMat := TArmeEdicao.Create(self,DBGrid1);
 pnGrid.Visible := false;

// dsProdTipo.Dataset.active := true;
 with oFiltroProdTipo do
 begin
    DBGrid  := DBGrid1;

 end;
  oFiltroProdTipo.oTable.DisableControls;



 FiltroProdTipo;




 oFiltroProdTipo.oTable.EnableControls;
 dsProdTipo.DataSet.EnableControls;

 //dbGrid1.Visible := false;
 oFiltroProdTipo.DbGrid.DataSource := dsProdTipo;

 dbGrid1.DataSource := dsProdTipo;
// dsDados:= dsProdTipo;

 pnGrid.visible := true;
 oFiltroProdTipo.ConfigureDBGrid;

 with dbGrid1 do
 begin
         if width > dbGrid1.parent.width then
            width := dbGrid1.parent.width - 12;
         Left :=  ((dbGrid1.parent.width - width) div 2) - 1;
 end;

 oFiltroProdTipo.Otable.First;
 oFiltroProdTipo.DbGrid.Refresh;


 MonteEdits;

 with EditeClassMat do
 begin
     EPanel.Parent := PnGrid.Parent;
     Top := PnGrid.top + 5 ;
     Left := PnGrid.Left + ((PnGrid.width - Epanel.width) div 2) - 1;
 end;



 // oFiltroProdTipo.DbGrid.SetFocus;
  Edite := true;








end;

procedure TfrmProdTipo.FormDestroy(Sender: TObject);
begin
oImprime.Destroy;
EditeClassMat.Destroy;
oFiltroProdTipo.otable.active := false;
oFiltroProdTipo.Destroy;

end;


procedure TfrmProdTipo.FiltroProdTipo;

var

i : integer;
pesqgleba : string;

bMark :TBookMark;

begin


 with oFiltroProdTipo do
 begin
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;
 oFiltroProdTipo.oTable := DevolveQuery('SELECT * FROM TIPOPROD ',dmadofinan.PATH_TRABALHO,'',oFiltroProdTipo.oTable);


 with oFiltroProdTipo do
 begin
    oTable.EnableControls;
    oTable.First;
 end;


end;

procedure TfrmProdTipo.MonteGrids;
begin
  with oFiltroProdTipo do
  begin
    Campos.Clear;
    Campos.AddValores('COD','Codigo',6,false,0);
    Campos.AddValores('DESCRICAO','Nome',25,false,0);

  end;
end;

procedure TfrmProdTipo.MonteEdits;
begin

  with EditeClassMat do
  begin
     clear;
     Add('');

     Cabecalho[Count-1,0] := DBGrid1.Columns[CODPROD_A].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[CODPROD_A]);
     with OEdite[Count - 1, 0] as TDBEdit do
     begin
      Field.onValidate := Valide_CodProd;
     end;


     Add('');
     Cabecalho[Count-1,0] := DBGrid1.Columns[DESCRICAOPROD_A].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[DESCRICAOPROD_A]);


      ArmeEdicao;
   end;


end;



procedure TfrmProdTipo.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeClassMat <> nil) and (dsProdTipo <> nil) then  // pecando por excesso
  begin
      (EditeClassMat.OEdite[0,0] as TDBEdit).ReadOnly := true;
      EditeClassMat.Edite;
      dsProdTipo.Edit;
  end;
end;




procedure TfrmProdTipo.DataSetEdit1Update(Sender: TObject);
begin
 if (EditeClassMat <> nil) and (dsProdTipo <> nil) and (dsProdTipo.Dataset <> nil)   then
   (Sender as TAction).Enabled := dsProdTipo.DataSet.Active and dsProdTipo.DataSet.CanModify
        and (dsProdTipo.DataSet.State in [dsBrowse])
else
   (Sender as TAction).enabled := false;
end;

procedure TfrmProdTipo.DataSetInsert1Execute(Sender: TObject);
begin

 if EditeClassMat <> nil then
 begin
      (EditeClassMat.OEdite[0,0] as TDBEdit).ReadOnly := false;
      EditeClassMat.Inserte;
      dsProdTipo.Dataset.Insert;
 end;

end;

procedure TfrmProdTipo.DataSetInsert1Update(Sender: TObject);
begin
if (EditeClassMat <> nil) and (dsProdTipo <> nil) and (dsProdTipo.Dataset <> nil) then
   (Sender as TAction).Enabled := dsProdTipo.DataSet.Active and dsProdTipo.DataSet.CanModify
        and  (dsProdTipo.DataSet.State in [dsBrowse])
else
   (Sender as TAction).enabled := false;
end;



procedure TfrmProdTipo.DataSetDelete1Execute(Sender: TObject);
begin
  dsProdTipo.Dataset.delete;
end;

procedure TfrmProdTipo.DataSetDelete1Update(Sender: TObject);
begin
 if (dsProdTipo <> nil)  and (dsProdTipo.Dataset <> nil)   then
    (Sender as TAction).Enabled := dsProdTipo.DataSet.Active and dsProdTipo.DataSet.CanModify
            and not (dsProdTipo.DataSet.Bof and dsProdTipo.DataSet.Eof)
            and not (dsProdTipo.DataSet.State in [dsEdit,dsInsert])
 else
    (Sender as TAction).enabled := false;


end;

procedure TfrmProdTipo.DataSetPost1Execute(Sender: TObject);

begin

 if dsProdTipo.Dataset.State in [ dsInsert,dsEdit ] then
   try
     dsProdTipo.Dataset.Post;
   except
     dsProdTipo.DataSet.Cancel;
    end
    else
        dsProdTipo.Dataset.Cancel;



end;

procedure TfrmProdTipo.DataSetPost1Update(Sender: TObject);
begin
   if (EditeClassMat <> nil) and (dsProdTipo <> nil) and (dsProdTipo.Dataset <> nil) then
     (Sender as TAction).Enabled := dsProdTipo.DataSet.Active and dsProdTipo.DataSet.CanModify
        and  (dsProdTipo.DataSet.State in dsEditModes)
   else
     (Sender as TAction).enabled := false;
end;


procedure TfrmProdTipo.DataSetCancel1Execute(Sender: TObject);
begin
  dsProdTipo.Dataset.Cancel;
end;


procedure TfrmProdTipo.DataSetCancel1Update(Sender: TObject);
begin
 if (EditeClassMat <> nil) and (dsProdTipo <> nil) and (dsProdTipo.Dataset <> nil) then
   (Sender as TAction).Enabled := dsProdTipo.DataSet.Active and dsProdTipo.DataSet.CanModify
        and  (dsProdTipo.DataSet.State in dsEditModes)
else
   (Sender as TAction).enabled := false;

end;








procedure TfrmProdTipo.ImprimeExecute(Sender: TObject);
var
tempresa:string;

begin

tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';

oImprime.empresa := tempresa;
oImprime.cabecalho := 'Listagem Classe de Produtos (CACAU)';
oImprime.dbGrid := DBGrid1;
oImprime.ImprimeDBGrid;


end;

procedure TfrmProdTipo.ImprimeUpdate(Sender: TObject);
begin
 if not (PnGrid.Visible ) then
  begin
    (Sender as TAction).enabled := false
  end
  else
   (Sender as TAction).enabled := true;

end;





procedure TfrmProdTipo.tblClassMatBeforeDelete(DataSet: TDataSet);
var
str:string;
begin
  if not(MessageDlg('Deleta?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;
 { str :=ConstruaDelete((dataSet as TCustomADODataSet),'MOVEST','ID');
  if (str = '') then
  begin
       DataSet.Cancel;
  end
  else
  begin
    if not GenericoAdoEdite(str,dmadofinan.PATH_ESCRITOR) then
       ShowMessage('Problemas na Edição da tabela:CLASSMAT')
  end;
  }
  DeleteRegistro(DataSet, dmadofinan.Path_trabalho, 'TIPOPROD');

end;


procedure TfrmProdTipo.SairExecute(Sender: TObject);
begin
Close;
end;


procedure TfrmProdTipo.Valide_CodProd(Sender: TField);
  function EmissorExiste(tcampo: integer): Boolean;
  var
    arrayjson: TJSonArray;
  begin
    arrayjson := GenericoPesquisaCampo
      ('Select COD FROM TIPOPROD WHERE COD = ' + tcampo.ToString() ,
      dmadofinan.Path_trabalho);
    if (arrayjson.Size = 0) then
      result := false
    else
      result := true;
  end;

begin
  with Sender as TIntegerField do
  begin

    if value < 0 then
    begin
      raise EInvalidOp.CreateFmt('Codigo é necessário', []);
      exit;
    end;

    if (DataSet.State in [dsInsert]) and EmissorExiste(value) then
    begin
      raise EInvalidOp.CreateFmt('Codigo  já Existe', []);
    end;
  end;

end;




procedure TfrmProdTipo.tblClassMatBeforePost(DataSet: TDataSet);
var
tid:integer;
arrayjson : TJSONARRAY;
str,cod:string;
BEGIN
  if (DataSet.FieldByName('DESCRICAO').AsString = '') then
  begin
     ShowMessage('Complete Informações');
     Abort;
  end;
  if not(MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;
 //     str :='';
  if DataSet.State in [dsInsert] then
  begin
    DataSet.FieldByName('PROD').asString := '  1';
  end;
 // else
{  if DataSet.State in [dsEdit] then
  begin

  end;}
  GraveRegistro(DataSet, dmadofinan.Path_trabalho, 'TIPOPROD');

END;






end.
