unit fClassMat;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
    Db, ExtCtrls, Grids, DBGrids, Buttons, System.JSON,
     StdCtrls,  ComCtrls, ToolWin, NTableAdo, funcoes_edite,
  funcoes_imprime, DBCtrls, DBActns, ActnList, ImgList, funcoes_obj,
  funcoes_server,adodb,DBXJSON,funcoes_uti,funcoes_conversao, System.Actions;//,U_DMADO;
type
  TfrmClassMat = class(TForm)
    PnGrid: TPanel;
    DsClassMat: TDataSource;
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
    ADOClassMat: TADODataSet;
    ADOClassMatid: TIntegerField;
    ADOClassMatcod: TStringField;
    ADOClassMatnome_mat: TStringField;
    ADOClassMatnome_cont: TStringField;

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

  private
    { Private declarations }
    procedure FiltroClassMat;
    procedure MonteGrids;
    procedure MonteEdits;

   procedure tblClassMatBeforePost(DataSet: TDataSet);
   procedure tblClassMatBeforeDelete(DataSet: TDataSet);


  public
    oClassMat : TAdoFiltroEspecial;
    Edite : boolean;
    EditeClassMat : TArmeEdicao;
    oImprime : TObjImprime;
    { Public declarations }
  end;
   NovoObj = class(TObject)
    cod : string;
  end;

const

NOMEMAT_A = 0;
NOMECONT_A = 1;

var
  frmClassMat: TfrmClassMat;

implementation
uses U_dmadofinan;
{$R *.DFM}



procedure TfrmClassMat.FormClose(Sender: TObject; var Action: TCloseAction);
begin
Action := CAFREE;
end;

procedure TfrmClassMat.FormCreate(Sender: TObject);
begin
  oImprime := TObjImprime.Create;
  edite := false;

  oClassMat := TAdoFiltroEspecial.create(self);


  with oClassMat do
  begin
   oTable := adoclassmat;
   dsClassMat.DataSet := oTable;
   oTable.BeforePost := tblClassMatBeforePost;
   oTable.BeforeDelete := tblClassMatBeforeDelete;
  end;
  MonteGrids;
 EditeClassMat := TArmeEdicao.Create(self,DBGrid1);
 pnGrid.Visible := false;

// dsClassMat.Dataset.active := true;
 with oClassMat do
 begin
    DBGrid  := DBGrid1;

 end;
  oClassMat.oTable.DisableControls;



 FiltroClassMat;




 oClassMat.oTable.EnableControls;
 dsClassMat.DataSet.EnableControls;

 //dbGrid1.Visible := false;
 oClassMat.DbGrid.DataSource := dsClassMat;

 dbGrid1.DataSource := dsClassMat;
// dsDados:= dsClassMat;

 pnGrid.visible := true;
 oClassMat.ConfigureDBGrid;

 with dbGrid1 do
 begin
         if width > dbGrid1.parent.width then
            width := dbGrid1.parent.width - 12;
         Left :=  ((dbGrid1.parent.width - width) div 2) - 1;
 end;

 oClassMat.Otable.First;
 oClassMat.DbGrid.Refresh;


 MonteEdits;

 with EditeClassMat do
 begin
     EPanel.Parent := PnGrid.Parent;
     Top := PnGrid.top + 5 ;
     Left := PnGrid.Left + ((PnGrid.width - Epanel.width) div 2) - 1;
 end;



 // oClassMat.DbGrid.SetFocus;
  Edite := true;








end;

procedure TfrmClassMat.FormDestroy(Sender: TObject);
begin
oImprime.Destroy;
EditeClassMat.Destroy;
oClassMat.otable.active := false;
oClassMat.Destroy;

end;


procedure TfrmClassMat.FiltroClassMat;

var

i : integer;
pesqgleba : string;

bMark :TBookMark;

begin


 with oClassMat do
 begin
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;
 oClassMat.oTable := DevolveQuery('SELECT * FROM CLASSMAT ',dmadofinan.PATH_ESCRITOR,'',oClassMat.oTable);


 with oClassMat do
 begin
    oTable.EnableControls;
    oTable.First;
 end;


end;

procedure TfrmClassMat.MonteGrids;
begin
  with oClassMat do
  begin
    Campos.Clear;
    Campos.AddValores('NOME_MAT','Classe Materiais',25,false,0);
    Campos.AddValores('NOME_CONT','Léxico Contábil',25,false,0);

  end;
end;

procedure TfrmClassMat.MonteEdits;
begin

  with EditeClassMat do
  begin
     clear;
     Add('');

     Cabecalho[Count-1,0] := DBGrid1.Columns[NOMEMAT_A].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[NOMEMAT_A]);


     Add('');
     Cabecalho[Count-1,0] := DBGrid1.Columns[NOMECONT_A].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[NOMECONT_A]);


      ArmeEdicao;
   end;


end;



procedure TfrmClassMat.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeClassMat <> nil) and (DsClassMat <> nil) then  // pecando por excesso
  begin
      EditeClassMat.Edite;
      DsClassMat.Edit;
  end;
end;




procedure TfrmClassMat.DataSetEdit1Update(Sender: TObject);
begin
 if (EditeClassMat <> nil) and (DsClassMat <> nil) and (DsClassMat.Dataset <> nil)   then
   (Sender as TAction).Enabled := DsClassMat.DataSet.Active and DsClassMat.DataSet.CanModify
        and not (DsClassMat.DataSet.State in [dsEdit])
else
   (Sender as TAction).enabled := false;
end;

procedure TfrmClassMat.DataSetInsert1Execute(Sender: TObject);
begin

 if EditeClassMat <> nil then
 begin
      EditeClassMat.Inserte;
      DsClassMat.Dataset.Insert;
 end;

end;

procedure TfrmClassMat.DataSetInsert1Update(Sender: TObject);
begin
if (EditeClassMat <> nil) and (DsClassMat <> nil) and (DsClassMat.Dataset <> nil) then
   (Sender as TAction).Enabled := DsClassMat.DataSet.Active and DsClassMat.DataSet.CanModify
        and not (DsClassMat.DataSet.State in [dsEdit,dsInsert])
else
   (Sender as TAction).enabled := false;
end;



procedure TfrmClassMat.DataSetDelete1Execute(Sender: TObject);
begin
  DsClassMat.Dataset.delete;
end;

procedure TfrmClassMat.DataSetDelete1Update(Sender: TObject);
begin
 if (DsClassMat <> nil)  and (DsClassMat.Dataset <> nil)   then
    (Sender as TAction).Enabled := DsClassMat.DataSet.Active and DsClassMat.DataSet.CanModify
            and not (DsClassMat.DataSet.Bof and DsClassMat.DataSet.Eof)
            and not (DsClassMat.DataSet.State in [dsEdit,dsInsert])
 else
    (Sender as TAction).enabled := false;


end;

procedure TfrmClassMat.DataSetPost1Execute(Sender: TObject);

begin

 if DsClassMat.Dataset.State in [ dsInsert,dsEdit ] then
   try
     DsClassMat.Dataset.Post;
   except
     DsClassMat.DataSet.Cancel;
    end
    else
        DsClassMat.Dataset.Cancel;



end;

procedure TfrmClassMat.DataSetPost1Update(Sender: TObject);
begin
   if (EditeClassMat <> nil) and (DsClassMat <> nil) and (DsClassMat.Dataset <> nil) then
     (Sender as TAction).Enabled := DsClassMat.DataSet.Active and DsClassMat.DataSet.CanModify
        and  (DsClassMat.DataSet.State in dsEditModes)
   else
     (Sender as TAction).enabled := false;
end;

procedure TfrmClassMat.DataSetCancel1Execute(Sender: TObject);
begin
  DsClassMat.Dataset.Cancel;
end;


procedure TfrmClassMat.DataSetCancel1Update(Sender: TObject);
begin
 if (EditeClassMat <> nil) and (DsClassMat <> nil) and (DsClassMat.Dataset <> nil) then
   (Sender as TAction).Enabled := DsClassMat.DataSet.Active and DsClassMat.DataSet.CanModify
        and  (DsClassMat.DataSet.State in dsEditModes)
else
   (Sender as TAction).enabled := false;

end;








procedure TfrmClassMat.ImprimeExecute(Sender: TObject);
var
tempresa:string;

begin

tempresa := 'M.Libânio Agrícola S.A.';
{$ifndef MLSA}
  tempresa := 'Fazendas Reunidas Vale do Juliana';
{$endif}

oImprime.empresa := tempresa;
oImprime.cabecalho := 'Listagem Classe de Materiais';
oImprime.dbGrid := DBGrid1;
oImprime.ImprimeDBGrid;


end;

procedure TfrmClassMat.ImprimeUpdate(Sender: TObject);
begin
 if not (PnGrid.Visible ) then
  begin
    (Sender as TAction).enabled := false
  end
  else
   (Sender as TAction).enabled := true;

end;





procedure TfrmClassMat.tblClassMatBeforeDelete(DataSet: TDataSet);
var
str:string;
begin
  if not(MessageDlg('Deleta?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;
  str :=ConstruaDelete((dataSet as TCustomADODataSet),'MOVEST','ID');
  if (str = '') then
  begin
       DataSet.Cancel;
  end
  else
  begin
    if not GenericoAdoEdite(str,dmadofinan.PATH_ESCRITOR) then
       ShowMessage('Problemas na Edição da tabela:CLASSMAT')
  end;


end;


procedure TfrmClassMat.SairExecute(Sender: TObject);
begin
Close;
end;

procedure TfrmClassMat.tblClassMatBeforePost(DataSet: TDataSet);
var
tid:integer;
arrayjson : TJSONARRAY;
str,cod:string;
BEGIN
  if DataSet.FieldByName('nome_mat').isNull then
  begin
     ShowMessage('Complete Informações');
     Abort;
  end;
  if not(MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;
      str :='';
  if DataSet.State in [dsInsert] then
  begin
      tid:=1;
      cod:='';
      str := 'Select MAX(ID),MAX(COD)  from CLASSMAT';
      arrayjson :=   GenericoPesquisaCampo(str,DmAdoFinan.PATH_ESCRITOR);
      if (arrayjson.Size > 0) then
      begin
         tid := strtoint(arrayjson.Get(0).Value)+1;
          cod := PTInttoStr((strtoInt(arrayjson.Get(1).Value)+1),2);
      end;
      if cod <> '' then
        with DataSet do  FieldByName('COD').asString := cod;
      if tid <> 0 then
        with DataSet do  FieldByName('ID').asInteger := tid;
     str := ConstruaInclusao((dataSet as TCustomADODataSet),'CLASSMAT');
  end
  else
  if DataSet.State in [dsEdit] then
  begin
     str := ConstruaAlteracao((dataSet as TCustomADODataSet),'CLASSMAT','ID');
  end;
   if str <>'' then
  begin
     if not GenericoAdoEdite(str,dmadofinan.PATH_ESCRITOR) then
        ShowMessage('Problemas na Edição da tabela:CLASSMAT')
  end;

END;






end.
