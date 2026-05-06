unit fFirmas;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
    Db, ExtCtrls, Grids, DBGrids, Buttons,ADoDb,System.JSON,
    // QuickRpt,QRCtrls,  QRextra,
     StdCtrls,  ComCtrls, ToolWin, nTableAdo, funcoes_edite,
  funcoes_imprime, DBCtrls, DBActns, ActnList, ImgList, funcoes_obj,
  funcoes_server,funcoes_conversao , DBXJSON,
  MetodoExposto, System.Actions;

type
  TfrmFirmas = class(TForm)
    PnGrid: TPanel;
    DsFirmas: TDataSource;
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
    procedure FiltroFirmas;
    procedure MonteGrids;
    procedure MonteEdits;

   procedure tblFirmasBeforePost(DataSet: TDataSet);
   procedure tblFirmasNewRecord(DataSet: TDataSet);
   procedure tblFirmasBeforeDelete(DataSet: TDataSet);


  public
    oFirmas : TAdoFiltroEspecial;
    Edite : boolean;
    EditeFirmas : TArmeEdicao;
    oImprime : TObjImprime;
    AdoFirmas : TAdoDataset;
    { Public declarations }
  end;
   NovoObj = class(TObject)
    cod : string;
  end;

const

DESC_A = 1;
CONTABIL_A = 2;
CNPJ_A = 3;
ESTABEL_A = 4;
ULTIMA_A = 5;
SDO_A = 6;

var
  frmFirmas: TfrmFirmas;

implementation
uses u_dmadofinan;
{$R *.DFM}



procedure TfrmFirmas.FormClose(Sender: TObject; var Action: TCloseAction);
begin
Action := CAFREE;
end;

procedure TfrmFirmas.FormCreate(Sender: TObject);
begin
  oImprime := TObjImprime.Create;
  edite := false;

  oFirmas := TAdoFiltroEspecial.create(self);

  AdoFirmas := TAdoDataset.Create(self);
  adoFirmas := DevolveQuery('SELECT * FROM FIRMA WHERE id = null',dmadofinan.PATH_ESCRITOR,'',adofirmas);
  with oFirmas do
  begin
   oTable := adoFirmas;
   //.Name := 'TabFirmas';
   dsFirmas.DataSet := oTable;
   oTable.BeforePost := tblFirmasBeforePost;
   oTable.BeforeDelete := tblFirmasBeforeDelete;
   oTable.OnNewRecord :=  tblFirmasNewRecord;
  end;

 EditeFirmas := TArmeEdicao.Create(self,DBGrid1);
 pnGrid.Visible := false;

 dsFirmas.Dataset.active := true;
 with oFirmas do
 begin
    DBGrid  := DBGrid1;

 end;
  oFirmas.oTable.DisableControls;

// if oFirmas.Otable.Active = true then   oFirmas.Otable.Active := false;


 MonteGrids;


// oFirmas.Otable.Active := true;


 FiltroFirmas;




 oFirmas.oTable.EnableControls;
 dsFirmas.DataSet.EnableControls;

 //dbGrid1.Visible := false;
 oFirmas.DbGrid.DataSource := dsFirmas;

 dbGrid1.DataSource := dsFirmas;
// dsDados:= dsFirmas;

 pnGrid.visible := true;
 oFirmas.ConfigureDBGrid;

 with dbGrid1 do
 begin
         if width > dbGrid1.parent.width then
            width := dbGrid1.parent.width - 12;
         Left :=  ((dbGrid1.parent.width - width) div 2) - 1;
 end;

 oFirmas.Otable.First;
 oFirmas.DbGrid.Refresh;


 MonteEdits;

 with EditeFirmas do
 begin
     EPanel.Parent := PnGrid.Parent;
     Top := PnGrid.top + 5 ;
     Left := PnGrid.Left + ((PnGrid.width - Epanel.width) div 2) - 1;
 end;



 // oFirmas.DbGrid.SetFocus;
  Edite := true;








end;

procedure TfrmFirmas.FormDestroy(Sender: TObject);
begin
oImprime.Destroy;
EditeFirmas.Destroy;
oFirmas.otable.active := false;
oFirmas.Destroy;

end;


procedure TfrmFirmas.FiltroFirmas;

var

i : integer;
pesqgleba : string;

bMark :TBookMark;

begin


 with oFirmas do
 begin
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;

 oFirmas.oTable := DevolveQuery('SELECT * FROM FIRMA ',dmadofinan.PATH_ESCRITOR,'',oFirmas.oTable);


 with oFirmas do
 begin
    oTable.EnableControls;


 end;


end;

procedure TfrmFirmas.MonteGrids;
begin
  with oFirmas do
  begin
    Campos.Clear;
    Campos.AddValores('COD','Codigo',6,false,0);
    Campos.AddValores('DESCRI','Descricao',28,false,0);
    Campos.AddValores('CONTABIL','Contabil',12,false,0);
    Campos.AddValores('CNPJ','CNPJ',14,false,0);
    Campos.AddValores('ESTABEL','Estab.Fiscal',4,false,0);
    Campos.AddValores('ULT_ATUAL','Ultima Atual.',12,false,0);
    Campos.AddValores('SDO_FIS','Ult.Saldo Fis(kg)',15,false,0);

  end;
end;

procedure TfrmFirmas.MonteEdits;
begin

  with EditeFirmas do
  begin
     clear;
     Add('');

     Cabecalho[Count-1,0] := DBGrid1.Columns[DESC_A].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[DESC_A]);

       Add('');
     Cabecalho[Count-1,0] := DBGrid1.Columns[CONTABIL_A].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[CONTABIL_A]);

     Add('');
     Cabecalho[Count-1,0] := DBGrid1.Columns[CNPJ_A].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[CNPJ_A]);


     Add('');
     Cabecalho[Count-1,0] := DBGrid1.Columns[ESTABEL_A].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[ESTABEL_A]);

     Add('');
     Cabecalho[Count-1,0] := DBGrid1.Columns[ULTIMA_A].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[ULTIMA_A]);

     Cabecalho[Count-1,1] := DBGrid1.Columns[SDO_A].Title.caption;
     OEdite[Count-1,1] := CrieDBEDit(DBGrid1.Columns[SDO_A]);


      ArmeEdicao;
   end;


end;



procedure TfrmFirmas.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeFirmas <> nil) and (DsFirmas <> nil) then  // pecando por excesso
  begin
      EditeFirmas.Edite;
      DsFirmas.Edit;
  end;
end;




procedure TfrmFirmas.DataSetEdit1Update(Sender: TObject);
begin
 if (EditeFirmas <> nil) and (DsFirmas <> nil) and (DsFirmas.Dataset <> nil)   then
   (Sender as TAction).Enabled := DsFirmas.DataSet.Active and DsFirmas.DataSet.CanModify
        and not (DsFirmas.DataSet.State in [dsEdit])
else
   (Sender as TAction).enabled := false;
end;

procedure TfrmFirmas.DataSetInsert1Execute(Sender: TObject);
begin

 if EditeFirmas <> nil then
 begin
      EditeFirmas.Inserte;
      DsFirmas.Dataset.Insert;
 end;

end;

procedure TfrmFirmas.DataSetInsert1Update(Sender: TObject);
begin
if (EditeFirmas <> nil) and (DsFirmas <> nil) and (DsFirmas.Dataset <> nil) then
   (Sender as TAction).Enabled := DsFirmas.DataSet.Active and DsFirmas.DataSet.CanModify
        and not (DsFirmas.DataSet.State in [dsEdit,dsInsert])
else
   (Sender as TAction).enabled := false;
end;



procedure TfrmFirmas.DataSetDelete1Execute(Sender: TObject);
begin
  DsFirmas.Dataset.delete;
end;

procedure TfrmFirmas.DataSetDelete1Update(Sender: TObject);
begin
 if (DsFirmas <> nil)  and (DsFirmas.Dataset <> nil)   then
    (Sender as TAction).Enabled := DsFirmas.DataSet.Active and DsFirmas.DataSet.CanModify
            and not (DsFirmas.DataSet.Bof and DsFirmas.DataSet.Eof)
            and not (DsFirmas.DataSet.State in [dsEdit,dsInsert])
 else
    (Sender as TAction).enabled := false;


end;

procedure TfrmFirmas.DataSetPost1Execute(Sender: TObject);

begin

 if DsFirmas.Dataset.State in [ dsInsert,dsEdit ] then
   try
     DsFirmas.Dataset.Post;
   except
     DsFirmas.DataSet.Cancel;
    end
    else
        DsFirmas.Dataset.Cancel;



end;

procedure TfrmFirmas.DataSetPost1Update(Sender: TObject);
begin
   if (EditeFirmas <> nil) and (DsFirmas <> nil) and (DsFirmas.Dataset <> nil) then
     (Sender as TAction).Enabled := DsFirmas.DataSet.Active and DsFirmas.DataSet.CanModify
        and  (DsFirmas.DataSet.State in dsEditModes)
   else
     (Sender as TAction).enabled := false;
end;

procedure TfrmFirmas.DataSetCancel1Execute(Sender: TObject);
begin
  DsFirmas.Dataset.Cancel;
end;


procedure TfrmFirmas.DataSetCancel1Update(Sender: TObject);
begin
 if (EditeFirmas <> nil) and (DsFirmas <> nil) and (DsFirmas.Dataset <> nil) then
   (Sender as TAction).Enabled := DsFirmas.DataSet.Active and DsFirmas.DataSet.CanModify
        and  (DsFirmas.DataSet.State in dsEditModes)
else
   (Sender as TAction).enabled := false;

end;








procedure TfrmFirmas.ImprimeExecute(Sender: TObject);
var
tempresa:string;

begin

tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';
{$ifndef MLSA}
  tempresa := 'Fazendas Reunidas Vale do Juliana';
{$endif}

oImprime.empresa := tempresa;
oImprime.cabecalho := 'Listagem Firmas';
oImprime.dbGrid := DBGrid1;
oImprime.ImprimeDBGrid;


end;

procedure TfrmFirmas.ImprimeUpdate(Sender: TObject);
begin
 if not (PnGrid.Visible ) then
  begin
    (Sender as TAction).enabled := false
  end
  else
   (Sender as TAction).enabled := true;

end;





procedure TfrmFirmas.tblFirmasBeforeDelete(DataSet: TDataSet);
begin
  if MessageDlg('Deleta?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
     Abort;

 DeleteRegistro(DataSet,dmadofinan.PATH_ESCRITOR,'FIRMA');

end;


procedure TfrmFirmas.SairExecute(Sender: TObject);
begin
Close;
end;

procedure TfrmFirmas.tblFirmasBeforePost(DataSet: TDataSet);
BEGIN
  if trim(DataSet.FieldByName('DESCRI').asString) = ''  then
  begin
     ShowMessage('Complete Informações');
     Abort;
  end;
  if not (MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;
 GraveRegistro(DataSet,dmadofinan.PATH_ESCRITOR,'FIRMA');

END;


procedure TfrmFirmas.tblFirmasNewRecord(DataSet: TDataSet);
var
  TMOV_ID: integer;
  ClassTeste: TServerMethods1Client;
  arrayjson: TJSONArray;
  str: string;
begin

  TMOV_ID := 1;
  if (not dmadofinan.SqlConnection1.Connected) then
    dmadofinan.SqlConnection1.Connected := true;
  ClassTeste := TServerMethods1Client.Create
    (dmadofinan.SqlConnection1.DBXConnection);
  str := 'Select MAX(COD)  from FIRMA';
  arrayjson := ClassTeste.PesquisaNomes(dmadofinan.UD_SERVER +
    dmadofinan.PATH_ESCRITOR, str, '');
  if (arrayjson.Size > 0) then
    begin
      TMOV_ID := strtoint(trim(arrayjson.Get(0).Value)) + 1;
    end;
  if TMOV_ID <> 0 then
    with DataSet do
      FieldByName('COD').asString := PTInttoStr(TMOV_ID, 2);
  ClassTeste.Destroy;
end;





end.
