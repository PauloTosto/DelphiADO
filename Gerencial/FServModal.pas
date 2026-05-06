unit FServModal;

interface

uses
    Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, DBGrids, ExtCtrls, Db, StdCtrls,//dbfuncoes,
  Buttons, ufuncoes, ComCtrls, ToolWin, ImgList, DBActns, ActnList, funcoes_edite,
      ntableAdo,
  ADODB,  funcoes_server,DBXJSON,funcoes_uti,funcoes_conversao, System.Actions;//, nTable1, DBTables, funcoes





type
  TFrmServModal = class(TForm)
    Panel1: TPanel;
    SpeedButton1: TSpeedButton;
    DBGrid1: TDBGrid;
    BitBtn1: TBitBtn;
    BitBtn2: TBitBtn;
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
    ds1Servico: TDataSource;
    ActionList1: TActionList;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    Sair: TDataSetInsert;
    imprime: TDataSetInsert;
    ImageList1: TImageList;
    tblLocalServico: TADODataSet;
    tblLocalServicoid: TIntegerField;
    tblLocalServicocod: TStringField;
    tblLocalServicodesc: TStringField;
    tblLocalServicounid: TStringField;
    tblLocalServicotipo: TStringField;
    tblLocalServicoindice: TBCDField;
    tblLocalServicoapagado: TStringField;
    tblLocalServiconindice: TBCDField;
      procedure FormActivate(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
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
    procedure SairUpdate(Sender: TObject);
    procedure BitBtn1Click(Sender: TObject);
    procedure BitBtn2Click(Sender: TObject);
    procedure SairExecute(Sender: TObject);


  private
    procedure MudeFiltro1;
    procedure tbl1ServicoNewRecord(DataSet: TDataSet);
    procedure tbl1ServicoBeforePost(DataSet: TDataSet);
    procedure tbl1ServicoBeforeDelete(DataSet: TDataSet);
    { Private declarations }
  public
    oFiltro : TAdoFiltroEspecial;
    ListaExcluir : TList;
    EditeDados : TArmeEdicao;
    { Public declarations }
  end;
const
DESC_A = 0;
UNID_A = 1;


var
  FrmServModal: TFrmServModal;

implementation
uses u_dmadofinan;//DmTrabalho; //, FIndServ;

{$R *.DFM}

procedure TFrmServModal.FormActivate(Sender: TObject);
begin


  MudeFiltro1;
  oFiltro.ConfigureDBGrid;

  with EditeDados do
  begin
    clear;
    Add('');

    Cabecalho[Count-1,0] := DBGrid1.Columns[DESC_A].Title.caption;
    OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[DESC_A]);

    Cabecalho[Count-1,1] := DBGrid1.Columns[UNID_A].Title.caption;
    OEdite[Count-1,1] := CrieDBEDit(DBGrid1.Columns[UNID_A]);
    armeedicao;
   End;


   with EditeDados do
   begin
       EPanel.Parent := Panel1.Parent;
       Top := Panel1.top + DBGrid1.Height + 5 ;
       Left := Panel1.Left + ((Panel1.width - Epanel.width) div 2) - 1;
   end;


end;


procedure TFrmServModal.MudeFiltro1;
var
ret : boolean;
BMark : TBookMark;
begin
// reseta as posicoes dos filtros detalhes
  with oFiltro do
  begin
    oTable.DisableControls;
    oTable := DevolveQuery('SELECT * FROM SERVIC WHERE ALLTRIM(COD) <> '''' ORDER BY SERVIC.DESCRI',
              dmadofinan.PATH_TRABALHO,'',otable);
  { while not(oTable.Eof = true) do
    try
      ret := false;
      if (ret = true) and (ListaExcluir.IndexOf(pointer(oTable.Recno)) <> -1) then
         ret := false;
      if ret = true then
          ListRecord.Add(pointer(oTable.Recno));

    finally
      oTable.Next;
    end;
   }
    oTable.EnableControls;
  end;





end;




procedure TFrmServModal.FormCreate(Sender: TObject);
begin


ListaExcluir := TList.Create;
  oFiltro := TAdoFiltroEspecial.Create(self);
//  oFiltro.oTable := TTable1.Create(oFiltro);
  with oFiltro  do
  begin
     oTable := tbllocalServico;//'tbl1Servico';
    // oTable.active := false;
//     oTable.CursorPosChanged;
     oTable.BeforePost  := tbl1ServicoBeforePost;
     oTable.BeforeDelete  := tbl1ServicoBeforeDelete;
     oTable.OnNewRecord := tbl1ServicoNewRecord;
  end;
  ds1Servico.Dataset := oFiltro.oTable;
  DBGrid1.DataSource := ds1Servico;

  with oFiltro do
  begin
    Campos.Clear;
    Campos.AddValores('DESCRI','Serviços',35,false,0);
    Campos.AddValores('UNID','Unidade' ,15,false,0);
  end;


 EditeDados := TArmeEdicao.Create(self,DBGrid1);
// DBGrid1.Visible := true;
 oFiltro.DbGrid := DBGrid1;



end;

procedure TFrmServModal.FormDestroy(Sender: TObject);
begin
  EditeDados.Destroy;
  oFiltro.Destroy;

  ListaExcluir.Free;
end;

procedure TFrmServModal.tbl1ServicoBeforePost(DataSet: TDataSet);
begin
  if not (MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;
     GraveRegistro(DataSet,dmadofinan.PATH_TRABALHO,'SERVIC');
end;
procedure TFrmServModal.tbl1ServicoBeforeDelete(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Exclusão?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;
     DeleteRegistro(DataSet,dmadofinan.PATH_TRABALHO,'SERVIC');
end;


procedure TFrmServModal.tbl1ServicoNewRecord(DataSet: TDataSet);
var
pesqTable : TAdoDataSet;
numero : integer;
tnum : integer;

begin
   tnum := 0;
   pesqTable := TAdoDataSet.Create(self);
   pesqTable := DevolveQuery('Select distinct COD FROM SERVIC where ALLTRIM(COD) <> '''' ORDER BY COD',dmadofinan.PATH_TRABALHO,
                    '',pesqTable);
   with PesqTable do
   begin
     tnum := 1;
     while not eof do
     begin
       try
          numero := strtoint(trim(PesqTable.fieldbyName('COD').asString));
       except
       end;
       if (tnum = numero) then
       begin
          next;
          inc(tnum,1);
       end
       else
         break;
     end;
   end;
   if tnum <> 0 then
   begin
      oFiltro.oTable.FieldByName('COD').asString :=
         PTInttoStr(tnum,3);

   end;
   PesqTable.Destroy;
end;



procedure TFrmServModal.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeDados <> nil) and (Ds1Servico <> nil) then  // pecando por excesso
  begin
    EditeDados.Edite;
    Ds1Servico.Edit;
  end;
end;

procedure TFrmServModal.DataSetEdit1Update(Sender: TObject);
begin
 if (EditeDados <> nil) and (Ds1Servico <> nil) and (Ds1Servico.Dataset <> nil) then
   (Sender as TAction).Enabled := Ds1Servico.DataSet.Active and Ds1Servico.DataSet.CanModify
        and not (Ds1Servico.DataSet.State in [dsEdit])
else
   (Sender as TAction).enabled := false;
end;

procedure TFrmServModal.DataSetInsert1Execute(Sender: TObject);
begin

 if EditeDados <> nil then
 begin
    EditeDados.Inserte;
    Ds1Servico.Dataset.Insert;
 end;

end;

procedure TFrmServModal.DataSetInsert1Update(Sender: TObject);
begin
if (EditeDados <> nil) and (Ds1Servico <> nil) and (Ds1Servico.Dataset <> nil) then
   (Sender as TAction).Enabled := Ds1Servico.DataSet.Active and Ds1Servico.DataSet.CanModify
        and not (Ds1Servico.DataSet.State in [dsEdit,dsInsert])
else
   (Sender as TAction).enabled := false;
end;



procedure TFrmServModal.DataSetDelete1Execute(Sender: TObject);
begin
  Ds1Servico.Dataset.delete;
end;

procedure TFrmServModal.DataSetDelete1Update(Sender: TObject);
begin
 if (Ds1Servico <> nil)  and (Ds1Servico.Dataset <> nil) then
    (Sender as TAction).Enabled := Ds1Servico.DataSet.Active and Ds1Servico.DataSet.CanModify
            and not (Ds1Servico.DataSet.Bof and Ds1Servico.DataSet.Eof)
            and not (Ds1Servico.DataSet.State in [dsEdit,dsInsert])
 else
    (Sender as TAction).enabled := false;


end;

procedure TFrmServModal.DataSetPost1Execute(Sender: TObject);
//var
 // lNx: Integer;
begin

 if Ds1Servico.Dataset.State in [ dsInsert,dsEdit ] then
   try
     Ds1Servico.Dataset.Post;
   except
     Ds1Servico.DataSet.Cancel;
    end
    else
      Ds1Servico.Dataset.Cancel;

end;

procedure TFrmServModal.DataSetPost1Update(Sender: TObject);
begin
   if (EditeDados <> nil) and (Ds1Servico <> nil) and (Ds1Servico.Dataset <> nil) then
     (Sender as TAction).Enabled := Ds1Servico.DataSet.Active and Ds1Servico.DataSet.CanModify
        and  (Ds1Servico.DataSet.State in dsEditModes)
   else
     (Sender as TAction).enabled := false;

end;

procedure TFrmServModal.DataSetCancel1Execute(Sender: TObject);
begin
  Ds1Servico.Dataset.Cancel;
end;


procedure TFrmServModal.DataSetCancel1Update(Sender: TObject);
begin
 if (EditeDados <> nil) and (Ds1Servico <> nil) and (Ds1Servico.Dataset <> nil) then
   (Sender as TAction).Enabled := Ds1Servico.DataSet.Active and Ds1Servico.DataSet.CanModify
        and  (Ds1Servico.DataSet.State in dsEditModes)
else
   (Sender as TAction).enabled := false;


end;

procedure TFrmServModal.SairUpdate(Sender: TObject);
begin
if Ds1Servico.Dataset <> nil then
  begin
    if (Ds1Servico.Dataset.State in dsEditModes)then
       (Sender as TAction).enabled := false
    else  (Sender as TAction).enabled := true;
  end
  else
   (Sender as TAction).enabled := true;

end;

procedure TFrmServModal.BitBtn1Click(Sender: TObject);
begin
ModalResult := mrok;
end;

procedure TFrmServModal.BitBtn2Click(Sender: TObject);
begin
  ModalResult := mrcancel;
end;



procedure TFrmServModal.SairExecute(Sender: TObject);
begin
ModalResult := mrok;
end;

end.
