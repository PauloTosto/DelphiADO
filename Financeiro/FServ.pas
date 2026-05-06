unit FServ;

interface

uses
    Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, DBGrids, ExtCtrls, Db, nTable1, DBTables, funcoes, StdCtrls,
  Buttons, ufuncoes, ComCtrls, ToolWin, ImgList, DBActns, ActnList, funcoes_edite,
  Mask,DBCtrls,dbfuncoes;



type
  TFrmServ = class(TForm)
    Panel1: TPanel;
    DBGrid1: TDBGrid;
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
    Edit1: TEdit;
    Label1: TLabel;
    Label2: TLabel;
    Edit2: TMaskEdit;
    ToolButton11: TToolButton;
    ToolButton12: TToolButton;
    Modelos: TDataSetInsert;
    QrServico: TQuery;
    tblLocalServico: TTable;
    tblLocalServicoCOD: TStringField;
    tblLocalServicoDESC: TStringField;
    tblLocalServicoUNID: TStringField;
    tblLocalServicoTIPO: TStringField;
    tblLocalServicoINDICE: TFloatField;
    tblLocalServicoAPAGADO: TStringField;
    tblLocalServicoNINDICE: TFloatField;
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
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
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure SairExecute(Sender: TObject);
    procedure Edit1Change(Sender: TObject);
    procedure Label2Click(Sender: TObject);
    procedure Label1Click(Sender: TObject);
    procedure Edit2Change(Sender: TObject);
    procedure ModelosUpdate(Sender: TObject);
    procedure ModelosExecute(Sender: TObject);


  private
    procedure MudeFiltro1;
   // procedure tbl1ServicoNewRecord(DataSet: TDataSet);
    procedure tbl1ServicoBeforePost(DataSet: TDataSet);
    procedure tbl1ServicoBeforeDelete(DataSet: TDataSet);
   procedure Valide_CodServ(Sender: TField);
   procedure tblCLTCadastCODSERvSetText(Sender: TField;
  const Text: String);
   procedure Passa(Sender: TObject);

    { Private declarations }
  public
    oFiltro : TFiltro;
    ListaExcluir : TList;
    EditeDados : TArmeEdicao;
    IndexGeral : string;
    NaoDelete : boolean;
    AdicioneAoModelo : Boolean;
    NumMOdelo : string;
    FormPadrao : TForm;
    { Public declarations }
  end;
  TObjDoc = class(TObject)
    tDoc : string;
    tunid : string;
  end;



const
COD_A = 0;
DESC_A = 1;
UNID_A = 2;
INDICE_A = 3;
INDICE_B = 4;


var
  FrmServ: TFrmServ;

implementation
uses DmTrabalho; //, FIndServ;

{$R *.DFM}

procedure TFrmServ.MudeFiltro1;
var
ret : boolean;
BMark : TBookMark;
begin
// reseta as posicoes dos filtros detalhes
  with oFiltro do
  begin
    oTable.DisableControls;
    ListRecord.Clear;
    Normal := True;
    PointRecord := -1;

  end;
  with dmTrab.tblServico do
  begin
    if Active = false then    Active := True;

    IndexName := IndexGeral;
    IndexDefs.Update;
    First;
    while not(Eof = true) do
    try
      ret := false;
      if not(FieldByName('COD').isNull) then
          ret := true;
     { if (ret = true) and (ListaExcluir.IndexOf(pointer(oTable.Recno)) <> -1) then
         ret := false;}
      if ret = true then
          oFiltro.ListRecord.Add(pointer(Recno));

    finally
      Next;
    end;
  end;
  with oFiltro do
  begin
    if ListRecord.Count > 0 then
    begin
       Normal := False;
       PointRecord := 0;
       oTable.CursorPosChanged;
       oTable.First;
       BMark := oTable.GetBookmark;
       oTable.Refresh;
       oTable.GotoBookmark(BMark);
       oTable.FreeBookmark(BMark);
    end
    else
    begin
      Normal := false;
      PointRecord := -1;
      oTable.CursorPosChanged;
      oTable.Resync([]);
    end;
    oTable.EnableControls;
  end;





end;




procedure TFrmServ.FormCreate(Sender: TObject);
begin
  NaoDelete := false;
  AdicioneAoModelo := false;
  FormPadrao :=nil;
  NumModelo := '';


  indexGeral := 'ISERV1';
  ListaExcluir := TList.Create;
  oFiltro := TFiltro.Create(self);
//  oFiltro.oTable := TTable1.Create(oFiltro);
  ds1Servico.Dataset := tblLocalServico;
  with oFiltro  do
  begin
     oTable.Name := 'tbl1Servico';
     oTable.Aclone(TTable(ds1Servico.Dataset));
     ds1Servico.DataSet := oTable;
     ds1Servico.DataSet.active := true;
     oTable.Active := true;
     oTable.IndexName := IndexGeral;
     oTable.IndexDefs.Update;
    // oTable.active := false;
//     oTable.CursorPosChanged;
     oTable.BeforePost  := tbl1ServicoBeforePost;
     oTable.BeforeDelete  := tbl1ServicoBeforeDelete;
     //oTable.OnNewRecord := tbl1ServicoNewRecord;
     ListRecord.Clear;
  end;

  DBGrid1.DataSource := ds1Servico;

  with oFiltro do
  begin
    Campos.Clear;
    Campos.AddValores('COD','Codigo',6,false,0);
    Campos.AddValores('DESC','Serviços',35,false,0);
    Campos.AddValores('UNID','Unidade' ,15,false,0);
    Campos.AddValores('INDICE','Indice' ,15,false,0);
    Campos.AddValores('NINDICE','Grupo' ,5,false,0);
  end;


 EditeDados := TArmeEdicao.Create(self,DBGrid1);
// DBGrid1.Visible := true;
 oFiltro.DbGrid := DBGrid1;
  MudeFiltro1;
  oFiltro.ConfigureDBGrid;

  with EditeDados do
  begin
    clear;
    Add('');

    Cabecalho[Count-1,0] := DBGrid1.Columns[COD_A].Title.caption;
    OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[COD_A]);
     with OEdite[Count-1,0] as TDBEdit do
      begin
        onEnter := Passa;
        Field.onValidate := Valide_CodServ;
        Field.onSetTExt := tblCLTCadastCODServSetText;

        with Field as TStringField do
        begin
           EditMask := '999';
        end;
      end;



     Add('');
    Cabecalho[Count-1,0] := DBGrid1.Columns[DESC_A].Title.caption;
    OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[DESC_A]);

    Cabecalho[Count-1,1] := DBGrid1.Columns[UNID_A].Title.caption;
    OEdite[Count-1,1] := CrieDBEDit(DBGrid1.Columns[UNID_A]);

    Add('');
    Cabecalho[Count-1,0] := DBGrid1.Columns[INDICE_A].Title.caption;
    OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[INDICE_A]);

    Cabecalho[Count-1,1] := DBGrid1.Columns[INDICE_B].Title.caption;
    OEdite[Count-1,1] := CrieDBEDit(DBGrid1.Columns[INDICE_B]);
    with  DBGrid1.Columns[INDICE_B].Field as TFLoatField do
    begin
        editFormat := '##0';
       DisplayFormat := '##0';
    end;

    armeedicao;
   End;


   with EditeDados do
   begin
       EPanel.Parent := Panel1.Parent;
       Top := Panel1.top + 5 ;
       Left := Panel1.Left + ((Panel1.width - Epanel.width) div 2) - 1;
   end;




end;

procedure TFrmServ.FormDestroy(Sender: TObject);
begin
  EditeDados.Destroy;
  with oFiltro do
  begin
    if oTable.Active then
       oTable.Active := False;
  end;
  oFiltro.Destroy;

  ListaExcluir.Free;
end;

procedure TFrmServ.tbl1ServicoBeforePost(DataSet: TDataSet);
begin
  if MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
     Abort;
     BeforePostGereMax_Id(DataSet);
end;
procedure TFrmServ.tbl1ServicoBeforeDelete(DataSet: TDataSet);
begin
  if MessageDlg('Confirma Exclusão?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
     Abort;
end;



procedure TFrmServ.tblCLTCadastCODSERvSetText(Sender: TField;
  const Text: String);
begin
try
  (Sender as TStringField).value := ConvertaStr(Text,3);
except
   raise;
end;

end;


procedure TFrmServ.Valide_CodServ(Sender: TField);
function EmissorExiste(tcampo:string):Boolean;
var
//BMark : TBookMark;
//tindexName : string;
//tativo : boolean;
pesqTable : TQuery;
begin
 result := true;
 pesqTable := TQuery.Create(self);
   with PesqTable do
   begin
      pesqTable.DatabaseName := oFiltro.oTable.DataBaseName;
      Sql.Clear;
      sql.Add('Select COD from  '+oFiltro.oTable.TableName);
      sql.Add(' where COD = '+''''+tcampo+'''');
      Active := true;
      if eof then
         result := false;
      active := false;
      Destroy;
   end;



{result := false;
  try
     with dmtrab.tblCLTCAD do
     begin
       tativo := Active;
       if Active = false then Active := true;
       BMark := GetBookmark;
       tindexname := IndexName;
       IndexName := 'ICLTC1';
       IndexDefs.Update;
       setkey;
       fieldbyName('CODCAD').asString := tcampo;
       if gotokey then
       begin
         if (recno = regAnt) then
             result := false
          else
             result := true;
       end;
       if tativo then
       begin
         IndexName := tindexName;
         IndexDefs.Update;
         GotoBookmark(BMark);
         FreeBookmark(BMark);
       end
       else
         active := false;
     end;
  except
     on  EDBEngineError do EDBEngineError.CreateFmt('Erro db',[]);
  end;
  }
end;


begin
  with Sender as TStringField do
  begin
     if (DataSet.State in [dsInsert,dsEdit]) and (EmissorExiste(value) = true ) then
     begin
        raise EInvalidOp.CreateFmt('Codigo  já Existe',[]);
     end;
  end;

end;

procedure TFrmServ.Passa(Sender: TObject);
function EmissorExiste(tcampo:string):Boolean;
var
//BMark : TBookMark;
//tindexName : string;
//tativo : boolean;
pesqTable : TQuery;
begin
 result := true;
 pesqTable := TQuery.Create(self);
   with PesqTable do
   begin
      pesqTable.DatabaseName := oFiltro.oTable.DataBaseName;
      Sql.Clear;
      sql.Add('Select COD from  '+oFiltro.oTable.TableName);
      sql.Add(' where COD = '+''''+tcampo+'''');
      Active := true;
      if eof then
         result := false;
      active := false;
      Destroy;
   end;
end;



begin

with Sender as TDBEdit do
begin
  {if (copy(Field.FieldName,1,3) = 'DIA') and (length(Field.FieldName) > 3) then
  begin
     try
       ind := strtoint(copy(Field.FieldName,4,1));
     except
       exit;
     end;
  end
  else
    exit;}
   if  (Field.isNull) then exit;
   with Field as TStringField do
   begin
     if (trim(value) = '') then exit;
    // if (DataSet.State in [ds])
     if  (EmissorExiste(value) = true ) then
     begin
           SelectNext(Sender as TwinCOntrol,true,true);
     end;
   end;


end;

end;




procedure TFrmServ.SpeedButton1Click(Sender: TObject);
begin
//_OpenWindow(TfrmIndServ, frmIndServ);
end;

procedure TFrmServ.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeDados <> nil) and (Ds1Servico <> nil) then  // pecando por excesso
  begin
    EditeDados.Edite;
    Ds1Servico.Edit;
  end;
end;

procedure TFrmServ.DataSetEdit1Update(Sender: TObject);
begin
 if (EditeDados <> nil) and (Ds1Servico <> nil) and (Ds1Servico.Dataset <> nil) then
   (Sender as TAction).Enabled := Ds1Servico.DataSet.Active and Ds1Servico.DataSet.CanModify
        and not (Ds1Servico.DataSet.State in [dsEdit])
else
   (Sender as TAction).enabled := false;
end;

procedure TFrmServ.DataSetInsert1Execute(Sender: TObject);
begin

 if EditeDados <> nil then
 begin
    EditeDados.Inserte;
    Ds1Servico.Dataset.Insert;
 end;

end;

procedure TFrmServ.DataSetInsert1Update(Sender: TObject);
begin
if (EditeDados <> nil) and (Ds1Servico <> nil) and (Ds1Servico.Dataset <> nil) then
   (Sender as TAction).Enabled := Ds1Servico.DataSet.Active and Ds1Servico.DataSet.CanModify
        and not (Ds1Servico.DataSet.State in [dsEdit,dsInsert])
else
   (Sender as TAction).enabled := false;
end;



procedure TFrmServ.DataSetDelete1Execute(Sender: TObject);
begin
  Ds1Servico.Dataset.delete;
end;

procedure TFrmServ.DataSetDelete1Update(Sender: TObject);
begin
 if (Ds1Servico <> nil)  and (Ds1Servico.Dataset <> nil) then
    (Sender as TAction).Enabled := Ds1Servico.DataSet.Active and Ds1Servico.DataSet.CanModify
            and not (Ds1Servico.DataSet.Bof and Ds1Servico.DataSet.Eof)
            and not (Ds1Servico.DataSet.State in [dsEdit,dsInsert])
            and (not NaoDelete)
 else
    (Sender as TAction).enabled := false;


end;

procedure TFrmServ.DataSetPost1Execute(Sender: TObject);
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

procedure TFrmServ.DataSetPost1Update(Sender: TObject);
begin
   if (EditeDados <> nil) and (Ds1Servico <> nil) and (Ds1Servico.Dataset <> nil) then
     (Sender as TAction).Enabled := Ds1Servico.DataSet.Active and Ds1Servico.DataSet.CanModify
        and  (Ds1Servico.DataSet.State in dsEditModes)
   else
     (Sender as TAction).enabled := false;

end;

procedure TFrmServ.DataSetCancel1Execute(Sender: TObject);
begin
  Ds1Servico.Dataset.Cancel;
end;


procedure TFrmServ.DataSetCancel1Update(Sender: TObject);
begin
 if (EditeDados <> nil) and (Ds1Servico <> nil) and (Ds1Servico.Dataset <> nil) then
   (Sender as TAction).Enabled := Ds1Servico.DataSet.Active and Ds1Servico.DataSet.CanModify
        and  (Ds1Servico.DataSet.State in dsEditModes)
else
   (Sender as TAction).enabled := false;

 { if Ds1Servico.Dataset <> nil then
    (Sender as TAction).enabled := Ds1Servico.Dataset.State in [ dsInsert,dsEdit ]
 else
    (Sender as TAction).enabled := false;}

end;

procedure TFrmServ.SairUpdate(Sender: TObject);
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

procedure TFrmServ.FormClose(Sender: TObject; var Action: TCloseAction);
begin
action := CAFree;
end;

procedure TFrmServ.SairExecute(Sender: TObject);
begin
CLOSE;
end;

procedure TFrmServ.Edit1Change(Sender: TObject);
var
bMark : TBookMark;
achou : boolean;
begin
 with edit1 do
 begin
   if Edit1.text <> '' then
   begin
     with oFiltro.oTable do
     begin
       bMark := GetBookMark;
       disablecontrols;
       first;
       achou := false;
       while not eof do
       begin
         if Edit1.text = copy(Fieldbyname('DESC').asString,1,Length(Edit1.text)) then
         begin
            achou := true;
            bMark := GetBookMark;
            break;
         end;
         next;
       end;
       gotobookmark(bMark);
       Freebookmark(bMark);
       Refresh;
       enablecontrols;
       dbGrid1.Refresh;
     end;
   end;
 end;
end;

procedure TFrmServ.Label2Click(Sender: TObject);
begin
  if indexGeral <> 'ISERV1' then
  begin
     indexGeral := 'ISERV1';
     MudeFiltro1;
  end;

end;

procedure TFrmServ.Label1Click(Sender: TObject);
begin
  if indexGeral <> 'ISERV2' then
  begin
     indexGeral := 'ISERV2';
     MudeFiltro1;
  end;
end;

procedure TFrmServ.Edit2Change(Sender: TObject);

var
bMark : TBookMark;

begin
 with edit2 do
 begin
   if Edit2.text <> '' then
   begin
     with oFiltro.oTable do
     begin
       bMark := GetBookMark;
       disablecontrols;
       first;

       while not eof do
       begin
         if Complete(Edit2.text,3) = copy(Fieldbyname('COD').asString,1,Length(complete(Edit2.text,3))) then
         begin

            bMark := GetBookMark;
            break;
         end;
         next;
       end;
       gotobookmark(bMark);
       Freebookmark(bMark);
       Refresh;
       enablecontrols;
       dbGrid1.Refresh;

     end;
   end;
 end;

end;

procedure TFrmServ.ModelosUpdate(Sender: TObject);
begin
 if (Ds1Servico <> nil)  and (Ds1Servico.Dataset <> nil) then
    (Sender as TAction).Enabled := Ds1Servico.DataSet.Active and Ds1Servico.DataSet.CanModify
            and not (Ds1Servico.DataSet.Bof and Ds1Servico.DataSet.Eof)
            and not (Ds1Servico.DataSet.State in [dsEdit,dsInsert]) and
            AdicioneaoModelo
 else
    (Sender as TAction).enabled := false;


end;

procedure TFrmServ.ModelosExecute(Sender: TObject);
var
QrMod : TQuery;
seq, tdesc : string;
tactive : Boolean;
ObjGuarde : TObjDOC;
begin
if nummodelo <> '' then
begin
   seq := '';
   QrMod := TQuery.Create(self);
   with QrMod do
   begin
     DataBaseName := 'DBTRABALHO';
     params.clear;
     Params.CreateParam(ftString,'PNUM',ptunKnown);
     With SQL do
     begin
      Clear;
      Add('SELECT NUM,SEQ,COD, MODELO."DESC" as Descricao FROM MODELO ');
      Add(' where ');
      Add(' ( NUM =  :PNUM)');
      Add(' order by SEQ');
     end;
     ParambyName('PNum').AsString := NumModelo;
     active := true;
     tdesc:= '';
     if RecordCount > 0 then
     begin
       first;
       tdesc := FieldbyName('DESCRICAO').asString;
       while not eof do
       begin
          if FieldbyName('COD').asString =
             ds1Servico.DataSet.FieldbyName('COD').asString then
          begin
             seq := '';
             ShowMessage('Servico já Relacionado ao Modelo');
             break;
          end;
          seq := FieldbyName('SEQ').asString;
          if trim(seq) = '' then seq := '  0';
          next;
       end;
     end;
     active := false;
     QrMod.Destroy;
     if seq = '' then exit;
   end;

   if MessageDlg('Confirma Relação do Servico com o Modelo:'+tdesc+'?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
   begin
      exit;
   end;
   with dmTRab.tblModelo do
   begin
      tactive := active;
      if active = false then active := true;
      insert;
      FieldbyName('NUM').asString := NumModelo;
      FieldbyName('COD').asString := ds1Servico.DataSet.FieldbyName('COD').asString;
      FieldbyName('SEQ').asString := complete(trim(inttostr(strtoInt(trim(seq)))),3);
      post;
      active := tactive;
   end;
   with QrServico do
   begin
    close;
    Params.Clear;
    Params.CreateParam(ftString,'PNUM',ptunKnown);
    With SQL do
    begin
     Clear;
     Add('SELECT NUM,SEQ,COD,"DESC" as Descricao,Serv.Cod as Codserv, SERV."DESC" as DescServ,TIPO,PROD FROM MODELO ');
     Add('INNER JOIN "SERVIC.DBF" SERV ON (MODELO.COD = SERV.COD)');
     Add(' where ');
     Add(' ( NUM =  :PNUM)');
     Add('and ( COD <> "" )' );
     Add(' order by SERV."DESC"');
    end;
    prepare;
   end;

   if (formPadrao <> nil) then
      if (FormPadrao.ActiveControl <> nil) then
      begin
         if (upperCase(FormPadrao.ActiveControl.Name) = 'DBCBSERVICOS2') or
           (Uppercase(FormPadrao.ActiveControl.Name) = 'DBCBSERVICOS') or
           (Uppercase(FormPadrao.ActiveControl.Name) = 'DBCBSERVICOS_EST')
            then
         begin
            with (FormPadrao.ActiveControl) as TDBComboBox do
            begin
               Items.Clear;
               with QrServico do
               begin
               Active := false;
               ParambyName('PNum').AsString := NumModelo;
               Active := true;
               First;
               while not eof do
               begin
                 objGuarde := TObjDoc.Create;
                 objGuarde.tdoc := fieldbyName('CodServ').asString;
                 Items.AddObject(fieldbyName('CodServ').asString + ' '+fieldbyName('DescServ').asString,objGuarde);
                 next;
               end;
               Active := false;
               end;
              // Items.Text := ds1Servico.DataSet.fieldbyName('Cod').asString + ' '+ds1Servico.DataSet.fieldbyName('Desc').asString;
               ItemIndex := Items.IndexOf(ds1Servico.DataSet.fieldbyName('Cod').asString + ' '+ds1Servico.DataSet.fieldbyName('Desc').asString);
               refresh;
            end;

          //  Close;

            //SelectNext(FrmAvulso.ActiveControl,true,true);


       {   if DBCBSERVICOS2.focused
          objGuarde := TObjDoc.Create;
          objGuarde.tdoc := ds1Servico.DataSet.fieldbyName('Cod').asString;
          dbCBServicos2.Items.AddObject(ds1Servico.DataSet.fieldbyName('Cod').asString + ' '+ds1Servico.DataSet.fieldbyName('Desc').asString,objGuarde);
          dbCBServicos2.Items.Text := ds1Servico.DataSet.fieldbyName('Cod').asString + ' '+ds1Servico.DataSet.fieldbyName('Desc').asString;
          dbCBServicos2.ItemIndex := dbCBServicos2.Items.IndexOf(dbCBServicos2.Items.Text);
        end;
     end
     else
     begin
        if DBCBSERVICOS.Items.Count > 0 then
        begin
          objGuarde := TObjDoc.Create;
          objGuarde.tdoc := ds1Servico.DataSet.fieldbyName('Cod').asString;
          dbcbServicos.Items.AddObject(ds1Servico.DataSet.fieldbyName('Cod').asString + ' '+ds1Servico.DataSet.fieldbyName('Desc').asString,objGuarde);
          dbcbServicos.Items.Text := ds1Servico.DataSet.fieldbyName('Cod').asString + ' '+ds1Servico.DataSet.fieldbyName('Desc').asString;
          dbcbServicos.ItemIndex := dbcbServicos.Items.IndexOf(dbcbServicos.Items.Text);
        end;
        }
     end;

   end;
   Close;
end;


end;

end.
