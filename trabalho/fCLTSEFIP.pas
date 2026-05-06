unit fCLTSEFIP;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, DBGrids, ExtCtrls, funcoes_edite, StdCtrls,//dbfuncoes,
  DBCtrls, DBActns, ActnList, ComCtrls, ToolWin, DB, ADODB,ntableado,funcoes_server,
  System.Actions;
//   u_DMADO;

type
  TFrmCLTSEFIP = class(TForm)
    Panel1: TPanel;
    DBGrid1: TDBGrid;
    dsOBSSEFIP: TDataSource;
    DBCBSEFIP: TDBComboBox;
    ActionList1: TActionList;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    Consulta: TDataSetInsert;
    Sair: TDataSetInsert;
    ToolBar1: TToolBar;
    ToolInserte: TToolButton;
    ToolButton2: TToolButton;
    ToolEditar: TToolButton;
    ToolButton4: TToolButton;
    ToolDelete: TToolButton;
    ToolButton6: TToolButton;
    ToolConfirma: TToolButton;
    ToolButton8: TToolButton;
    ToolCancela: TToolButton;
    ToolButton10: TToolButton;
    ToolConsulta: TToolButton;
    ToolButton12: TToolButton;
    ToolSair: TToolButton;
    ToolButton1: TToolButton;
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure DBGrid1Exit(Sender: TObject);
    procedure FormKeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);
    procedure FormActivate(Sender: TObject);
    procedure tblLocalSefipBeforeDelete(DataSet: TDataSet);
    procedure DataSetEdit1Execute(Sender: TObject);
    procedure DataSetEdit1Update(Sender: TObject);
    procedure DataSetCancel1Execute(Sender: TObject);
    procedure DataSetCancel1Update(Sender: TObject);
    procedure DataSetDelete1Execute(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure DataSetInsert1Execute(Sender: TObject);
    procedure DataSetInsert1Update(Sender: TObject);
    procedure DataSetPost1Execute(Sender: TObject);
    procedure DataSetPost1Update(Sender: TObject);
    procedure SairExecute(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
    procedure ConsultaExecute(Sender: TObject);
   procedure ConsultaUpdate(Sender: TObject);
    procedure FormDeactivate(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
  private
    ADOSefip: TadoDataSet;
    procedure tblFamiliaBeforePost(DataSet: TDataSet);
   // procedure tblFamiliaAfterPost(DataSet: TDataSet);
    procedure tblSefipOnNewRecord(DataSet:TDataSet);
    procedure tblSEFIPSetText(Sender: TField;  const Text: String);
    procedure tblSEFIPGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);


  procedure Preencha_CbSefip(var CbSefip:TCustomCombobox);
  public
    Odetalhe : TAdoFiltroEspecial;
    EditeDetalhe :  TArmeEdicao;
  //  EditeDados : TArmeEdicao;
  //  dsDados : TdataSource;
    paicodcad : string;
    { Public declarations }
  end;

  TObjSEFIP = class(TObject)
    tcod : string;
    tDesc : string;
    ttipo   : string;
  end;


var
  FrmCLTSEFIP: TFrmCLTSEFIP;

implementation


uses u_dmadofinan, FCLTCAD;

{$R *.DFM}





procedure TFrmCLTSEFIP.FormKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
   if (key = vk_escape) then begin
      if (ActiveControl.ClassName = 'TDBGrid') then begin
         if (TDBGrid(ActiveControl).DataSource.Dataset = nil) then
            close
         else
            if not (TDBGrid(ActiveControl).DataSource.DataSet.State in [dsEdit,dsInsert]) then
            close;
      end
      else
        close;
   end;

end;
procedure TFrmCLTSEFIP.DBGrid1Exit(Sender: TObject);
var
velhoestado : TDataSetState;
begin
  velhoestado := DsOBSSEFIP.DataSet.State;
  if DsOBSSEFIP.DataSet.State in [dsEdit,dsInsert] then
  begin
     try
      DsOBSSEFIP.DataSet.post;
      except
         if velhoestado in [dsEdit] then
         begin
            Keybd_Event(VK_ESCAPE,0,0,0);
            Keybd_Event(VK_ESCAPE,0,KEYEVENTF_KEYUP,0);
         end;
         DBGrid1.SetFocus;

      end;
  end;
end;



procedure TFrmCLTSEFIP.tblFamiliaBeforePost(DataSet: TDataSet);
begin

  if not (MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;
  if DataSet.State in [dsInsert] then
  begin
     DataSet.FieldbyName('COD').asString := frmCLTCAD.oMestre.oTable.FieldbyName('CODCAD').asString;
  end;
  GraveRegistro(DataSet,dmadofinan.PATH_TRABALHO,'OBSSEFIP');
end;
procedure TFrmCLTSEFIP.tblLocalSefipBeforeDelete(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Exclusao?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;
   DeleteRegistro(DataSet,dmadofinan.PATH_TRABALHO,'OBSSEFIP');
end;

{procedure TFrmCLTSEFIP.tblFamiliaAfterPost(DataSet: TDataSet);
var
ndep : integer;
begin
  //ndep := frmCLTCAD.oMestre.oTable.FieldbyName('DependCalc').asInteger;
  frmCLTCAD.oMestre.oTable.Refresh;
  frmCLTCAD.DBGMestre.Refresh;
end;
}

procedure TFrmCLTSEFIP.FormClose(Sender: TObject;
  var Action: TCloseAction);
var
ndep : integer;
begin
  if dsOBSSEFIP.DataSet.State in [dsEdit,dsInsert] then
     dsOBSSEFIP.DataSet.post;

 Action := CAFREE;
end;


procedure TFrmCLTSEFIP.FormCreate(Sender: TObject);
begin
//

oDetalhe := TAdoFiltroEspecial.create(self);
  ADOSefip := TADODataSet.Create(self);
 adoSefip := Devolvequery('select * from obssefip where id = null',dmadofinan.PATH_TRABALHO,
                  '',adoSefip);

 dsOBSSefip.DataSet :=adoSefip;

 with oDetalhe do
 begin
   oTable := adoSefip;
   oTable.Name := 'TabOBSSEFIP';

   dsOBSSEFIP.DataSet := oTable;
   oTable.BeforePost := tblFamiliaBeforePost;
   oTable.BeforeDelete := tblLocalSefipBeforeDelete;
//   oTable.AfterPost := tblFamiliaAfterPost;

  end;



  DBGrid1.Visible := false;
  oDetalhe.DbGrid := DBGrid1;



// dsOBSSefip.DataSet.Active := TRUE;



 with dbCbSefip do
 begin
   Sorted := true;
   DataSource := dsOBSSefip;
   DataField := 'TPSEFIP';
   CharCase := ecuppercase;
   Field.onSetText := tblSefipSetText;
 end;
 Preencha_CbSefip(TCustomCOmboBox(dbcbSefip)); // funcoes_prev

// dsObsSefip.Dataset.active := true;
oDetalhe.oTable.DisableControls;
// if oDetalhe.Otable.Active = true then oDetalhe.Otable.Active := false;

 DBGRid1.DataSource := dsOBSSefip;
  with DBGRid1 do
  begin
    Columns.Clear;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'Data';
    Columns[Columns.Count-1].Title.Caption := 'Data';

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'TPSEFIP';
    Columns[Columns.Count-1].Title.Caption := 'Tipo Sefip/Obs';
    Columns[Columns.Count-1].Field.DisplayWidth := 50;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'ENTSAISEFIP';
    Columns[Columns.Count-1].Title.Caption := 'E/S';
   // Columns[Columns.Count-1].Field.DisplayWidth := 2;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'DATA_SAI';
    Columns[Columns.Count-1].Title.Caption := 'Inicio Benefic.';

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'NUM_PREV';
    Columns[Columns.Count-1].Title.Caption := 'Num.Beneficio';



    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'OBS';
    Columns[Columns.Count-1].Title.Caption := 'COMENTARIOS';
    Columns[Columns.Count-1].Field.DisplayWidth := 60;

 end;

end;

procedure TFrmCLTSEFIP.FormDestroy(Sender: TObject);
begin
oDetalhe.destroy;
end;



procedure TFrmCLTSEFIP.FormActivate(Sender: TObject);
var
i : integer;
begin
  SysUtils.FormatSettings.TwoDigitYearCenturyWindow := 20;
 // oDetalhe := TFiltro.create(self);

//  frmCLTCAD.oMestre.oTable.GOTOAtual;


  EditeDetalhe :=  TArmeEdicao.Create(self,DBGrid1);


{  with oDetalhe do
  begin
   oTable.Name := 'TabOBSSEFIP';
   oTable.Aclone(TTable1(tblLocalSefip));

   dsOBSSEFIP.DataSet := oTable;
   ListRecord.Clear;
   normal := false;
   oTable.BeforePost := tblFamiliaBeforePost;
   oTable.BeforeDelete := tblLocalSefipBeforeDelete;
   oTable.AfterPost := tblFamiliaAfterPost;

  end;



  DBGrid1.Visible := false;
  oDetalhe.DbGrid := DBGrid1;



 dsOBSSefip.DataSet.Active := TRUE;
 dbCbSefip.Clear;
 with dbCbSefip do
 begin
   Sorted := true;
   DataSource := dsOBSSefip;
   DataField := 'TPSEFIP';
   CharCase := ecuppercase;
   Field.onSetText := tblSefipSetText;
 end;
 Preencha_CbSefip(TCustomCOmboBox(dbcbSefip)); // funcoes_prev

 dsObsSefip.Dataset.active := true;
 oDetalhe.oTable.DisableControls;
 if oDetalhe.Otable.Active = true then oDetalhe.Otable.Active := false;



 DBGRid1.DataSource := dsOBSSefip;
  with DBGRid1 do
  begin
    Columns.Clear;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'Data';
    Columns[Columns.Count-1].Title.Caption := 'Data';

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'TPSEFIP';
    Columns[Columns.Count-1].Title.Caption := 'Tipo Sefip/Obs';
    Columns[Columns.Count-1].Field.DisplayWidth := 50;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'ENTSAISEFIP';
    Columns[Columns.Count-1].Title.Caption := 'E/S';
   // Columns[Columns.Count-1].Field.DisplayWidth := 2;


    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'OBS';
    Columns[Columns.Count-1].Title.Caption := 'COMENTARIOS';
    Columns[Columns.Count-1].Field.DisplayWidth := 60;

 end;

 }




  with oDetalhe do
  begin
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
  end;
 oDetalhe.oTable := DevolveQuery('SElect *   from obssefip where COD = '''+ frmCLTCAD.oMestre.oTable.FieldbyName('CODCAD').asString+''''+
  ' ORDER BY COD ',
              dmadofinan.PATH_TRABALHO,'',oDetalhe.oTable);


// paicodcad := frmCLTCAD.oMestre.oTable.FieldbyName('CODCAD').asString;


with oDetalhe do
begin
   oTable.EnableControls;
      oTable.First;

end;


   DBGrid1.Visible := true;
oDetalhe.DbGrid.Refresh;
oDetalhe.oTable.EnableControls;
dsOBSSefip.DataSet.EnableControls;


//oDetalhe.ConfigureDBGrid;



 with EditeDetalhe do
 begin
     clear;
     Add('');
     Cabecalho[Count-1,0] := DBGrid1.Columns[0].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[0]);



     Add('');

     Cabecalho[Count-1,0] := DBGrid1.Columns[1].Title.caption;
     OEdite[Count-1,0] := DBCBSEFIP;
     Add('');

     Cabecalho[Count-1,0] := DBGrid1.Columns[3].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[3]);


     Cabecalho[Count-1,1] := DBGrid1.Columns[4].Title.caption;
     OEdite[Count-1,1] := CrieDBEDit(DBGrid1.Columns[4]);

      Add('');
     Cabecalho[Count-1,0] := DBGrid1.Columns[5].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[5]);


     ArmeEdicao;
 end;



 with EditeDetalhe do
 begin
     EPanel.Parent := Panel1.Parent;
     Top := Panel1.top + 20 ;
     Left := Panel1.Left + 20 ;// + ((PnGrid.width - Epanel.width) div 2) - 1;
 end;




{

if paicodcad <> frmCLTCAD.oMestre.oTable.FieldbyName('CODCAD').asString then
begin
  with oDetalhe do
  begin
     ListRecord.Clear;
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
  end;

 with dmtrab.tblOBSSEFIP do
 begin
   if active = true then active := false;
   active := true;
   indexname := 'I1';
   IndexDefs.Update;
   SetKey;
   FieldbyName('COD').asString := frmCLTCAD.oMestre.oTable.FieldbyName('CODCAD').asString;
   gotonearest;
   while not(Eof = true) and ( FieldbyName('COD').asString =frmCLTCAD.oMestre.oTable.FieldbyName('CODCAD').asString) do
   begin
     oDetalhe.ListRecord.Add(pointer(recno));
     next;
   end;
 end;


 with oDetalhe do
 begin
   oTable.EnableControls;

   if oTable.active = false then oTable.active := true;

   if ListRecord.Count > 0 then
   begin
      PointRecord := 0;
      oTable.CursorPosChanged;
      oTable.Refresh;
      oTable.First;

   end
   else
   begin
      PointRecord := -1;
      oTable.CursorPosChanged;
      oTable.Refresh;
   end;
 end;


 end;}
end;

procedure TFrmCLTSEFIP.FormDeactivate(Sender: TObject);
begin
  EditeDetalhe.Destroy;
end;





procedure TFrmCLTSEFIP.Preencha_CbSefip(var CbSefip:TCustomCombobox);
var
guarde : TObjSefip;
adotabsefip : TAdoDataSet;
begin
adotabsefip := TAdoDataSet.Create(self);
adotabsefip := DevolveQuery('SELECT * FROM TABSefip Where (descricao <> '''') and cod <> '''' ORDER BY COD',
              dmadofinan.PATH_TRABALHO,'',adotabsefip);
with cbSeFip do
begin
  Items.clear;
  with adotabsefip do begin
     first;
     while not eof do
     begin
       guarde := TObjSefip.Create;
       guarde.tcod := fieldbyName('COD').AsString;
       guarde.ttipo := fieldbyName('TIPO').AsString;
       Items.AddObject(fieldbyName('COD').AsString+' ' + fieldbyName('DESCRICAO').asString,guarde);
       next;
     end;
   end;
end;
end;


procedure TFrmCLTSEFIP.tblSEFIPSetText(Sender: TField; const Text: String);
begin
//
  if text <> '' then
     TStringField(Sender).value := copy(text,1,2)
  else
     TStringField(Sender).value  := '';

end;

procedure TFrmCLTSEFIP.tblSEFIPGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
 //

end;



procedure TFrmCLTSEFIP.tblSefipOnNewRecord(DataSet: TDataSet);
begin
  with DataSet as TAdoDataSet do
  begin
    begin
        FieldbyName('DATA').asDateTime := frmCLTCAD.dtData1.Date;
    end;
  end;

end;

procedure TFrmCLTSEFIP.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeDetalhe <> nil) and (dsOBSSEFIP <> nil) then  // pecando por excesso
  begin
    EditeDetalhe.Edite;
    dsOBSSEFIP.Edit;
  end;
end;

procedure TFrmCLTSEFIP.DataSetEdit1Update(Sender: TObject);
begin
 if (EditeDetalhe <> nil) and (dsOBSSEFIP <> nil) and (dsOBSSEFIP.Dataset <> nil) and
    ((dsOBSSEFIP.Dataset.RecordCount > 0))  then
    (Sender as TAction).Enabled :=
       dsOBSSEFIP.DataSet.Active and dsOBSSEFIP.DataSet.CanModify
               and not (dsOBSSEFIP.DataSet.State in [dsInsert,dsEdit])
else
   (Sender as TAction).enabled := false;
end;

procedure TFrmCLTSEFIP.DataSetInsert1Execute(Sender: TObject);
begin

 if EditeDetalhe <> nil then
 begin
    EditeDetalhe.Inserte;
    dsOBSSEFIP.Dataset.Insert;
 end;

end;

procedure TFrmCLTSEFIP.DataSetInsert1Update(Sender: TObject);
begin
if (EditeDetalhe <> nil) and (dsOBSSEFIP <> nil) and (dsOBSSEFIP.Dataset <> nil) then
   (Sender as TAction).Enabled := dsOBSSEFIP.DataSet.Active and dsOBSSEFIP.DataSet.CanModify
         and not (dsOBSSEFIP.DataSet.State in [dsInsert])
else
   (Sender as TAction).enabled := false;
end;



procedure TFrmCLTSEFIP.DataSetDelete1Execute(Sender: TObject);
begin
  dsOBSSEFIP.Dataset.delete;
end;

procedure TFrmCLTSEFIP.DataSetDelete1Update(Sender: TObject);
begin
 if (dsOBSSEFIP <> nil)  and (dsOBSSEFIP.Dataset <> nil) then
    (Sender as TAction).Enabled := dsOBSSEFIP.DataSet.Active and dsOBSSEFIP.DataSet.CanModify
            and not (dsOBSSEFIP.DataSet.Bof and dsOBSSEFIP.DataSet.Eof) and
            (not (dsOBSSEFIP.State in [dsEdit,dsInsert]))
 else
    (Sender as TAction).enabled := false;


end;

procedure TFrmCLTSEFIP.DataSetPost1Execute(Sender: TObject);
//var
 // lNx: Integer;
begin

 if dsOBSSEFIP.Dataset.State in [ dsInsert,dsEdit ] then
 begin
   try
     dsOBSSEFIP.Dataset.Post;
   except
     dsOBSSEFIP.DataSet.Cancel;
    end;
 end
 else
    dsOBSSEFIP.Dataset.Cancel;
end;

procedure TFrmCLTSEFIP.DataSetPost1Update(Sender: TObject);
begin
   if (EditeDetalhe <> nil) and (dsOBSSEFIP <> nil) and (dsOBSSEFIP.Dataset <> nil) then
     (Sender as TAction).Enabled := dsOBSSEFIP.DataSet.Active and dsOBSSEFIP.DataSet.CanModify
        and  (dsOBSSEFIP.DataSet.State in dsEditModes)
   else
     (Sender as TAction).enabled := false;

end;

procedure TFrmCLTSEFIP.DataSetCancel1Execute(Sender: TObject);
begin
  dsOBSSEFIP.Dataset.Cancel;
end;


procedure TFrmCLTSEFIP.DataSetCancel1Update(Sender: TObject);
begin
 if (EditeDetalhe <> nil) and (dsOBSSEFIP <> nil) and (dsOBSSEFIP.Dataset <> nil) then
   (Sender as TAction).Enabled := dsOBSSEFIP.DataSet.Active and dsOBSSEFIP.DataSet.CanModify
        and  (dsOBSSEFIP.DataSet.State in dsEditModes)
else
   (Sender as TAction).enabled := false;


end;

procedure TFrmCLTSEFIP.ConsultaExecute(Sender: TObject);
begin
//
end;

procedure TFrmCLTSEFIP.ConsultaUpdate(Sender: TObject);
begin
if (EditeDetalhe <> nil) and (EditeDetalhe.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
   (Sender as TAction).enabled := true;

end;

procedure TFrmCLTSEFIP.SairExecute(Sender: TObject);
begin
CLOSE;
end;

procedure TFrmCLTSEFIP.SairUpdate(Sender: TObject);
begin
if dsOBSSEFIP.Dataset <> nil then
  begin
    if (dsOBSSEFIP.Dataset.State in dsEditModes)then
       (Sender as TAction).enabled := false
    else  (Sender as TAction).enabled := true;
  end
  else
   (Sender as TAction).enabled := true;

end;





end.
