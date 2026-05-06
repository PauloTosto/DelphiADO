unit FCultura;

interface

uses

   Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  UformPad2, Menus, ImgList, DBActns, ActnList, Db, ComCtrls, ToolWin,
  NumEdit, StdCtrls, Mask, Buttons, ExtCtrls, Grids, DBGrids, //funcoes_obj,
 //  funcoesfiltro, funcoes_check,   funcoes_hist,  // funcoes,
   fPadraoOk,ufuncoes, //funcoes_trab, dbfuncoes,
    Funcoes_Edite,DBCtrls, funcoes_imprime, // funcoes_prev,
    ntableAdo,
  ADODB,  funcoes_server,DBXJSON,funcoes_uti,funcoes_conversao,
  System.Actions, System.Json;
  //DBTables, Ntable1,


type
  TfrmCultura = class(TForm)
    ActionList1: TActionList;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    Consulta: TDataSetInsert;
    Sair: TDataSetInsert;
    Imprime: TDataSetInsert;
    ImageList1: TImageList;
    dsDados: TDataSource;
    pnEdite: TPanel;
    pngrid: TPanel;
    DBGMestre: TDBGrid;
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
    DsCavalo: TDataSource;
    dsVariedade: TDataSource;
    dsmestre: TDataSource;
    PageControl1: TPageControl;
    tsVariedade: TTabSheet;
    tsCavalo: TTabSheet;
    DBGVariedade: TDBGrid;
    DBGCavalo: TDBGrid;
    DBCBTipo: TDBComboBox;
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
    procedure tblAssocBeforePost(DataSet: TDataSet);
    procedure tblAssocBeforeDelete(DataSet: TDataSet);
    procedure tblDivsOnNewRecord(DataSet: TDataSet);
    procedure sbSaidaClick(Sender: TObject);
    procedure ConsultaUpdate(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
   procedure SairExecute(Sender: TObject);
   procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure ImprimeExecute(Sender: TObject);
    procedure ImprimeUpdate(Sender: TObject);

    procedure tblTipoClonalSetText(Sender: TField; const Text: String);
    procedure tblTipoClonalGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure PageControl1Enter(Sender: TObject);
    procedure DBGVariedadeEnter(Sender: TObject);
    procedure DBGCavaloEnter(Sender: TObject);
    procedure DBGMestreEnter(Sender: TObject);
    procedure tsVariedadeEnter(Sender: TObject);
    procedure tsCavaloEnter(Sender: TObject);


  private
   CULTURA,VARIED,CAVALO:TAdoDataSet;
    { Private declarations }
  public
    EditeMestre, EditeDados, editeVariedade, editecavalo :  TArmeEdicao;

    oMestre, ovariedade, oCavalo : TAdoFiltroEspecial;
    oImprime : TObjImprime;
    procedure FiltroMestre;
    procedure FiltrosDetalhes(DataSet : TDataSet);
    procedure MonteGrids;
    procedure MonteEdits;

    { Public declarations }
  end;
const
    COD_a = 0;
    DESC_a = 1;
    PERMANENTE_a = 2;
    INICIO_PRO_a = 3;
    UNID_A = 4;


    DESC_B = 1;
    INICIO_PRO_B = 2;
    CICLO_VIDA_B = 3;
    PRODUTIVIDADE_B = 4;
    CLONAL_B = 5;


        DESC_C = 1;



var
  frmCultura: TfrmCultura;

implementation

uses u_dmadofinan;

{$R *.DFM}
procedure TFrmCultura.FormCreate(Sender: TObject);
begin

  CULTURA := TAdoDataSet.Create(self);
  VARIED := TAdoDataSet.Create(self);
  CAVALO  := TAdoDataSet.Create(self);

   CULTURA := DevolveQuery('SELECT * FROM CULTURA WHERE ID = null',dmadofinan.PATH_TRABALHO,'',Cultura);
   VARIED := DevolveQuery('SELECT * FROM VARIED Order by codnovo',dmadofinan.PATH_TRABALHO,'',VARIED);
    CAVALO := DevolveQuery('SELECT * FROM CAVALO order by cod ',dmadofinan.PATH_TRABALHO,'',CAVALO);

  oImprime := TObjImprime.Create;

  oMestre := TAdoFiltroEspecial.create(self);
  ovariedade := TAdoFiltroEspecial.create(self);
  oCavalo := TAdoFiltroEspecial.create(self);

  with oMestre do
  begin
   oTable := CULTURA;//'TabCultura';

   dsMestre.DataSet := oTable;
   oTable.Name := 'TABCULTURA';

   oTable.BeforePost := tblAssocBeforePost;
   oTable.BeforeDelete := tblAssocBeforeDelete;

   oTable.OnNewRecord := tblDivsOnNewRecord;
   DbGrid := DBGMestre;
   oTable.DisableControls;
  //  Otable.Active := false;
  end;

  with oVariedade do
  begin
   oTable := VARIED;//'TabVariedade';
   //oTable.Aclone(TTable1(tblLocalVariedade));
    oTable.Name := 'TABVARIED';


   dsVariedade.DataSet := oTable;
  // ListRecord.Clear;
  // normal := false;
   oTable.BeforePost := tblAssocBeforePost;
   oTable.BeforeDelete := tblAssocBeforeDelete;

  oTable.OnNewRecord := tblDivsOnNewRecord;
   DbGrid := DBGVariedade;
   oTable.DisableControls;
  // Otable.Active := false;
  end;

  with oCavalo do
  begin
   oTable := CAVALO;//'TabCavalo';
   oTable.Name := 'TABCAVALO';

   dsCavalo.Dataset := oTable;
   oTable.BeforePost := tblAssocBeforePost;
   oTable.BeforeDelete := tblAssocBeforeDelete;
   oTable.OnNewRecord := tblDivsOnNewRecord;
    DbGrid := DBGCavalo;
    oTable.DisableControls;
  // Otable.Active := false;
  end;




 EditeMestre := TArmeEdicao.Create(self,DBGMestre);
 EditeVariedade := TArmeEdicao.Create(self,DBGVariedade);
 EditeCavalo := TArmeEdicao.Create(self,DBGCavalo);

 DBGMestre.Visible := false;
 DBGCavalo.Visible := false;
 DBGVariedade.Visible := false;
 oMestre.oTable.AfterScroll := nil;

 MonteGrids;


// dmFinan.dsTrabCad.DataSet.active := true;
// dmFinan.dsTrabMov.DataSet.active := true;

{ oMestre.Otable.Active := true;
 oVariedade.Otable.Active := true;
 ocavalo.Otable.Active := true;
 }




 FiltroMestre;
 oMestre.oTable.AfterScroll := FiltrosDetalhes;


 with oMestre do begin
  // oTable.Active := true;
   otable.enablecontrols;
   //dsMestre.DataSet.Active := true;
 end;

 with oVariedade do begin
   //oTable.Active := true;
   oTable.enablecontrols;
   /// dsVariedade.DataSet.Active := true;
 end;

 with oCavalo do begin
  // oTable.Active := true;
   oTable.enablecontrols;
  //  dsCavalo.DataSet.Active := true;
 end;


 oMestre.oTable.First;









 DBGMestre.Visible := false;
 Omestre.DbGrid.DataSource := dsMestre;

 DBGmestre.DataSource := dsMestre;
 //dsMestre.dataset.Active := true;

 DBGVariedade.Visible := false;
 OVariedade.DbGrid.DataSource := dsVariedade;

 DBGVariedade.DataSource := dsVariedade;
 //dsVariedade.dataset.Active := true;

 DBGcavalo.Visible := false;
 Ocavalo.DbGrid.DataSource := dscavalo;

 DBGcavalo.DataSource := dscavalo;
// dscavalo.dataset.Active := true;

 oMestre.ConfigureDBGrid;

 oVariedade.ConfigureDBGrid;
 oCavalo.ConfigureDBGrid;


 MonteEdits;



 with DBGMestre do
 begin
         if width > DBGMestre.parent.width then
            width := DBGMestre.parent.width - 12;
         Left :=  ((DBGMestre.parent.width - width) div 2) - 1;
 end;
 with DBGVariedade do
 begin
         if width > DBGVariedade.parent.width then
            width := DBGVariedade.parent.width - 12;
         Left :=  ((DBGVariedade.parent.width - width) div 2) - 1;
 end;

  with DBGcavalo do
 begin
         if width > DBGcavalo.parent.width then
            width := DBGcavalo.parent.width - 12;
         Left :=  ((DBGcavalo.parent.width - width) div 2) - 1;
 end;



 omestre.Otable.First;
 oMestre.DbGrid.Refresh;

  oVariedade.DbGrid.Refresh;
   oCavalo.DbGrid.Refresh;
//      oMestre.ColocaTotal;


 with EditeMestre do
 begin
     EPanel.Parent := PnEdite.Parent;
     Top := PnEdite.top + 5 ;
     Left := PnEdite.Left + ((PnEdite.width - Epanel.width) div 2) - 1;
 end;


 with EditeVariedade do
 begin
     EPanel.Parent := PnEdite.Parent;
     Top := PnEdite.top + 5 ;
     Left := PnEdite.Left + ((PnEdite.width - Epanel.width) div 2) - 1;
 end;

 with EditeCavalo do
 begin
     EPanel.Parent := PnEdite.Parent;
     Top := PnEdite.top + 5 ;
     Left := PnEdite.Left + ((PnEdite.width - Epanel.width) div 2) - 1;
 end;

 DBGMestre.visible := true;
 DBGCavalo.visible := true;
 DBGVariedade.visible := true;

//  oMestre.DbGrid.SetFocus;
  EditeDados := EditeMestre;
  dsDados := DSMestre;



end;










procedure TFrmCultura.FormDestroy(Sender: TObject);
begin
  oImprime.destroy;
  EditeMestre.Destroy;
    EditeVariedade.Destroy;
    EditeCavalo.Destroy;
  oMestre.Destroy;
  oVariedade.Destroy;
   oCavalo.Destroy;
  inherited;
end;



procedure TFrmCultura.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsDados <> nil) then  // pecando por excesso
  begin
    EditeDados.Edite;
    dsDados.Edit;
  end;
end;

procedure TFrmCultura.DataSetEdit1Update(Sender: TObject);
begin
 if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
   (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
        and not (dsDados.DataSet.State in [dsEdit])
else
   (Sender as TAction).enabled := false;
end;

procedure TFrmCultura.DataSetInsert1Execute(Sender: TObject);
begin

 if EditeDados <> nil then
 begin
    EditeDados.Inserte;
    dsDados.Dataset.Insert;
 end;

end;

procedure TFrmCultura.DataSetInsert1Update(Sender: TObject);
begin
if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
   (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
else
   (Sender as TAction).enabled := false;
end;



procedure TFrmCultura.DataSetDelete1Execute(Sender: TObject);
begin
  dsDados.Dataset.delete;
end;

procedure TFrmCultura.DataSetDelete1Update(Sender: TObject);
begin
 if (dsDados <> nil)  and (dsDados.Dataset <> nil) then
    (Sender as TAction).Enabled := (dsDados.DataSet.Active and dsDados.DataSet.CanModify
            and not (dsDados.DataSet.Bof and dsDados.DataSet.Eof))
 else
    (Sender as TAction).enabled := false;


end;

procedure TFrmCultura.DataSetPost1Execute(Sender: TObject);
//var
 // lNx: Integer;
begin

 if dsDados.Dataset.State in [ dsInsert,dsEdit ] then
   try
     dsDados.Dataset.Post;
   except
     dsDados.DataSet.Cancel;
    end
    else
        dsDados.Dataset.Cancel;


end;

procedure TFrmCultura.DataSetPost1Update(Sender: TObject);
begin
   if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
     (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
        and  (dsDados.DataSet.State in dsEditModes)
   else
     (Sender as TAction).enabled := false;

end;

procedure TFrmCultura.DataSetCancel1Execute(Sender: TObject);
begin
  dsDados.Dataset.Cancel;
end;


procedure TFrmCultura.DataSetCancel1Update(Sender: TObject);
begin
 if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
   (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
        and  (dsDados.DataSet.State in dsEditModes)
else
   (Sender as TAction).enabled := false;


end;








{procedure TFrmCultura.FormClose(Sender: TObject;
  var Action: TCloseAction);

begin
  action := caFree;

end;}









procedure TFrmCultura.SairUpdate(Sender: TObject);
begin
if dsDados.Dataset <> nil then
  begin
    if (dsDados.Dataset.State in dsEditModes)then
       (Sender as TAction).enabled := false
    else  (Sender as TAction).enabled := true;
  end
  else
   (Sender as TAction).enabled := true;

end;

procedure TFrmCultura.SairExecute(Sender: TObject);
begin
Close;
end;




procedure TFrmCultura.sbSaidaClick(Sender: TObject);
begin
Close;
end;

procedure TFrmCultura.ConsultaUpdate(Sender: TObject);
begin
if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
   (Sender as TAction).enabled := true;


end;


procedure TFrmCultura.FiltroMestre;
var

i : integer;

begin

 with oMestre do
 begin

     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;
 oMestre.oTable := DevolveQuery('SELECT * FROM CULTURA order by cod',dmadofinan.PATH_CAMPO,'',oMestre.oTable);

 with oMestre do
 begin
    oTable.EnableControls;
 end;


end;

procedure TFrmCultura.FiltrosDetalhes(DataSet : TDataSet);
var
tmestre : integer;
treg : Longint;
i : integer;
tret : Boolean;
begin

 with oVariedade do
 begin
    // otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;

 end;
 with oCavalo do
 begin
   //  otable.DisableControls;
      for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;

 VARIED.Filter := '(CULTURA = '+QuotedStr(DataSet.FieldbyName('COD').asString)+') and '+
                    ' (CODNOVO <> 0)';

CAVALO.Filter := '(CULTURA = '+QuotedStr(DataSet.FieldbyName('COD').asString)+') and '+
                    ' (COD <> '''')';

 VARIED.Filtered := true;
 CAVALO.Filtered := true;
// := DevolveQuery('SELECT * FROM VARIED WHERE CULTURA = '''+ DataSet.FieldbyName('COD').asString+''' AND '+
  //                      ' (CODNOVO <> 0)  ORDER BY CODNOVO',dmadofinan.PATH_CAMPO,'',VARIED);

// CAVALO := DevolveQuery('SELECT * FROM CAVALO WHERE CULTURA = '''+ DataSet.FieldbyName('COD').asString+''' AND '+
  //                      ' ALLTRIM(COD) <> ''''  ORDER BY COD',dmadofinan.PATH_CAMPO,'',CAVALO);


end;



procedure TFrmCultura.MonteGrids;
var
campo : TField;
i : integer;
begin

with dbCbTipo do
begin
 Sorted := true;
 DataSource := dsVariedade;
 DataField := 'CLONAL';
 CharCase := ecuppercase;
end;

dbcbTipo.Items.Clear;
dbcbTipo.Items.Add('SEMINAL');
dbcbTipo.Items.Add('CLONAL');


  with oMestre do
  begin

    Campos.Clear;
    Campos.AddValores('COD','Codigo',6,false,0);
    Campos.AddValores('DESCRI','Cultura Agric.' ,30,false,0);
    Campos.AddValores('PERMANENTE','Ciclo' ,6,false,0);
    Campos.AddValores('Inicio_Pro','Inicio Prod.' ,0,false,0);
    Campos.AddValores('UNID','Unid.Producao' ,15,false,0);
  end;

  with oVariedade do
  begin
     campo := otable.FindField('Clonal');
     if campo <> nil then
     begin
     //  oTable.active := false;
       campo.OnSetText := tblTipoClonalSetText;
       campo.OnGetText := tblTipoClonalGetText;
     end;

    Campos.Clear;
    Campos.AddValores('CODNOVO','Codigo',6,false,0);
    Campos.AddValores('DESCR','Variedade' ,30,false,0);
    Campos.AddValores('Inicio_Pro','Inicio Prod.(anos)' ,0,false,0);
    Campos.AddValores('Ciclo_vida','Ciclo Vida(anos)' ,0,false,0);
    Campos.AddValores('PROD_HA','Produtividade(Un/Ha)' ,0,false,0);
    Campos.AddValores('CLONAL','Seminal/Clonal' ,15,false,0);
  end;

  with oCavalo do
  begin
    Campos.Clear;
    Campos.AddValores('COD','Codigo',6,false,0);
    Campos.AddValores('DESCRI','Variedade do Porta-Enxerto' ,30,false,0);
  end;


end;


procedure TFrmCultura.tblTipoClonalSetText(Sender: TField; const Text: String);
begin

  if trim(text) = 'SEMINAL' then (Sender as TStringField).value := 'S';
  if trim(text) = 'CLONAL' then (Sender as TStringField).value := 'C';
  if trim(text) = ''   then (Sender as TStringField).value := '';

end;

procedure TFrmCultura.tblTipoClonalGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
begin

    if (Sender as TStringField).value = '1' then text :=       'SEMINAL';
    if (Sender as TStringField).value = '2' then text :=       'CLONAL';

    if trim((Sender as TStringField).value) = '' then  text := '            ';

end;



procedure TFrmCultura.MonteEdits;
begin

  with EditeMestre do
  begin
     clear;
     Add('');



     Cabecalho[Count-1,0] := DBGMestre.Columns[DESC_A].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGMestre.Columns[DESC_A]);


     Add('');

     Cabecalho[Count-1,0] := DBGMestre.Columns[PERMANENTE_A].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGMestre.Columns[PERMANENTE_A]);

     Cabecalho[Count-1,1] := DBGMestre.Columns[INICIO_PRO_A].Title.caption;
     OEdite[Count-1,1] := CrieDBEDit(DBGMestre.Columns[INICIO_PRO_A]);

     Cabecalho[Count-1,2] := DBGMestre.Columns[UNID_A].Title.caption;
     OEdite[Count-1,2] := CrieDBEDit(DBGMestre.Columns[UNID_A]);


   end;
   EditeMestre.ArmeEdicao;

   with EditeVariedade do
   begin
     clear;
     Add('');

     Cabecalho[Count-1,0] := DBGVariedade.Columns[DESC_B].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGVariedade.Columns[DESC_B]);
     Cabecalho[Count-1,1] := DBGVariedade.Columns[INICIO_PRO_B].Title.caption;
     OEdite[Count-1,1] := CrieDBEDit(DBGVariedade.Columns[INICIO_PRO_B]);

     Cabecalho[Count-1,2] := DBGVariedade.Columns[CICLO_VIDA_B].Title.caption;
     OEdite[Count-1,2] := CrieDBEDit(DBGVariedade.Columns[CICLO_VIDA_B]);


     Add('');



     Cabecalho[Count-1,0] := DBGVariedade.Columns[PRODUTIVIDADE_B].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGVariedade.Columns[PRODUTIVIDADE_B]);
    { with  OEdite[Count-1,0] as TDBEdit do
     begin
       with Field as TNumericField do begin
         EditFormat    := '##,##0.00';
       end;
     end;}


     Cabecalho[Count-1,1] := DBGVariedade.Columns[CLONAL_B].Title.caption;
     OEdite[Count-1,1] := DBCBTipo;

     ArmeEdicao;
   end;

   with EditeCavalo do
   begin
     clear;
     Add('');

     Cabecalho[Count-1,0] := DBGCAVALO.Columns[DESC_C].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGCAVALO.Columns[DESC_C]);
     ArmeEdicao;
   end;







end;

procedure TFrmCultura.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  //if oMestre.Otable.Active = true then   oMestre.Otable.Active := false;
  action := caFree;

end;




procedure TFrmCultura.tblAssocBeforePost(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
  begin
     DataSet.Cancel;
     Abort;
  end;

  if ((DataSet as TAdoDataSet).Name = 'TABVARIED') or ((DataSet as TAdoDataSet).Name = 'TABCAVALO') then
  begin
     with dataset do begin
          FieldbyName('CULTURA').asString := oMestre.oTable.FieldByName('COD').asString;
     end;
  end;
  GraveRegistro(DataSet,dmadoFinan.PATH_CAMPO,copy((DataSet as TadoDataSet).Name,4));
end;

procedure TFrmCultura.tblAssocBeforeDelete(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Exclusao?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
  begin
     DataSet.Cancel;
     Abort;
  end;
  DeleteRegistro(DataSet,dmadoFinan.PATH_CAMPO,copy((DataSet as TadoDataSet).Name,4));

end;

procedure TFrmCultura.tblDivsOnNewRecord(DataSet: TDataSet);
var
 tcod : string;
 adopesq :TAdoDataSet;
 arrayjson : TJSonArray;
begin
 if (uppercase(DataSet.Name) = 'TABCULTURA') then
 begin
      arrayjson :=   GenericoPesquisaCampo('SELECT MAX(COD) FROM CULTURA',DmAdoFinan.PATH_CAMPO);
      tcod := '  1';
      if (arrayjson.Size > 0) then
      begin
         tcod := trim(arrayjson.Get(0).Value);
        if (tcod <> '') then
        begin
         tcod := trim(inttostr(strtoint(tcod)+1) );
         tcod := Complete(tcod,3);
        end
        else
           tcod := '  1';
      end;
 end
 else
 if (uppercase(DataSet.Name) = 'TABVARIED') then
 begin
    arrayjson :=   GenericoPesquisaCampo('SELECT MAX(CODNOVO) FROM VARIED WHERE CULTURA = '''+oMestre.otable.FieldByName('COD').asString+'''',DmAdoFinan.PATH_CAMPO);
    tcod := '  1';
    if (arrayjson.Size > 0) then
    begin
        tcod := arrayjson.Get(0).Value;
        if (tcod <> '') then
        begin
           tcod := trim(inttostr(strtoint(tcod)+1) );
            //tcod := Complete(tcod,4);
        end
         else
           tcod := '1';
         with DataSet  do
         begin
           FieldbyName('CODNOVO').asInteger := strtoint(tcod);
         end;

     end;
 end
 else
  if (uppercase(DataSet.Name) = 'TABCAVALO') then
  begin
    arrayjson :=   GenericoPesquisaCampo('SELECT MAX(COD) FROM CAVALO WHERE CULTURA = '''+oMestre.otable.FieldByName('COD').asString+'''',DmAdoFinan.PATH_CAMPO);
    tcod := ' 1';
    if (arrayjson.Size > 0) then
    begin
        tcod := arrayjson.Get(0).Value;
        if (tcod <> '') then
        begin
           tcod := trim(inttostr(strtoint(tcod)+1) );
           tcod := Complete(tcod,2);
        end
        else
           tcod := ' 1';
     end;
 end;


 with DataSet  do
 begin
     FieldbyName('COD').asString := tcod;

 end;
end;







procedure TFrmCultura.ImprimeExecute(Sender: TObject);
begin
  oImprime.tipoRelatorio := 'S';
 oImprime.dbGrid := DBGMestre;

 oImprime.empresa := dmadofinan.UD_NOMEFIRMA;//'M.Libanio S.A.';


 oImprime.cabecalho := 'Catalogo de Produtos';
 oImprime.Imprime;

end;

procedure TFrmCultura.ImprimeUpdate(Sender: TObject);
begin
if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else

   if (oMestre <> nil) and (oMestre.oTable.RecordCount > 0)  then
      (Sender as TAction).enabled := true
   else
      (Sender as TAction).enabled := false;

end;

procedure TfrmCultura.PageControl1Enter(Sender: TObject);
begin
 if oMestre.oTable.RecordCount < 1 then
    SelectNext(Sender as Twincontrol,false,true);
 SelectNext(Sender as Twincontrol,true,true);

end;

procedure TfrmCultura.DBGVariedadeEnter(Sender: TObject);
begin
if oMestre.oTable.RecordCount < 1 then   begin
     selectnext(Sender as TwinCOntrol,true,true);
     exit;
   end;

  dsDados := dsVariedade;
  EditeDados := EDiteVariedade;
end;

procedure TfrmCultura.DBGCavaloEnter(Sender: TObject);
begin
  dsDados := dsCavalo;
  EditeDados := EDiteCavalo;

end;

procedure TfrmCultura.DBGMestreEnter(Sender: TObject);
begin
   if oMestre.oTable.RecordCount < 1 then   begin
     selectnext(Sender as TwinCOntrol,true,true);
     exit;
   end;

  dsDados := dsMestre;
  EditeDados := EDiteMestre;

end;

procedure TfrmCultura.tsVariedadeEnter(Sender: TObject);
begin
selectnext(Sender as TwinCOntrol,true,true);
end;

procedure TfrmCultura.tsCavaloEnter(Sender: TObject);
begin
selectnext(Sender as TwinCOntrol,true,true);
end;

end.
