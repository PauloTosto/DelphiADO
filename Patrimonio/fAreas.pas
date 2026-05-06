unit fAreas;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
    Db, ExtCtrls, Grids, DBGrids, Buttons, QuickRpt,QRCtrls,  QRextra,
    StdCtrls,  ComCtrls, ToolWin, funcoes_edite,
  funcoes_imprime, DBCtrls, DBActns, ActnList, ImgList, funcoes_obj,
    variants, ntableAdo, system.JSON,

  ADODB, funcoes_server, DBXJSON,funcoes_uti,funcoes_conversao, System.Actions;
  //, Bde.DBTables;//funcoes;
 // nTable1,DbTables,

type
  TfrmArea = class(TForm)
    PnGrid: TPanel;
    DsAreas: TDataSource;
    DBGrid1: TDBGrid;
    Panel2: TPanel;
    Label5: TLabel;
    cbSetores: TComboBox;
    Label6: TLabel;
    cbCentro: TComboBox;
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
    ToolButton11: TToolButton;
    ToolButton12: TToolButton;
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
    Consulta: TDataSetInsert;
    Imprime: TDataSetInsert;
    sbTotArea: TStatusBar;
    Sair: TDataSetInsert;
    AREAS: TADODataSet;

    procedure cbSetoresEnter(Sender: TObject);
    procedure cbCentroEnter(Sender: TObject);
 {$ifndef QR}
    procedure DetalheAfterPrint(Sender: TQRCustomBand;
   BandPrinted: Boolean);
      procedure ImprimeExecute(Sender: TObject);
 {$endif}
    procedure cbSetoresChange(Sender: TObject);
    procedure cbCentroChange(Sender: TObject);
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
    procedure ConsultaExecute(Sender: TObject);
    procedure ConsultaUpdate(Sender: TObject);

    procedure ImprimeUpdate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure SairExecute(Sender: TObject);
    procedure Label5Click(Sender: TObject);
    procedure Label6Click(Sender: TObject);
    {procedure SairUpdate(Sender: TObject);
    procedure SairExecute(Sender: TObject);
    procedure ConsultarUpdate(Sender: TObject);}

  private
    { Private declarations }
    procedure FiltroArea(tsetor,tgleba:string);
    procedure MonteGrids;
    procedure MonteEdits;
    procedure tblQuaAreaSetText(Sender: TField;
      const Text: String);
   procedure Valide_QuaArea(Sender: TField);
   procedure COlocaTotalArea;
   procedure SetEdit_AtualTotal(Sender: TField; const Text: String);
   procedure Change_AtualTotal(Sender: TField);
   procedure tblAreaAfterCancel(DataSet: TDataSet);
   procedure tblAreaBeforeCancel(DataSet: TDataSet);
   procedure tblAreaBeforeDelete(DataSet: TDataSet);
    procedure tblAreaBeforePost(DataSet: TDataSet);



  public
    oAreas : TAdoFiltroEspecial;
    Edite : boolean;
    EditeArea : TArmeEdicao;
    oImprime : TObjImprime;
    { Public declarations }
  end;
   NovoObj = class(TObject)
    cod : string;
  end;
  procedure FuncaoSomaArea(var Campos:TStringCampos; oTable : TDataSet; geral : boolean);
  procedure IndFuncaoSomaArea(var Campos:TStringCampos; nome_field: string; valor : double;sinal:boolean;geral : boolean);
const

QUA_A = 0;
//Nomequa_A = 1;
HA_A = 1;
AIR_A = 2;
CENT_A = 3;


TAMQUA = 3;

var
  frmArea: TfrmArea;

implementation
uses u_dmadofinan;//dmtrabalho;
{$R *.DFM}

procedure TfrmArea.cbSetoresEnter(Sender: TObject);
var
guarde : NovoObj;
begin
cbCentro.Items.Clear;
cbCentro.Text := '';
with Sender as TComboBox do
begin
   if (Items.Count > 0) then EXIT;
   dmadofinan.AtualQuery('SETORES');
   with dmadofinan.qrsetores do begin
     first;
     while not eof do
     begin
       {if (fieldbyName('FIM').AsDateTime > strtodate('01/01/1900')) then
       begin
         next;
         continue;
       end;
       if (fielSC').isnull) then
       begin
         next;
         continue;
       end;}
       guarde := NovoObj.Create;
       guarde.Cod := fieldbyName('COD').AsString;
       Items.AddObject(fieldbyName('COD').AsString+' ' + fieldbyName('DESCRI').asString,guarde);
       next;
     end;
   end;
end;


end;

procedure TfrmArea.cbCentroEnter(Sender: TObject);
var
guarde : NovoObj;
tsetor : string;

begin
if cbSetores.ItemIndex = -1 then
begin
   exit;
end;
dmadofinan.AtualQuery('GLEBAS');
with Sender as TComboBox do
begin
   if (Items.Count > 0) then EXIT;
   guarde := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]);
   tsetor := guarde.cod;
   dmadofinan.QrGlebas.Filter := '(SETOR = '''+tsetor+''') AND (FIM  < #01/01/1990#)';
   try
   dmadofinan.QrGlebas.Filtered := true;
   with dmadofinan.QrGlebas do
   begin
     while (not eof)   do
     begin
       guarde := NovoObj.Create;
       guarde.cod := fieldbyName('COD').AsString;
       Items.AddObject(fieldbyName('COD').AsString+' ' + fieldbyName('DESCRI').asString,guarde);
       next;
     end;
   end;
   finally
    dmadofinan.QrGlebas.Filtered := false;
   end;

end;
end;
 {$ifndef QR}
procedure TfrmArea.DetalheAfterPrint(Sender: TQRCustomBand;
  BandPrinted: Boolean);
var
nIdx : integer;
begin
if bandPrinted = true then
with Sender as TQRCustomBand do
begin
   if color = clwhite then
   begin
    Color := TCOLOR(cl3DLight or $20000000); //cl3DLight;
    for nIdx := 0 to ControlCount -1 do
    if Controls[nIdx] is TQRExpr then
    begin
       with  Controls[nIdx] as TQRExpr do
       begin
         Color := TCOLOR(cl3DLight  or $20000000);//TCOLOR($7E7E7E);//cl3DLight;
       end;
    end;
   end
   else
   begin
    Color := clWhite;
    for nIdx := 0 to ControlCount -1 do
    if Controls[nIdx] is TQRExpr then
    begin
       with  Controls[nIdx] as TQRExpr do
       begin
         Color := clWhite;
       end;
    end;
   end;
end;
end;
{$endif}

procedure TfrmArea.cbSetoresChange(Sender: TObject);
begin
cbCentro.Items.Clear;
cbCentro.Refresh;
pnGrid.Visible := false;
edite := false;

end;

procedure TfrmArea.cbCentroChange(Sender: TObject);
begin
pnGrid.Visible:= false;
edite := false;
end;

procedure TfrmArea.FormClose(Sender: TObject; var Action: TCloseAction);
begin
Action := CAFREE;
end;

procedure TfrmArea.FormCreate(Sender: TObject);
begin

  //AREASNomeQuadra.LookupDataSet := quadraslockup;

  oImprime := TObjImprime.Create;
  edite := false;
 { tblArea.DataBaseName := dmTrab.tblAreas.DataBaseName;
  tblArea.TableName := dmTrab.tblAreas.TableName;
  tblArea.FieldDefs.Assign(dmTrab.tblAreas.FieldDefs);
  tblArea.indexDefs.Assign(dmTrab.tblAreas.IndexDefs);
  tblArea.indexFiles.Assign(dmTrab.tblAreas.IndexFiles);}

  oAreas := TAdoFiltroEspecial.create(self);
  Areas := DevolveQuery('select * from areas where id = null',dmadofinan.PATH_TRABALHO,'',Areas);

  with oAreas do
  begin
   oTable := AREAS;// 'TabArea';
//   oTable.Aclone(TTable1(tblArea));
   dsAreas.DataSet := oTable;
  // ListRecord.Clear;
  // normal := false;
  oTable.BeforePost := tblAreaBeforePost;
   oTable.BeforeDelete := tblAreaBeforeDelete;


   oTable.BeforeCancel := tblAreaBeforeCancel;
   oTable.AfterCancel := tblAreaAfterCancel;
  end;

 EditeArea := TArmeEdicao.Create(self,DBGrid1);
 pnGrid.Visible := false;

// dsAreas.Dataset.active := true;
 with oAreas do
 begin
    DBGrid  := DBGrid1;
    sbTotal := sbTotArea;
 end;
  oAreas.DbGrid.DataSource := dsAreas;

 //dbGrid1.DataSource := dsAreas;
// dsDados:= dsAreas;

//oAreas.oTable.Active := true;
 pnGrid.visible := false;
  MonteGrids;
 oAreas.ConfigureDBGrid;
 oAreas.DbGrid.Width := oAreas.DbGrid.Width + 50;
//oAreas.oTable.Active := false;



 // tblLocalQuadra.Active := true;
end;

procedure TfrmArea.FormDestroy(Sender: TObject);
begin
oImprime.Destroy;
EditeArea.Destroy;
//oAreas.otable.active := false;
oAreas.Destroy;
//tblLocalQuadra.Active := false;
end;


procedure TfrmArea.FiltroArea(tsetor,tgleba:string);

var

i : integer;
pesqgleba : string;

bMark :TBookMark;
begin
 with oAreas do
 begin
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;

 if (tgleba <> '') then
 begin
     AREAS := DevolveQuery('SELECT * FROM AREAS WHERE '+
          ' EXISTS (SELECT  quadras.qua FROM QUADRAS WHERE (quadras.qua = areas.qua) AND '+
                  '(QUADRAS.GLeba = '''+tgleba+''') AND '+
         ' (DTOS(INICIO) <= '''+ formatDateTime('yyyymmdd',date)+ ''') AND '+
          ' ((DTOS(FIM) >= '''+ formatDateTime('yyyymmdd',date)+ ''' ) '+
          '  '+ ' OR  (DTOS(FIM) = ''''))           )'+

             'ORDER BY Areas.QUA ',dmadofinan.PATH_TRABALHO,'',AREAS);
 end
 else
 if (tsetor <> '') then
 begin
     AREAS := DevolveQuery('SELECT * FROM AREAS WHERE '+
             ' EXISTS (SELECT  quadras.qua FROM QUADRAS WHERE (quadras.qua = areas.qua) AND '+
                  '(QUADRAS.SETOR = '''+tsetor+''') AND '+
         ' (DTOS(INICIO) <= '''+ formatDateTime('yyyymmdd',date)+ ''') AND '+
          ' ((DTOS(FIM) >= '''+ formatDateTime('yyyymmdd',date)+ ''' ) '+
          '  '+ ' OR  (DTOS(FIM) = ''''))           )'+
             'ORDER BY QUA ',dmadofinan.PATH_TRABALHO,'',AREAS);
 end;

 with AREAS do
 begin
   first;
   while not(Eof = true)  do
   begin
     FuncaoSomaArea(oAreas.Campos,Areas,true);
     next;
   end;
end;


 with oAreas do
 begin
    oTable.EnableControls;

 end;


end;

procedure TfrmArea.MonteGrids;
begin
  with oAreas do
  begin
    Campos.Clear;
    Campos.AddValores('QUA','Quadra',8,false,0);
  //   Campos.AddValores('NomeQuadra','Descrição',30,false,0);
    Campos.AddValores('HA','Ha' ,8,true,0);
    Campos.AddValores('AIR','Air' ,8,true,0);
    Campos.AddValores('CENT','Cent' ,8,true,0);
  end;
end;

procedure TFrmArea.MonteEdits;
begin

  with EditeArea do
  begin
     clear;
     Add('');

     Cabecalho[Count-1,0] := DBGrid1.Columns[QUA_A].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[QUA_A]);
      with OEdite[Count-1,0] as TDBEdit do
      begin
        Field.onValidate := Valide_QuaArea;
        Field.onSetTExt := tblQuaAreaSetText;
        with Field as TStringField do
        begin
           EditMask := '999';
        end;
      end;

     Add('');
     Cabecalho[Count-1,0] := DBGrid1.Columns[HA_A].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[HA_A]);
     with OEdite[Count-1,0] as TDBEdit do
     begin
        with Field as TBCDField do
        begin
           EditFormat := '###0';
           DisplayFormat := '###0';
        end;
        Field.onSetText := SetEdit_AtualTotal;
        Field.onChange := Change_AtualTotal;
      end;

     Cabecalho[Count-1,1] := DBGrid1.Columns[AIR_A].Title.caption;
     OEdite[Count-1,1] := CrieDBEDit(DBGrid1.Columns[AIR_A]);
     with OEdite[Count-1,1] as TDBEdit do
     begin
        with Field as TBCDField do
        begin
           EditFormat := '#0';
           DisplayFormat := '#0';
        end;
        Field.onSetText := SetEdit_AtualTotal;
        Field.onChange := Change_AtualTotal;
      end;

     Cabecalho[Count-1,2] := DBGrid1.Columns[CENT_A].Title.caption;
     OEdite[Count-1,2] := CrieDBEDit(DBGrid1.Columns[CENT_A]);
     with OEdite[Count-1,2] as TDBEdit do
     begin
        with Field as TBCDField do
        begin
           EditFormat := '#0';
           DisplayFormat := '#0';
        end;
        Field.onSetText := SetEdit_AtualTotal;
        Field.onChange := Change_AtualTotal;
      end;



      ArmeEdicao;
   end;
end;


procedure TFrmArea.Valide_QuaArea(Sender: TField);

function ExisteQuadra(tqua,tsetor,tgleba:string):Boolean;
var
    arrayjson : TJSonArray;
begin
result := false;

   arrayjson := GenericoPesquisaCampo('Select QUA,GLEBA FROM QUADRAS WHERE (QUA = '''+
                                   tqua+''') AND (alltrim(dtos(FIM)) = '''')',
             DmAdofinan.PATH_TRABALHO);
   if (arrayjson.Size = 0) then
       result := false
   else
       result := true;
   if not result then exit;
   if (tgleba <> '') and (tgleba <> arrayjson.Get(1).Value) then
   begin
     result := false;
     exit;
   end;
   if (tsetor <> '') and (tsetor <> SetorAtual(arrayjson.Get(1).Value)) then
   begin
     result := false;
   end;
end;
function EmissorExiste(tcampo:string):Boolean;
var
BMark : TBookMark;
tindexName : string;
tativo : boolean;
arrayjson : TJSonArray;

begin
result := false;

   arrayjson := GenericoPesquisaCampo('Select QUA FROM AREAS WHERE (QUA = '''+
                                   tcampo+''') ',
             DmAdofinan.PATH_TRABALHO);
   if (arrayjson.Size = 0) then
       result := false
   else
       result := true;


end;
var
tsetor, tgleba, pesqgleba : string;
begin
tsetor := '';
if (cbSetores.ItemIndex > - 1)  then
  tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;
tgleba := '';
if (cbCentro.ItemIndex > - 1)  then
  tgleba := NovoObj(cbCentro.Items.Objects[cbCentro.ItemIndex]).cod;

  if not ExisteQuadra((Sender as TStringField).value,tsetor,tgleba) then
     raise EInvalidOp.CreateFmt('Quadra Não Existe',[]);


  with Sender as TStringField do
  begin

     if (DataSet.State in [dsInsert]) and (EmissorExiste(value) = true ) then
     begin
        raise EInvalidOp.CreateFmt('Quadra já Lançada',[]);
     end;

  end;

end;

procedure TFrmArea.tblQuaAreaSetText(Sender: TField;
  const Text: String);
begin
try
  (Sender as TStringField).value := ConvertaStr(Text,TAMQUA);
except
   raise;
end;

end;



procedure TFrmArea.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeArea <> nil) and (DsAreas <> nil) then  // pecando por excesso
  begin
      EditeArea.Edite;
      DsAreas.Edit;
  end;
end;




procedure TFrmArea.DataSetEdit1Update(Sender: TObject);
begin
 if (EditeArea <> nil) and (DsAreas <> nil) and (DsAreas.Dataset <> nil) and Edite  then
   (Sender as TAction).Enabled := DsAreas.DataSet.Active and DsAreas.DataSet.CanModify
        and not (DsAreas.DataSet.State in [dsEdit])
else
   (Sender as TAction).enabled := false;
end;

procedure TFrmArea.DataSetInsert1Execute(Sender: TObject);
begin

 if EditeArea <> nil then
 begin
      EditeArea.Inserte;
      DsAreas.Dataset.Insert;
 end;

end;

procedure TFrmArea.DataSetInsert1Update(Sender: TObject);
begin
if (EditeArea <> nil) and (DsAreas <> nil) and (DsAreas.Dataset <> nil) and edite then
   (Sender as TAction).Enabled := DsAreas.DataSet.Active and DsAreas.DataSet.CanModify
        and not (DsAreas.DataSet.State in [dsEdit,dsInsert])
else
   (Sender as TAction).enabled := false;
end;



procedure TFrmArea.DataSetDelete1Execute(Sender: TObject);
begin
  DsAreas.Dataset.delete;
end;

procedure TFrmArea.DataSetDelete1Update(Sender: TObject);
begin
 if (DsAreas <> nil)  and (DsAreas.Dataset <> nil) and Edite  then
    (Sender as TAction).Enabled := DsAreas.DataSet.Active and DsAreas.DataSet.CanModify
            and not (DsAreas.DataSet.Bof and DsAreas.DataSet.Eof)
            and not (DsAreas.DataSet.State in [dsEdit,dsInsert])
 else
    (Sender as TAction).enabled := false;


end;

procedure TFrmArea.DataSetPost1Execute(Sender: TObject);

begin

 if DsAreas.Dataset.State in [ dsInsert,dsEdit ] then
   try
     GraveRegistro(DsAreas.DataSet,dmadofinan.PATH_TRABALHO,DsAreas.DataSet.Name);
     DsAreas.Dataset.Post;
   except
     DsAreas.DataSet.Cancel;
    end
    else
        DsAreas.Dataset.Cancel;



end;

procedure TFrmArea.DataSetPost1Update(Sender: TObject);
begin
   if (EditeArea <> nil) and (DsAreas <> nil) and (DsAreas.Dataset <> nil) then
     (Sender as TAction).Enabled := DsAreas.DataSet.Active and DsAreas.DataSet.CanModify
        and  (DsAreas.DataSet.State in dsEditModes)
   else
     (Sender as TAction).enabled := false;
end;

procedure TFrmArea.DataSetCancel1Execute(Sender: TObject);
begin
  DsAreas.Dataset.Cancel;
end;


procedure TFrmArea.DataSetCancel1Update(Sender: TObject);
begin
 if (EditeArea <> nil) and (DsAreas <> nil) and (DsAreas.Dataset <> nil) then
   (Sender as TAction).Enabled := DsAreas.DataSet.Active and DsAreas.DataSet.CanModify
        and  (DsAreas.DataSet.State in dsEditModes)
else
   (Sender as TAction).enabled := false;

end;




procedure TfrmArea.ConsultaExecute(Sender: TObject);
var
tsetor, tgleba : string;
//ttotha, ttotair,ttotcent : integer;

begin

tsetor := '';
if (cbSetores.ItemIndex > - 1)  then
  tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;
tgleba := '';
if (cbCentro.ItemIndex > - 1)  then
  tgleba := NovoObj(cbCentro.Items.Objects[cbCentro.ItemIndex]).cod;


 oAreas.oTable.DisableControls;

 //if oAreas.Otable.Active = true then   oAreas.Otable.Active := false;





// oAreas.Otable.Active := true;


 FiltroArea(tsetor,tgleba);




 oAreas.oTable.EnableControls;
 dsAreas.DataSet.EnableControls;

 //dbGrid1.Visible := false;
// oAreas.DbGrid.DataSource := dsAreas;

 //dbGrid1.DataSource := dsAreas;
// dsDados:= dsAreas;

 pnGrid.visible := true;
// oAreas.ConfigureDBGrid;

 with dbGrid1 do
 begin
         if width > dbGrid1.parent.width then
            width := dbGrid1.parent.width - 12;
         Left :=  ((dbGrid1.parent.width - width) div 2) - 1;
 end;

 oAreas.Otable.First;
 oAreas.DbGrid.Refresh;


 MonteEdits;

 with EditeArea do
 begin
     EPanel.Parent := PnGrid.Parent;
     Top := PnGrid.top + 5 ;
     Left := PnGrid.Left + ((PnGrid.width - Epanel.width) div 2) - 1;
 end;
  ColocaTotalArea;
// EditeDados := EditeAreas;

  oAreas.DbGrid.SetFocus;
  Edite := true;


end;

procedure TfrmArea.ConsultaUpdate(Sender: TObject);
begin
if (EditeArea <> nil) and (EditeArea.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
   (Sender as TAction).enabled := true;

end;

 {$ifndef QR}
procedure TfrmArea.ImprimeExecute(Sender: TObject);
var
  aReport : TQuickRep;
  SomeFields: TStringList;

  nIdx, totLeft, acresc,totTop : integer;
  tsetor,tgleba,tempresa:string;
  ttotha, ttotair,ttotcent : double;
  Campo : TField;
  tchange,tValidate : TFieldNotifyEvent;
  tget : TFieldGetTextEvent;
  tset : TFieldSetTextEvent;
  teditmask : string;

begin

tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';
tsetor := '';
if (cbSetores.ItemIndex > - 1)  then
  tsetor := cbSetores.Items.Strings[cbSetores.ItemIndex];
tgleba := '';
if (cbCentro.ItemIndex > - 1)  then
  tgleba := cbCentro.Items.Strings[cbCentro.ItemIndex];


SomeFields := TStringList.Create;

SomeFields.clear;

{campo := oAreas.otable.FindField('QUA');
if campo <> nil then
begin
  tset :=campo.OnSetText;
  tget := campo.ongetText;
  tvalidate := campo.onValidate;
  tchange := campo.onChange;
  teditmask := campo.EditMask;
  campo.OnSetText := nil;
  campo.OnValidate := nil;
  campo.OnGetText := nil;
  campo.onchange := nil;
  campo.EditMask := '';
  //campo.FormatDisplay := '';
end;
 }

//oAreas.oTable.First;


//QrAreas.DisableControls;

oAreas.oTable.DisableControls;

begin
  for nIdx := 1 to DBGrid1.Columns.Count - 1 do
    SomeFields.Add(DBGrid1.Columns[nIdx].FieldName);
end;

  areport := nil;

  QRCreateList(TCustomQuickRep(aReport), self,oAreas.oTable, '', SomeFields);

  areport.Bands.HasTitle := false;
  areport.Bands.HasPageHeader := true;

 //  areport.Bands.PageHeaderBand.Height := 40;
  totTop := 0;
  with  TQRSysData(areport.Bands.PageHeaderBand.AddPrintable( TQRSysData)) do
  begin
      Data := qrsReportTitle;
      AlignToBand := true;
      Alignment := taCenter;
      text := 'Listagem Áreas Quadras';
      font.Style := [fsBold];
      left := 6;
      top := 0;
      totTop := top;
  end;
  with  TQRSysData(areport.Bands.PageHeaderBand.AddPrintable( TQRSysData)) do
  begin
      Data := qrsReportTitle;
      AlignToBand := true;
      Alignment := taLeftjustify;
      text := tempresa;
      left := 6;
      top := tottop + Height;
      totTop := top;
  end;
  tempresa := '';
  if tsetor <> '' then
     tempresa := tempresa +tsetor;
  if tgleba <> '' then
     tempresa := tempresa + ' - '+tgleba;
  if tempresa <> '' then
     with  TQRSysData(areport.Bands.PageHeaderBand.AddPrintable( TQRSysData)) do
     begin
          Data := qrsReportTitle;
          AlignToBand := true;
          Alignment := taLeftjustify;
          left := 6;
          text := tempresa;
          top := tottop+Height;
          totTop := top;
    end;
  with  TQRSysData(areport.Bands.PageHeaderBand.AddPrintable( TQRSysData)) do
  begin
      Data := qrsDateTime;
      AlignToBand := true;
      Alignment := taLeftjustify;
      left := 6;
      text := 'Emitido:';
      top := totTop+Height;
  end;
  areport.Bands.PageHeaderBand.Height := areport.Bands.PageHeaderBand.Height + tottop;
  totLeft := 6;
  for nIdx := 0 to areport.Bands.ColumnHeaderBand.ControlCount -1 do
    if  areport.Bands.ColumnHeaderBand.Controls[nIdx] is TQRCustomLabel then
    begin
       with  areport.Bands.ColumnHeaderBand.Controls[nIdx] as TQRCustomLabel do
       begin
         if (DbGrid1.Columns.Count  > nIdx) then
         begin
             top     := top + 3;
             caption := DbGrid1.Columns[nIDx+1].Title.Caption;
             Width   := DbGrid1.Columns[nIDx+1].Width;
             Left    := totLeft;
             totLeft := totLeft + width + 6;
             if frame.DrawBottom = true then
                frame.DrawBottom := false;
             if DbGrid1.Columns[nIdx+1].Field.DataType in [ftInteger,ftSmallInt,ftFloat]     then
                 alignment := tarightjustify
             else
                 alignment := taLeftjustify;

             if areport.Bands.ColumnHeaderBand.ControlCount -1 = nIDx then
                acresc := totLeft + width+6;

         end;
       end;
    end;





   totLeft := 6;

  // areport.Bands.DetailBand.AfterPrint :=DetalheAfterPrint;
   for nIdx := 0 to areport.Bands.DetailBand.ControlCount -1 do
    if areport.Bands.DetailBand.Controls[nIdx] is TQRExpr then
    begin
       with  areport.Bands.DetailBand.Controls[nIdx] as TQRExpr do
       begin
         if (DbGrid1.Columns.Count  > nIdx) then
         begin
             Width   := DbGrid1.Columns[nIDx+1].Width;
             top     := top + 3;
             Left    := totLeft;
             totLeft := totLeft + width + 6;
             if DbGrid1.Columns[nIdx+1].Field.DataType in [ftInteger,ftSmallInt,ftFloat]     then
                 alignment := tarightjustify
             else
                 alignment := taLeftjustify;
         end;
       end;
    end;
  //  areport.Bands.DetailBand.autosize := false;
    ttotcent := trunc(oAreas.Campos.Total[oAreas.Campos.IndexOf('CENT')]);   //   (QrtotAreas.fieldbyName('totCent').asInteger mod 100);
    ttotair  := trunc(oAreas.Campos.Total[oAreas.Campos.IndexOf('AIR')]); //QrtotAreas.fieldbyName('totAir').asInteger +
                //  (QrtotAreas.fieldbyName('totCent').asInteger div 100);
    ttotha   := trunc(oAreas.Campos.Total[oAreas.Campos.IndexOf('HA')]); //QrtotAreas.fieldbyName('totha').asInteger + (ttotair div 100);
  //  ttotair := (ttotair mod 100);

    nIDx := 0; // a ordem dos hect
    areport.Bands.HasSummary := true;
    with TQRLabel(areport.Bands.SummaryBand.AddPrintable(TQRLabel)) do
    begin
      caption := 'TOTAIS';
      left :=  areport.Bands.DetailBand.Controls[nIdx].Left;
      top :=  areport.Bands.DetailBand.Controls[nIdx].top;
      width :=  areport.Bands.DetailBand.Controls[nIdx].width;
      alignment := taleftjustify;
    end;

    nIDx := 1; // a ordem dos hect
    with TQRLabel(areport.Bands.SummaryBand.AddPrintable(TQRLabel)) do
    begin
      caption := floattostr(ttotha);
      left :=  areport.Bands.DetailBand.Controls[nIdx].Left;
      top :=  areport.Bands.DetailBand.Controls[nIdx].top;
      width :=  areport.Bands.DetailBand.Controls[nIdx].width;
      alignment := tarightjustify;
    end;
    nIDx := 2; // a ordem dos hect
    with TQRLABEL(areport.Bands.SummaryBand.AddPrintable(TQRLabel)) do
    begin
      caption := floattostr(ttotair);
      left :=  areport.Bands.DetailBand.Controls[nIdx].Left;
      top :=  areport.Bands.DetailBand.Controls[nIdx].top;
      width :=  areport.Bands.DetailBand.Controls[nIdx].width;
      alignment := tarightjustify;
    end;
    nIDx := 3; // a ordem dos hect
    with TQRLABEL(areport.Bands.SummaryBand.AddPrintable(TQRLabel)) do
    begin
      caption := floattostr(ttotcent);
      left :=  areport.Bands.DetailBand.Controls[nIdx].Left;
      top :=  areport.Bands.DetailBand.Controls[nIdx].top;
      width :=  areport.Bands.DetailBand.Controls[nIdx].width;
      alignment := tarightjustify;
    end;

    with  TQRShape(areport.Bands.ColumnHeaderBand.AddPrintable(TQRShape)) do //TQRShape(areport.Bands.ColumnHeaderBand.AddPrintable(TQRShape)) do
    begin
      left := 1;
      top :=  0;
      width := totleft;
      height := 1;
      shape := qrsHorLine;
      pen.width := 1;
      pen.Color := clBlack;
      pen.Style := psSolid;
    end;
    with  TQRShape(areport.Bands.ColumnHeaderBand.AddPrintable(TQRShape)) do //TQRShape(areport.Bands.ColumnHeaderBand.AddPrintable(TQRShape)) do
    begin
      left := 1;
      top :=  areport.Bands.ColumnHeaderBand.Height-3;
      width := totleft;
      height := 1;
      shape := qrsHorLine;
      pen.width := 1;
      pen.Color := clBlack;
      pen.Style := psSolid;
    end;
    with  TQRShape(areport.Bands.SummaryBand.AddPrintable(TQRShape)) do //TQRShape(areport.Bands.ColumnHeaderBand.AddPrintable(TQRShape)) do
    begin
      left := 1;
      top :=  0;
      width := totleft;
      height := 1;
      shape := qrsHorLine;
      pen.width := 1;
      pen.Color := clBlack;
      pen.Style := psSolid;
    end;
    with  TQRShape(areport.Bands.SummaryBand.AddPrintable(TQRShape)) do //TQRShape(areport.Bands.ColumnHeaderBand.AddPrintable(TQRShape)) do
    begin
      left := 1;
      top :=  areport.Bands.SummaryBand.Height-6;
      width := totleft;
      height := 1;
      shape := qrsHorLine;
      pen.width := 1;
      pen.Color := clBlack;
      pen.Style := psSolid;
    end;

  areport.Width := acresc+ areport.Bands.ColumnHeaderBand.Left;
  aReport.Preview;
  aReport.Free;
  SomeFields.Free;

oAreas.oTable.EnableControls;
{if campo <> nil then
begin
  campo.OnSetText := tset;
  campo.OnGetText := tget;
  campo.OnValidate := tvalidate;
  campo.onchange  := tchange;
  campo.EditMask := teditmask;
end;
DBGrid1.Columns[0].Visible := true;}

oAreas.oTable.First;
DbGrid1.Repaint;
//  QrAreas.EnableControls;


end;

{$endif}
procedure TfrmArea.ImprimeUpdate(Sender: TObject);
begin
 if not (PnGrid.Visible ) then
  begin
    (Sender as TAction).enabled := false
  end
  else
   (Sender as TAction).enabled := true;

end;

procedure TFrmArea.Change_AtualTotal(Sender: TField);
begin

  with Sender as TBCDField do
  begin

    if (oAreas.Campos.IndexOf(FieldName) <> -1) and
         oAreas.Campos.Soma[oAreas.Campos.IndexOf(FieldName)] then
         ColocaTotalArea;
  end;

end;

procedure TFrmArea.SetEdit_AtualTotal(Sender: TField; const Text: String);
var
tvalor : double;
begin
 try
   tvalor := checkstrtoint(text);
 except
   raise ERangeError.CreateFmt('Não é um número válido',[]);
 end;
 with Sender as TBCDField do
 begin
     IndFuncaoSomaArea(oAreas.Campos,FieldName,value,false,false);
     IndFuncaoSomaArea(oAreas.Campos,FieldName,tvalor,true,true);
     value := tvalor;
 end;

end;


procedure FuncaoSomaArea(var Campos:TStringCampos; oTable : TDataSet; geral : boolean);
var
i : integer;
begin
  for i := 0 to Campos.Count - 1 do
  begin
     if Campos.Soma[i] then
     begin
        if geral then
           Campos.Total[i]      := Campos.Total[i] + oTable.FieldbyName(Campos.Strings[i]).asFloat
        else
           Campos.Total[i]      := Campos.Total[i] - oTable.FieldbyName(Campos.Strings[i]).asFloat;
     end;
  end;
  if campos.Total[Campos.IndexOf('CENT')] > 99  then
  begin
     campos.Total[Campos.IndexOf('AIR')] := campos.Total[Campos.IndexOf('AIR')] +
            int(campos.Total[Campos.IndexOf('CENT')]/100);
     campos.Total[Campos.IndexOf('CENT')] := (trunc(campos.Total[Campos.IndexOf('CENT')]) mod 100);
  end;
  if campos.Total[Campos.IndexOf('AIR')] > 99  then
  begin
     campos.Total[Campos.IndexOf('HA')] := campos.Total[Campos.IndexOf('HA')] +
            int(campos.Total[Campos.IndexOf('AIR')]/100);
     campos.Total[Campos.IndexOf('AIR')] := (trunc(campos.Total[Campos.IndexOf('AIR')]) mod 100);
  end;



end;
procedure TfrmArea.COlocaTotalArea;
var
i : integer;
begin
WITH OAreas do
begin
sbTotal.Top := DBGrid.Top + DBGrid.Height + 2;
sbTotal.Left := 14 + DBGrid.Left;
for i := 0 to Campos.Count - 1 do
    if Campos.Soma[i] then
    begin
       if (i < sbTotal.Panels.Count) then
       begin
         sbTotal.Panels[i].text := trim(floattostrf(Campos.Total[i],ffnumber,6,0));
         if sbTotalGeral <> nil then
            sbTotalGeral.Panels[i].text := trim(floattostrf(Campos.TotalGeral[i],ffnumber,6,0));
       end;

    end;
end;
end;
procedure IndFuncaoSomaArea(var Campos:TStringCampos; nome_field: string; valor : double;sinal:boolean;geral:boolean );
var
i : integer;
begin
  i := Campos.Indexof(nome_field);
  if (i <> -1) and  Campos.Soma[i] then
     if sinal then
     begin
        Campos.Total[i] := Campos.Total[i] + valor;
        if geral then Campos.TotalGeral[i] := Campos.TotalGeral[i] + valor;
     end
     else
     begin
        Campos.Total[i] := Campos.Total[i] - valor;
        if geral then Campos.TotalGeral[i] := Campos.TotalGeral[i] - valor;
    end;
  if campos.Total[Campos.IndexOf('CENT')] > 99  then
  begin
     campos.Total[Campos.IndexOf('AIR')] := campos.Total[Campos.IndexOf('AIR')] +
            int(campos.Total[Campos.IndexOf('CENT')]/100);
     campos.Total[Campos.IndexOf('CENT')] := (trunc(campos.Total[Campos.IndexOf('CENT')]) mod 100);
//     campos.Total[Campos.IndexOf('CENT')] := int(frac(campos.Total[Campos.IndexOf('CENT')]/100)*100)
  end;
  if campos.Total[Campos.IndexOf('AIR')] > 99  then
  begin
     campos.Total[Campos.IndexOf('HA')] := campos.Total[Campos.IndexOf('HA')] +
            int(campos.Total[Campos.IndexOf('AIR')]/100);
     campos.Total[Campos.IndexOf('AIR')] := (trunc(campos.Total[Campos.IndexOf('AIR')]) mod 100);
  end;



end;

procedure TFrmArea.tblAreaAfterCancel(DataSet: TDataSet);
begin

 FuncaoSomaArea(oAreas.Campos,DataSet,true);


end;

procedure TFrmArea.tblAreaBeforeCancel(DataSet: TDataSet);
begin
 if DataSet.state in [dsInsert] then
    DataSet.AfterCancel := nil
 else
    DataSet.AfterCancel := tblAreaAfterCancel;
  FuncaoSomaArea(oAreas.Campos,DataSet,false);

end;

procedure TFrmArea.tblAreaBeforeDelete(DataSet: TDataSet);
begin
  if not(MessageDlg('Deleta?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;

  FuncaoSomaArea(oAreas.Campos,DataSet,false);
  DeleteRegistro(DataSet,dmadofinan.PATH_TRABALHO,'AREAS');

end;


procedure TfrmArea.tblAreaBeforePost(DataSet: TDataSet);
begin
  if not(MessageDlg('Edita?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;

 // FuncaoSomaArea(oAreas.Campos,DataSet,false);
  GraveRegistro(DataSet,dmadofinan.PATH_TRABALHO,'AREAS');

end;

procedure TfrmArea.SairExecute(Sender: TObject);
begin
Close;
end;

procedure TfrmArea.Label5Click(Sender: TObject);
begin
CbSetores.SetFocus;
end;

procedure TfrmArea.Label6Click(Sender: TObject);
begin
cbCentro.SetFocus;
end;

end.
