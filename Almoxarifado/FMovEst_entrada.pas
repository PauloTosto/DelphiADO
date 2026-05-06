unit FMovEst_Entrada;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  uFormPad, Db,  ExtCtrls, StdCtrls, DBCtrls, Grids, DBGrids,
  ComCtrls, ToolWin, Menus, ImgList, DBActns, ActnList,
    funcoes_hist,UFUNCOES,
  Mask, NumEdit, funcoes_obj, funcoes_prev,  Funcoes_Edite, Buttons,funcoes_conversao,
   System.Actions,funcoes_server, System.ImageList;
//  Bde.DBTables;


type
  TFrmMovEst_entrada = class(TFrmPadrao1)
    DataSource1: TDataSource;
    ImageList2: TImageList;
    MainMenu1: TMainMenu;
    MenuItem1: TMenuItem;
    MenuItem2: TMenuItem;
    MenuItem3: TMenuItem;
    MenuItem4: TMenuItem;
    MenuItem5: TMenuItem;
    MenuItem6: TMenuItem;
    MenuItem7: TMenuItem;
    MenuItem8: TMenuItem;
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
    pgGeral: TPageControl;
    tsMestre: TTabSheet;
    sbPagarGeral: TStatusBar;
    GroupBox3: TGroupBox;
    DBGMovEst: TDBGrid;
    DataSource2: TDataSource;
    //QrServico: TQuery;
    Consulta: TDataSetInsert;
    Sair: TDataSetInsert;
    DBCBItemsMat: TDBComboBox;
    DBCBDeposito: TDBComboBox;
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure SairExecute(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
    procedure ConsultaExecute(Sender: TObject);
    procedure ConsultaUpdate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure Valide_Periodo(Sender: TField);
    procedure tblCoopCodCodSetText(Sender: TField; const Text: String);

    procedure FormActivate(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);




  private
    procedure MonteEdits;

    procedure tblMovEstCodSetText(Sender: TField;
         const Text: String);
      procedure tblMovEstCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);



    procedure tblMovEstDepositoSetText(Sender: TField;
         const Text: String);
    procedure tblSetorSetText(Sender: TField;  const Text: String);
    procedure tblGlebaSetText(Sender: TField;  const Text: String);
    procedure tblQuadraSetText(Sender: TField;  const Text: String);

    { Private declarations }
  public
    { Public declarations }
   EditeMovEst: TArmeEdicao;
    Recomece : Boolean;


  end;
   TObjDoc = class(TObject)
    tDoc : string;
    tunid : string;
    ttp   : string;
    ttipo   : string;
    tprod   : string;
  end;


// número dos campos pela ordem que aparece no dbgrid ( definido no Filtro pra q as somas antecipdas tenham efeito )
const
  // mestre
  Setor_CadEst = 0;
  Gleba_CadEst = 1;
  Modelo_CadEst = 2;
  Servico_CadEst = 3;
  Deposito_CadEst  = 4;


  //MovEst
  Data_MovEst = 0;
  Forn_MovEst = 1;
  Cod_movEst = 2;
  Unid_movEst = 3;
  Quant_MovEst = 4;
  Valor_MovEst = 4;


  DATA_Est = 0;
  Items_Est = 1;
  Quant_Est = 2;
  valor_Est = 3;
  Deposito_Est = 4;

  Setor_Est = 5;
  Gleba_Est = 6;
  Modelo_Est = 7;
  Servico_Est = 8;

  Doc_Est = 9;




  TAM_SETOR = 2;
  TAM_GLEBA = 4;
  TAM_QUADRA = 3;



var
  FrmMovEst_entrada: TFrmMovEst_entrada;

implementation

uses  FFiltroEstMov_entrada,U_dmadofinan;//, DmTrabalho; //FfiltroAssoc, dmfinanc,

{$R *.DFM}
procedure TFrmMovEst_entrada.FormCreate(Sender: TObject);
var
ind1,colunas,linhas : integer;
ponto : Tpoint;
objguarde : TObjDoc;
campo : TField;
i : integer;
begin

EditeMovEst := TArmeEdicao.Create(self,DBGMovEst);


with FrmFiltroEstMov_Entrada.oEstMov do
begin
  DBGrid  := DBGMovEst;

end;


recomece := true;


with dbCBItemsMat do
begin
 Sorted := true;
 DataSource := FrmFiltroEstMOv_ENTRADA.DsMovEst;
 DataField := 'COD';
 CharCase := ecuppercase;
 Field.onSetText := tblMovEstCODSetText;
 Field.onGetText := tblMovEstCODGetText;
end;


dmadofinan.AtualQuery('CADEST');


 with  dmadofinan.qrCadMat do
begin
 // if active = false then active := true;
  First;
  dbCbItemsMat.Items.Clear;
  while not eof do
  begin
     objGuarde := TObjDoc.Create;
     objGuarde.tdoc := fieldbyName('COD').asString;
     dbCbItemsMat.Items.AddObject(fieldbyName('DESCR').asString,OBJguarde);
     next;
   end;
//   Active := false;
end;

with dbCBDeposito do
begin
 Sorted := true;
 DataSource := FrmFiltroEstMOv_ENTRADA.DsMovEst;
 DataField := 'DEPOSITO';
 CharCase := ecuppercase;
 Field.onSetText := tblMovEstDepositoSetText;
end;
dmadofinan.AtualQuery('ARMAZEM');
with  dmadofinan.QrDeposito do
begin
  First;
  dbCbDeposito.Items.Clear;
  while not eof do
  begin
     objGuarde := TObjDoc.Create;
     objGuarde.tdoc := fieldbyName('COD').asString;
     dbCbDeposito.Items.AddObject(fieldbyName('COD').asString,OBJguarde);
     next;
   end;
end;

  inherited;

end;


procedure TFrmMovEst_entrada.FormActivate(Sender: TObject);
begin

if recomece = true then
begin
   // por ter deletado a tabprov 'e necessario repetir
 {  with dbCbServicos do
   begin
    DataSource := frmFiltroEstMOv.dsCadEst;
    DataField := 'CODSER';
    Field.onSetText := tblServicoCodSerSetText;
   end;

   with dbCbModelo do
   begin
     DataSource := FrmFiltroEstMov.dsCadEst;
     DataField := 'NUM_MOD';
     Field.onSetText := tblModeloCodSetText;
   end;


   with dbCbSetores do
   begin

     DataSource := frmFiltroEstMOv.dsCadEst;
     DataField := 'SETOR';
     Field.onSetText := tblSetorSetText;

   end;

   with dbCbGlebas do
   begin
      DataSource := FrmFiltroEstMOv.dsCadEst;
      DataField := 'Gleba';
      Field.onSetText := tblGlebaSetText;
   end;
   with dbCBDeposito do
   begin
     DataSource := FrmFiltroEstMOv.DscADEst;
     DataField := 'DEPOSITO';
     Field.onSetText := tblMovEstDepositoSetText;
   end;

  }

   PgGeral.Visible := false;
   with FrmFiltroEstMov_eNTRADA do
   begin

    //  oCadEst.DbGrid.DataSource := frmFiltroestmov.dsCadest;
    //  DBGmestre.DataSource := frmFiltroestmov.dsCadest;

      oEstMOv.DbGrid.DataSource := frmFiltroEstmov_ENTRADA.dsMovEst;
      DBGMovEst.DataSource := frmFiltroEstmov_ENTRADA.dsMovEst;

      dsDados:= frmFiltroEstmov_ENTRADA.dsMovEst;//frmFiltroEstmov.dsCadEst;

     // oCadEst.ConfigureDBGrid;
      oEstMov.ConfigureDBGrid;

     { with DBGMestre do
      begin
         Left :=  ((DBGMestre.parent.width - width) div 2) - 1;
      end;}

      with DBGMovEst do
      begin
         Left :=  ((DBGMovEst.parent.width - width) div 2) - 1;
      end;




      with oEstMov do
      begin
        Otable.First;
        DbGrid.Refresh;
      // ColocaTotal;
      end;
      with oEstMov.oTable do
      begin
        with FieldbyName('QUANT') as TBCDField do
        begin
          EditFormat := '#,###,##0.00';
          DisplayFormat := '#,###,##0.00';
        end;
        with FieldbyName('PUNIT') as TBCDField do
        begin
          EditFormat := '#,###,##0.00000';
          DisplayFormat := '#,###,##0.00000';
        end;
        with FieldbyName('forn') as TStringField do
          EditMask := '999;1; ';
      end;

      // oCadEst.ColocaTotal;
      // oEstMov.ColocaTotal;


   end;

   MonteEdits;

{   with EditeMestre do
   begin
       EPanel.Parent := PnEditar.Parent;
       Top := PnEditar.top + 5 ;
       Left := PnEditar.Left + ((PnEditar.width - Epanel.width) div 2) - 1;
   end;}
   with EditeMovEst do
   begin
       EPanel.Parent := GroupBox3.Parent;
       Top := GroupBox3.top + 5 ;
       Left := GroupBox3.Left + ((GroupBox3.width - Epanel.width) div 2) - 1;
   end;


    //Recomece := false;

    PgGeraL.Visible := true;
    PgGeral.ActivePage := tsMestre;
    dbgmovest.SetFocus;

    EditeDados := EditemOVeST;
    recomece := false;

  end;

end;





procedure TFrmMovEst_entrada.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  if not (dsDados.DataSet.state in [dsBrowse]) then
     abort;
  inherited;


end;


procedure TFrmMovEst_entrada.SairUpdate(Sender: TObject);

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




procedure TFrmMovEst_entrada.ConsultaExecute(Sender: TObject);
begin
  if not (dsDados.DataSet.state in [dsBrowse]) then    exit;
  if (EditeDados <> nil) and EditeDados.Focused then EditeDados.Close;
  FrmFiltroEstMov_ENTRADA.Show;

end;


procedure TFrmMovEst_entrada.ConsultaUpdate(Sender: TObject);
begin
if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
   (Sender as TAction).enabled := true;
end;





procedure TFrmMovEst_entrada.SairExecute(Sender: TObject);
begin
Close;
end;



procedure TFrmMovEst_entrada.FormDestroy(Sender: TObject);
begin
  inherited;
//  EditeMestre.Free;
  EditeMovEst.Free;
end;


procedure TFrmMovEst_entrada.MonteEdits;
begin


   with EditeMovEst do
   begin
     Clear;
     Add('');
     Cabecalho[Count-1,0] := DBGMovEst.Columns[DATA_MovEst].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGMovEst.Columns[DATA_MovEst]);




    end;

    EditeMovEst.ArmeEdicao;

end;


{
procedure TFrmMovEst_entrada.Valide_CodAssoc(Sender: TField);
function EmissorExiste(tcampo:string;regAnt:LongInt):Boolean;
var
BMark : TBookMark;
tindexName : string;
tativo : boolean;
begin
result := false;
  try
     with dmtrab.tblCoopCad do
     begin
       tativo := Active;
       if Active = false then Active := true;
       BMark := GetBookmark;
       tindexname := IndexName;
       IndexName := 'ICOO1';
       IndexDefs.Update;
       setkey;
       fieldbyName('COD').asString := tcampo;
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

end;


begin
  with Sender as TStringField do
  begin
     if value = '' then begin
        raise EInvalidOp.CreateFmt('Codigo é necessário',[]);
        exit;
     end;

     if (DataSet.State in [dsInsert,dsEdit]) and (EmissorExiste(value,(DataSet as TTable1).recno) = true ) then
     begin
        raise EInvalidOp.CreateFmt('Codigo já Existe',[]);
     end;
  end;

end;
 }
procedure TFrmMovEst_entrada.Valide_Periodo(Sender: TField);


begin
  with Sender as TDateTimeField do
  begin
     if (DataSet.State in [dsInsert,dsEdit]) and
        not((value >= FrmFiltroEstMov_ENTRADA.DtData1.Date) and
           (value <= FrmFiltroEstMov_ENTRADA.Dtdata2.Date)) then
     begin
        raise EInvalidOp.CreateFmt('Data Fora do Periodo Selecionado',[]);
     end;
  end;

end;




procedure TFrmMovEst_entrada.tblCoopCodCodSetText(Sender: TField; const Text: String);
begin
try
  (Sender as TStringField).value := ConvertaStr(Text,4);
except
   raise;
end;
end;



procedure TFrmMovEst_entrada.tblMovEstCodSetText(Sender: TField;
  const Text: String);
begin
   if DBCBItemsMat.Items.IndexOf(Text) <> -1 then
     (Sender as TStringField).value := TObjDoc(DBCBItemsMat.Items.Objects[DBCBItemsMat.Items.IndexOf(Text)]).tdoc
  else
     (Sender as TStringField).value := text;

end;

procedure TFrmMovEst_entrada.tblMovEstCodGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
begin
     text := (Sender as TStringField).value + ' ' +EstoqueDesc((Sender as TStringField).value)
end;

procedure TFrmMovEst_entrada.tblMovEstDepositoSetText(Sender: TField;
  const Text: String);
begin
   if DBCBDeposito.Items.IndexOf(Text) <> -1 then
     (Sender as TStringField).value := TObjDoc(DBCBDeposito.Items.Objects[DBCBDeposito.Items.IndexOf(Text)]).tdoc
  else
     (Sender as TStringField).value := text;

end;



procedure TFrmMovEst_entrada.tblSetorSetText(Sender: TField;
  const Text: String);
begin
  if text <> '' then
     TStringField(Sender).value := copy(text,1,TAM_SETOR)
  else
     TStringField(Sender).value  := '';
end;


procedure TFrmMovEst_entrada.tblGLEBASetText(Sender: TField;
  const Text: String);
begin
  if text <> '' then
     TStringField(Sender).value := copy(text,1,TAM_GLEBA)
  else
     TStringField(Sender).value  := '';
end;





procedure TFrmMovEst_entrada.tblQuadraSetText(Sender: TField;
  const Text: String);
begin
  if text <> '' then
     TStringField(Sender).value := copy(text,1,TAM_QUADRA)
   else
     TStringField(Sender).value  := '';
end;



procedure TFrmMovEst_entrada.DataSetDelete1Update(Sender: TObject);
begin
  if (dsDados <> nil) and (dsDados.Dataset <> nil) and (uppercase(DsDados.DataSet.Name) = 'ADOMOVEST') then
  begin
     (Sender as TAction).enabled := false;
  end
  else
    inherited;


end;



end.
