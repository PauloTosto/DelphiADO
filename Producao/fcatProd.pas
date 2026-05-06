unit fcatProd;

interface

uses
 Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  UformPad2, Menus, ImgList, DBActns, ActnList, Db, ComCtrls, ToolWin,
  NumEdit, StdCtrls, Mask, Buttons, ExtCtrls, Grids, DBGrids, funcoes_obj,
   funcoesfiltro, funcoes_check,  ufuncoes, funcoes_hist, //dbfuncoes,
     funcoes,fPadraoOk, //funcoes_trab,
    Funcoes_Edite,DBCtrls, funcoes_prev, funcoes_imprime,
    AdoDb,funcoes_server,ntableado,DBXJSON,
  System.Json, System.Actions,funcoes_conversao ;


type
  TfrmCAtProd = class(TForm)
    ActionList1: TActionList;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    Consulta: TDataSetInsert;
    Sair: TDataSetInsert;
    ImageList1: TImageList;
    dsDados: TDataSource;
    pnEdite: TPanel;
    pngrid: TPanel;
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
    DBGMestre: TDBGrid;
    Imprime: TDataSetInsert;
    ADOCatProd: TADODataSet;
    ADOCatProdid: TIntegerField;
    ADOCatProdcod: TStringField;
    ADOCatProddesc: TStringField;
    ADOCatProdnatura: TStringField;
    ADOCatProdunid_bene: TStringField;
    ADOCatProdequacao: TStringField;
    ADOCatProdparceria: TBCDField;
    ADOCatProdreinvest: TBCDField;
    ADOCatProdconversao: TBCDField;
    ADOCatProddatatual: TDateField;
    ADOCatProdequant: TBCDField;
    ADOCatProdevalor: TBCDField;
    ADOCatProdunid_part: TStringField;
    ADOCatProdunid_fisc: TStringField;
    ADOCatProdunid_emb: TStringField;
    ADOCatProdobs_fiscal: TStringField;
    ADOCatProddesc_fisc: TStringField;
    ADOCatProdst_fisc: TStringField;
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

  private

    { Private declarations }
  public
    EditeMestre, EditeDados :  TArmeEdicao;

    oMestre : TAdoFiltroEspecial;
    oImprime : TObjImprime;
    procedure FiltroMestre;
    procedure MonteGrids;
    procedure MonteEdits;

    { Public declarations }
  end;
const
    COD_a = 0;
    DESC_a = 1;
    NATURA_a = 2;
    UNID_BENE_a = 3;
    CONVERSAO_a = 4;
    PARCERIA_a = 5;
    INVESTIMENTO_A = 6;
    UNID_PART_A = 7;
    CODFISC_A = 8;


var
  frmCAtProd: TfrmCAtProd;

implementation

uses u_dmadofinan;//DmTrabalho, fAvulso;

{$R *.DFM}

procedure TfrmCatProd.FormCreate(Sender: TObject);
begin
  oImprime := TObjImprime.Create;

  oMestre := TAdoFiltroEspecial.create(self);



   adoCatProd := DevolveQuery('SELECT * FROM CATPROD ORDER BY COD',dmadofinan.PATH_TRABALHO,'',adoCatProd);
  with oMestre do
  begin
   oTable := adoCatProd;
   oTable.Name := 'TabCatProd';
   dsdados.DataSet := oTable;
  oTable.BeforePost := tblAssocBeforePost;
  oTable.BeforeDelete := tblAssocBeforeDelete;

  oTable.OnNewRecord := tblDivsOnNewRecord;
  end;

 EditeMestre := TArmeEdicao.Create(self,DBGMestre);

 DBGMestre.Visible := false;
 omestre.DbGrid := DBGMestre;
 oMestre.oTable.DisableControls;

// if oMestre.Otable.Active = true then   oMestre.Otable.Active := false;


 MonteGrids;

// oMestre.Otable.Active := true;
 FiltroMestre;

 oMestre.oTable.EnableControls;
 dsdados.DataSet.EnableControls;

 DBGMestre.Visible := false;
 Omestre.DbGrid.DataSource := dsdados;

 DBGmestre.DataSource := dsdados;
 dsdados.dataset.Active := true;


 oMestre.ConfigureDBGrid;


 MonteEdits;



 with DBGMestre do
 begin
         if width > DBGMestre.parent.width then
            width := DBGMestre.parent.width - 12;
         Left :=  ((DBGMestre.parent.width - width) div 2) - 1;
 end;

 omestre.Otable.First;
 oMestre.DbGrid.Refresh;
//      oMestre.ColocaTotal;


 with EditeMestre do
 begin
     EPanel.Parent := PnEdite.Parent;
     Top := PnEdite.top + 5 ;
     Left := PnEdite.Left + ((PnEdite.width - Epanel.width) div 2) - 1;
 end;


 DBGMestre.visible := true;
//  oMestre.DbGrid.SetFocus;
  EditeDados := EditeMestre;

end;


procedure TfrmCAtProd.FormDestroy(Sender: TObject);
begin
  oImprime.destroy;
  EditeMestre.Destroy;
  oMestre.Destroy;
  inherited;
end;



procedure TfrmCatProd.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsDados <> nil) then  // pecando por excesso
  begin
    EditeDados.Edite;
    dsDados.Edit;
  end;
end;

procedure TfrmCatProd.DataSetEdit1Update(Sender: TObject);
begin
 if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
   (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
        and not (dsDados.DataSet.State in [dsEdit])
else
   (Sender as TAction).enabled := false;
end;

procedure TfrmCatProd.DataSetInsert1Execute(Sender: TObject);
begin

 if EditeDados <> nil then
 begin
    EditeDados.Inserte;
    dsDados.Dataset.Insert;
 end;

end;

procedure TfrmCatProd.DataSetInsert1Update(Sender: TObject);
begin
if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
   (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
else
   (Sender as TAction).enabled := false;
end;



procedure TfrmCatProd.DataSetDelete1Execute(Sender: TObject);
begin
  dsDados.Dataset.delete;
end;

procedure TfrmCatProd.DataSetDelete1Update(Sender: TObject);
begin
 if (dsDados <> nil)  and (dsDados.Dataset <> nil) then
    (Sender as TAction).Enabled := (dsDados.DataSet.Active and dsDados.DataSet.CanModify
            and not (dsDados.DataSet.Bof and dsDados.DataSet.Eof))
 else
    (Sender as TAction).enabled := false;


end;

procedure TfrmCatProd.DataSetPost1Execute(Sender: TObject);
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

procedure TfrmCatProd.DataSetPost1Update(Sender: TObject);
begin
   if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
     (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
        and  (dsDados.DataSet.State in dsEditModes)
   else
     (Sender as TAction).enabled := false;

end;

procedure TfrmCatProd.DataSetCancel1Execute(Sender: TObject);
begin
  dsDados.Dataset.Cancel;
end;


procedure TfrmCatProd.DataSetCancel1Update(Sender: TObject);
begin
 if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
   (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
        and  (dsDados.DataSet.State in dsEditModes)
else
   (Sender as TAction).enabled := false;


end;




procedure TfrmCatProd.SairUpdate(Sender: TObject);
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

procedure TfrmCatProd.SairExecute(Sender: TObject);
begin
Close;
end;




procedure TfrmCatProd.sbSaidaClick(Sender: TObject);
begin
Close;
end;

procedure TfrmCatProd.ConsultaUpdate(Sender: TObject);
begin
if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
   (Sender as TAction).enabled := true;


end;


procedure TfrmCatProd.FiltroMestre;
var

i,j , ind: integer;
begin

// Pegue os Dados Do Filtro e Classifique para a PEsquisa
 //CamposFiltro.Add(OrdemCampos.Strings[ind2]+'='+Cells[1,(ind2+1)]);


 with oMestre do
 begin
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
 end;
 oMestre.oTable := DevolveQuery('SELECT * FROM CATPROD ORDER BY COD',
      dmadofinan.PATH_TRABALHO,'',oMestre.oTable);


 with oMestre do
 begin
    oTable.EnableControls;

      oTable.First;
 end;



end;

procedure TfrmCatProd.MonteGrids;
var
campo : TField;
i : integer;
begin

  with oMestre do
  begin
    Campos.Clear;
    Campos.AddValores('COD','Codigo',6,false,0);
    Campos.AddValores('DESCRI','Produto' ,30,false,0);
    Campos.AddValores('NATURA','Un.Natura' ,10,false,0);
    Campos.AddValores('UNID_BENE','Un.Benef.' ,10,false,0);
    Campos.AddValores('CONVERSAO','Conversao' ,0,false,0);
    Campos.AddValores('PARCERIA','%PARCERIA' ,0,false,0);
    Campos.AddValores('REINVEST','%INVESTIMENTO' ,0,false,0);
    Campos.AddValores('UNID_PART','Un.Partilha' ,10,false,0);
    Campos.AddValores('ST_FISC','Cod.Fiscal',6,false,0);
  end;
end;




procedure TfrmCatProd.MonteEdits;
begin

  with EditeMestre do
  begin
     clear;
     Add('');

     Cabecalho[Count-1,1] := DBGMestre.Columns[DESC_A].Title.caption;
     OEdite[Count-1,1] := CrieDBEDit(DBGMestre.Columns[DESC_A]);
     Add('');
     Cabecalho[Count-1,0] := DBGMestre.Columns[NATURA_A].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGMestre.Columns[NATURA_A]);

     Cabecalho[Count-1,1] := DBGMestre.Columns[UNID_BENE_A].Title.caption;
     OEdite[Count-1,1] := CrieDBEDit(DBGMestre.Columns[UNID_BENE_A]);

     Cabecalho[Count-1,2] := DBGMestre.Columns[CONVERSAO_A].Title.caption;
     OEdite[Count-1,2] := CrieDBEDit(DBGMestre.Columns[CONVERSAO_A]);
     with  OEdite[Count-1,2] as TDBEdit do
     begin
         with Field as TBCDField do begin
            EditFormat    := '##0.000';
            DisplayFormat := '##0.000';
         end;
     end;

     Add('');
     Cabecalho[Count-1,0] := DBGMestre.Columns[PARCERIA_A].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGMestre.Columns[PARCERIA_A]);
     with  OEdite[Count-1,0] as TDBEdit do
     begin
          with Field as TBCDField do begin
            EditFormat    := '##0.00';
            DisplayFormat := '##0.00';
          end;
     end;


     Cabecalho[Count-1,1] := DBGMestre.Columns[INVESTIMENTO_A].Title.caption;
     OEdite[Count-1,1] := CrieDBEDit(DBGMestre.Columns[INVESTIMENTO_A]);
     with  OEdite[Count-1,1] as TDBEdit do
     begin
         with Field as TBCDField do begin
           EditFormat    := '##0.00';
           DisplayFormat := '##0.00';
         end;
     end;


     Cabecalho[Count-1,2] := DBGMestre.Columns[UNID_PART_A].Title.caption;
     OEdite[Count-1,2] := CrieDBEDit(DBGMestre.Columns[UNID_PART_A]);

        Add('');
     Cabecalho[Count-1,0] := DBGMestre.Columns[CODFISC_A].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGMestre.Columns[CODFISC_A]);


   end;
   EditeMestre.ArmeEdicao;

end;

procedure TfrmCatProd.FormClose(Sender: TObject; var Action: TCloseAction);
begin
 // if oMestre.Otable.Active = true then   oMestre.Otable.Active := false;
  action := caFree;

end;

procedure TfrmCatProd.tblAssocBeforePost(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
  begin
     DataSet.Cancel;
     Abort;
  end;
  GraveRegistro(DataSet,dmadofinan.PATH_TRABALHO,'CATPROD');

end;

procedure TfrmCatProd.tblAssocBeforeDelete(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Exclusao?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
  begin
     DataSet.Cancel;
     Abort;
  end;
  DeleteRegistro(DataSet,dmadofinan.PATH_TRABALHO,'CATPROD');

end;

procedure TfrmCatProd.tblDivsOnNewRecord(DataSet: TDataSet);
var
 tcod : string;
 arrayjson:TJSONARRAY;
 str:string;
begin
  tcod := '  1';
  str := 'Select MAX(COD) from CATPROD';
  arrayjson :=   GenericoPesquisaCampo(str,DmAdoFinan.PATH_TRABALHO);
  if (arrayjson.Size > 0) then
  begin
    tcod := trim(inttostr(strtoint(arrayjson.Get(0).Value)+1) );
  end;
  tcod := Complete(tcod,3);
  with DataSet as TAdoDataSet do
  begin
      FieldbyName('COD').asString := tcod;
  end;
end;







procedure TfrmCAtProd.ImprimeExecute(Sender: TObject);
begin
  oImprime.tipoRelatorio := 'S';
 oImprime.dbGrid := DBGMestre;

 oImprime.empresa := dmadofinan.UD_NOMEFIRMA;//'M.Libanio S.A.';
{$ifndef MLSA}
  oImprime.empresa := 'Fazendas Reunidas Vale do Juliana';
{$endif}


 oImprime.cabecalho := 'Catalogo de Produtos';
 oImprime.Imprime;

end;

procedure TfrmCAtProd.ImprimeUpdate(Sender: TObject);
begin
if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else

   if (oMestre <> nil) and (not oMestre.oTable.Eof)  then
      (Sender as TAction).enabled := true
   else
      (Sender as TAction).enabled := false;

end;

end.
