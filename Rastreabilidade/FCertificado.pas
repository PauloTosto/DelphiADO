unit FCertificado;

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
  TfrmCertificado = class(TForm)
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
    dsLink: TDataSource;
    dsmestre: TDataSource;
    PageControl1: TPageControl;
    tsLink: TTabSheet;
    DBGLink: TDBGrid;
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

    procedure DBGLinkEnter(Sender: TObject);
    procedure DBGMestreEnter(Sender: TObject);


  private
   adoCertificado,adoLinkCert:TAdoDataSet;
    { Private declarations }
  public
    EditeMestre, EditeDados, editeLink :  TArmeEdicao;

    oMestre, oLink : TAdoFiltroEspecial;
//    oImprime : TObjImprime;
    procedure FiltroMestre;
    procedure FiltrosDetalhes(DataSet : TDataSet);
    procedure MonteGrids;
    procedure MonteEdits;

    { Public declarations }
  end;


var
  frmCertificado: TfrmCertificado;

implementation

uses u_dmadofinan;

{$R *.DFM}
procedure TfrmCertificado.FormCreate(Sender: TObject);
begin

  adoCertificado := TAdoDataSet.Create(self);
  adoLinkCert := TAdoDataSet.Create(self);

  adoCertificado := DevolveQuery('SELECT * FROM CERTIFiC',dmadofinan.PATH_TRABALHO,'',adoCertificado);
  adoLinkCert := DevolveQuery('SELECT * FROM LinkCert ',dmadofinan.PATH_TRABALHO,'',adoLinkCert);


  oMestre := TAdoFiltroEspecial.create(self);
  oLink := TAdoFiltroEspecial.create(self);

  with oMestre do
  begin
   oTable := adoCertificado;//'TabCultura';

   dsMestre.DataSet := oTable;
   oTable.BeforePost := tblAssocBeforePost;
   oTable.BeforeDelete := tblAssocBeforeDelete;

   DbGrid := DBGMestre;
   DbGrid.DataSource := dsMestre;
  end;

  with oLink do
  begin
   oTable := adoLinkCert;
   oTable.Name := 'ADOLINK';
   dsLink.DataSet := oTable;
   oTable.BeforePost := tblAssocBeforePost;
   oTable.BeforeDelete := tblAssocBeforeDelete;

  oTable.OnNewRecord := tblDivsOnNewRecord;
   DbGrid := DBGLink;
   DbGrid.DataSource := dsLink;
  end;




 EditeMestre := TArmeEdicao.Create(self,DBGMestre);
 EditeLink := TArmeEdicao.Create(self,DBGLink);

 MonteGrids;

 oMestre.ConfigureDBGrid;

 oLink.ConfigureDBGrid;

 FiltroMestre;
 oMestre.oTable.AfterScroll := FiltrosDetalhes;


 with oMestre do begin
   otable.enablecontrols;
 end;

 with oLink do begin
   oTable.enablecontrols;
 end;


 oMestre.oTable.First;




 MonteEdits;



 with DBGMestre do
 begin
         if width > DBGMestre.parent.width then
            width := DBGMestre.parent.width - 12;
         Left :=  ((DBGMestre.parent.width - width) div 2) - 1;
 end;
 with DBGLink do
 begin
         if width > DBGLink.parent.width then
            width := DBGLink.parent.width - 12;
         Left :=  ((DBGLink.parent.width - width) div 2) - 1;
 end;

 with EditeMestre do
 begin
     EPanel.Parent := PnEdite.Parent;
     Top := PnEdite.top + 5 ;
     Left := PnEdite.Left + ((PnEdite.width - Epanel.width) div 2) - 1;
 end;


 with EditeLink do
 begin
     EPanel.Parent := PnEdite.Parent;
     Top := PnEdite.top + 5 ;
     Left := PnEdite.Left + ((PnEdite.width - Epanel.width) div 2) - 1;
 end;




 omestre.Otable.First;

  EditeDados := EditeMestre;
  dsDados := DSMestre;

end;










procedure TfrmCertificado.FormDestroy(Sender: TObject);
begin
  EditeMestre.Destroy;
    EditeLink.Destroy;
  oMestre.Destroy;
  oLink.Destroy;
  inherited;
end;



procedure TfrmCertificado.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsDados <> nil) then  // pecando por excesso
  begin
    EditeDados.Edite;
    dsDados.Edit;
  end;
end;

procedure TfrmCertificado.DataSetEdit1Update(Sender: TObject);
begin
 if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
   (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
        and not (dsDados.DataSet.State in [dsEdit])
else
   (Sender as TAction).enabled := false;
end;

procedure TfrmCertificado.DataSetInsert1Execute(Sender: TObject);
begin

 if EditeDados <> nil then
 begin
    EditeDados.Inserte;
    dsDados.Dataset.Insert;
 end;

end;

procedure TfrmCertificado.DataSetInsert1Update(Sender: TObject);
begin
if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
   (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
else
   (Sender as TAction).enabled := false;
end;



procedure TfrmCertificado.DataSetDelete1Execute(Sender: TObject);
begin
  dsDados.Dataset.delete;
end;

procedure TfrmCertificado.DataSetDelete1Update(Sender: TObject);
begin
 if (dsDados <> nil)  and (dsDados.Dataset <> nil) then
    (Sender as TAction).Enabled := (dsDados.DataSet.Active and dsDados.DataSet.CanModify
            and not (dsDados.DataSet.Bof and dsDados.DataSet.Eof))
 else
    (Sender as TAction).enabled := false;


end;

procedure TfrmCertificado.DataSetPost1Execute(Sender: TObject);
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

procedure TfrmCertificado.DataSetPost1Update(Sender: TObject);
begin
   if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
     (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
        and  (dsDados.DataSet.State in dsEditModes)
   else
     (Sender as TAction).enabled := false;

end;

procedure TfrmCertificado.DataSetCancel1Execute(Sender: TObject);
begin
  dsDados.Dataset.Cancel;
end;


procedure TfrmCertificado.DataSetCancel1Update(Sender: TObject);
begin
 if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
   (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
        and  (dsDados.DataSet.State in dsEditModes)
else
   (Sender as TAction).enabled := false;


end;

procedure TfrmCertificado.SairUpdate(Sender: TObject);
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

procedure TfrmCertificado.SairExecute(Sender: TObject);
begin
Close;
end;




procedure TfrmCertificado.sbSaidaClick(Sender: TObject);
begin
Close;
end;

procedure TfrmCertificado.ConsultaUpdate(Sender: TObject);
begin
if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
   (Sender as TAction).enabled := true;


end;


procedure TfrmCertificado.FiltroMestre;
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
 oMestre.oTable := DevolveQuery('SELECT * FROM CERTIFIC ',dmadofinan.PATH_CAMPO,'',oMestre.oTable);

 with oMestre do
 begin
    oTable.EnableControls;
 end;


end;

procedure TfrmCertificado.FiltrosDetalhes(DataSet : TDataSet);
var
tmestre : integer;
treg : Longint;
i : integer;
tret : Boolean;
begin

 with oLink do
 begin
    // otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;

 end;

  if DataSet.FieldbyName('ID').asString = '' then
    oLink.oTable.Filter := '(ID_CERTIF =0) '
 else
    oLink.oTable.Filter := '(ID_CERTIF = '+DataSet.FieldbyName('ID').asString+') ';

 oLink.oTable.Filtered := true;


end;



procedure TfrmCertificado.MonteGrids;
var
campo : TField;
i : integer;
begin

{
  ADOProdRec.FindField('TIPOPROD').onSetText := TGetSet.TpProdSetText;
  ADOProdRec.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;
 }



  with oMestre do
  begin

    Campos.Clear;
    Campos.AddValores('NCertif','Codigo Certificado',6,false,0);
    Campos.AddValores('Nome','Descrição Certificado' ,40,false,0);
    Campos.AddValores('Entidade','Entidade Certificadora' ,50,false,0);
    Campos.AddValores('Inicio','Inicio' ,12,false,0);
    Campos.AddValores('Fim','Fim' ,12,false,0);
  end;

  with oLink do
  begin
    Campos.Clear;
    Campos.AddValores('SETOR','Setor',6,false,0);
    Campos.AddValores('Inicio','Inicio' ,12,false,0);
    Campos.AddValores('Fim','Fim' ,12,false,0);
  end;

end;

const
    ncertif_a = 0;
    nome_a = 1;
    entidade_a = 2;
    inicio_a = 3;
    fim_a = 4;

    setor_b = 0;
    inicio_b = 1;
    fim_b = 2;




procedure TfrmCertificado.MonteEdits;
begin

  with EditeMestre do
  begin
     clear;
     Add('');



     Cabecalho[Count-1,0] := DBGMestre.Columns[ncertif_a].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGMestre.Columns[ncertif_a]);

     Cabecalho[Count-1,1] := DBGMestre.Columns[nome_a].Title.caption;
     OEdite[Count-1,1] := CrieDBEDit(DBGMestre.Columns[nome_a]);

     Add('');

     Cabecalho[Count-1,0] := DBGMestre.Columns[entidade_a].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGMestre.Columns[entidade_a]);

     Add('');
     Cabecalho[Count-1,0] := DBGMestre.Columns[inicio_a].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGMestre.Columns[inicio_a]);

     Cabecalho[Count-1,1] := DBGMestre.Columns[fim_a].Title.caption;
     OEdite[Count-1,1] := CrieDBEDit(DBGMestre.Columns[fim_a]);

   end;
   EditeMestre.ArmeEdicao;

   with EditeLink do
   begin
     clear;
     Add('');

     Cabecalho[Count-1,0] := DBGLink.Columns[Setor_b].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGLink.Columns[Setor_b]);

     Add('');

     Cabecalho[Count-1,0] := DBGLink.Columns[inicio_b].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGLink.Columns[inicio_b]);

     Cabecalho[Count-1,1] := DBGLink.Columns[Fim_b].Title.caption;
     OEdite[Count-1,1] := CrieDBEDit(DBGLink.Columns[fim_b]);

     ArmeEdicao;
   end;







end;

procedure TfrmCertificado.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  action := caFree;
end;




procedure TfrmCertificado.tblAssocBeforePost(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
  begin
     DataSet.Cancel;
     Abort;
  end;

  if ((DataSet as TAdoDataSet).Name = 'ADOLINK')then
  begin
     with dataset do begin
          FieldbyName('ID_CERTIF').asInteger := oMestre.oTable.FieldByName('ID').asInteger;
     end;
      GraveRegistro(DataSet,dmadoFinan.PATH_TRABALHO,'LINKCERT');
  end
  else
  begin
     GraveRegistro(DataSet,dmadoFinan.PATH_TRABALHO,'CERTIFIC');
  end;

end;

procedure TfrmCertificado.tblAssocBeforeDelete(DataSet: TDataSet);
var
ttabela : string;
begin
  if not(MessageDlg('Confirma Exclusao?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
  begin
     DataSet.Cancel;
     Abort;
  end;
  if oLink.oTable.RecordCount > 0 then
  begin
     ShowMessage('Delete antes os setores ligados a esta certificação');
     DataSet.Cancel;
     Abort;
  end;
  if ((DataSet as TAdoDataSet).Name = 'ADOLINK')then
      ttabela := 'LINKCERT'
  else
      ttabela := 'CERTIFIC';

  DeleteRegistro(DataSet,dmadoFinan.PATH_CAMPO,ttabela);

end;

procedure TfrmCertificado.tblDivsOnNewRecord(DataSet: TDataSet);
var
 tcod : string;
 adopesq :TAdoDataSet;
 arrayjson : TJSonArray;
begin
 if (uppercase(DataSet.Name) = 'ADOLINK') then
 begin
    DataSet.FieldByName('INICIO').AsDateTime := oMestre.oTable.FieldByName('INICIO').AsDateTime;
    DataSet.FieldByName('FIM').AsDateTime := oMestre.oTable.FieldByName('FIM').AsDateTime;
 end
end;







procedure TfrmCertificado.ImprimeExecute(Sender: TObject);
begin
{  oImprime.tipoRelatorio := 'S';
 oImprime.dbGrid := DBGMestre;

 oImprime.empresa := dmadofinan.UD_NOMEFIRMA;//'M.Libanio S.A.';


 oImprime.cabecalho := 'Catalogo de Produtos';
 oImprime.Imprime;
 }
end;

procedure TfrmCertificado.ImprimeUpdate(Sender: TObject);
begin
{if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else

   if (oMestre <> nil) and (oMestre.oTable.RecordCount > 0)  then
      (Sender as TAction).enabled := true
   else
      (Sender as TAction).enabled := false;
 }
end;

procedure TfrmCertificado.DBGLinkEnter(Sender: TObject);
begin

  dsDados := dsLink;
  EditeDados := EDiteLink;
end;


procedure TfrmCertificado.DBGMestreEnter(Sender: TObject);
begin

  dsDados := dsMestre;
  EditeDados := EDiteMestre;

end;


end.
