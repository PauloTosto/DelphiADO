unit FmodAprop2;

interface

uses
    Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, DBCtrls, Grids, DBGrids, ExtCtrls, NTableado, Db, AdoDb,  //Funcoes,funcoesFiltro,
  Buttons,   Funcoes_Edite, funcoes_prev, uFormPad,//dbfuncoes,
  ComCtrls, ToolWin, DBActns, ActnList, ImgList, Menus,funcoes_server,funcoes_conversao,
  System.Actions;   //DBFuncoes,


type
  TFrmModAprop = class(TFrmPadrao1)
    Panel1: TPanel;
    DBGFiltro: TDBGrid;
    Panel2: TPanel;
    DBGFiltro2: TDBGrid;
    DBCBSetores: TDBComboBox;
    DBcbModelo: TDBComboBox;
    DBCbServicos: TDBComboBox;
    DBCBGlebas: TDBComboBox;
    DBCBServicos_Est: TDBComboBox;
    DBCBModelo_Est: TDBComboBox;
    PnEditar: TPanel;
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
    ToolButton12: TToolButton;
    ToolButton13: TToolButton;
    ToolButton1: TToolButton;
    ToolButton14: TToolButton;
    ToolButton19: TToolButton;
    dsModAprop: TDataSource;
    dsAuxAprop: TDataSource;
    QrModAprop: TADODataSet;
    oTblModAprop: TADODataSet;
    Sair: TAction;
    oTblAUXAPROP: TADODataSet;
    DBCBSetoresRat: TDBComboBox;
    DBCBProdutos: TDBComboBox;
    DBCBRateio: TDBComboBox;
    Panel4: TPanel;
    Panel5: TPanel;
    procedure tbl1ModApropBeforePost(DataSet: TDataSet);
    procedure tbl1ModApropNewRecord(DataSet: TDataSet);

    procedure tbl2AuxApropBeforePost(DataSet: TDataSet);
    procedure tbl2AuxApropNewRecord(DataSet: TDataSet);


    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
    procedure DBGFiltro2Enter(Sender: TObject);

    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure Action1Execute(Sender: TObject);
    procedure DBGFiltroEnter(Sender: TObject);

   // procedure CampoServicoChange(Sender: TField);
  private
    { Private declarations }
   procedure MudeFiltro1;
   procedure FiltroMude2(DATASET:TDataSet);

    procedure tblServicoCodSerSetText(Sender: TField; const Text: String);
    procedure tblModeloCodSetText(Sender: TField; const Text: String);
    procedure tblSetorSetText(Sender: TField;  const Text: String);

    procedure tblGlebaSetText(Sender: TField;  const Text: String);

    procedure Valide_Modelo(Sender: TField);
    procedure Valide_Servico(Sender: TField);
    procedure Valide_Setor(Sender: TField);
    procedure Valide_Gleba(Sender: TField);

    procedure tblServico2CodSerSetText(Sender: TField; const Text: String);
    procedure tblModelo2CodSetText(Sender: TField; const Text: String);
    procedure tblProdSetText(Sender: TField;  const Text: String);
    procedure tblTpRateioSetText(Sender: TField;  const Text: String);


    procedure Valide_Modelo2(Sender: TField);
    procedure Valide_Servico2(Sender: TField);
    procedure MonteGrids;

    procedure DBCbServicosEnter(Sender: TObject);
    procedure DBCBGlebasEnter(Sender: TObject);

    procedure DBCBSetoresChange(Sender: TObject);
    procedure DBcbModeloChange(Sender: TObject);

    procedure DBCbServicos2Enter(Sender: TObject);
    procedure DBcbModelo2Change(Sender: TObject);
    procedure MonteEdits;



  public
    // para restriçoes vindas do chamador
    ListaExcluir : TList;
    oFiltro : TAdoFiltroEspecial;
    oFiltro2 : TAdoFiltroEspecial;
    MeuPrimeiro : LongInt;
    Prox : Integer;
    ID_CRITERIO:integer;
    EditeFiltro,EditeFiltro2 : TArmeEdicao;
    procedure tblServicoCodSerGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblModeloCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblSetorGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblCentroGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);


    procedure tblProdGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    procedure tblTpRateioGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);


    { Public declarations }
  end;

  TObjDOc = class(TObject)
    tDoc, tnum : string;
  end;



const
  TAM_SETOR = 2;
  TAM_GLEBA = 4;

  DESC_ = 1;
  PROD_ = 2;
  TPRATEIO_ = 3;



  Setor_Cre = 0;
  Gleba_Cre = 1;
  Modelo_Cre = 2;
  Servico_Cre = 3;
  Modelo = 4;
  Servico = 5;
  Setor_Rat = 6;


var
  FrmModAprop: TFrmModAprop;

implementation
Uses u_dmadofinan;//dmtrabalho;
{$R *.DFM}

procedure TFrmModAprop.FormCreate(Sender: TObject);
var

OBJguarde : TObjDoc;

begin

//application.CreateForm(TFrmCelulas,FrmCelulas);
 oFiltro := TAdoFiltroEspecial.Create(self);

 oFiltro2 := TAdoFiltroEspecial.Create(self);

 otblModAprop := DevolveQuery('SELECT * FROM MODAPROP WHERE ID = null',dmadofinan.PATH_TRABALHO,'',
                 otblModAprop);

 otblAuxAprop := DevolveQuery('SELECT * FROM AUXAPROP WHERE ID = null',dmadofinan.PATH_TRABALHO,'',
                 otblAuxAprop);




  with oFiltro  do
  begin
     oTable := otblModAprop;
    // oTable.Name := 'tbl1Modaprop';
     //oTable.Aclone(TTable1(DsModAprop.DataSet));
     DsModAprop.DAtaSet := oTAble;
     oTable.BeforePost  := tbl1ModApropBeforePost;
     oTable.OnNewRecord := tbl1ModApropNewRecord;

  end;





 // dsAuxAprop.DataSet  :=  otblAuxAprop;

  with oFiltro2  do
  begin
     oTable  :=  otblAuxAprop;//.Name := 'tbl2Modaprop';
   //  oTable.Aclone(TTable1(dsAuxAprop.DataSet));
     dsAuxAprop.DAtaSet := oTAble;
     oTable.BeforePost  := tbl2AuxApropBeforePost;
     oTable.OnNewRecord := tbl2AuxApropNewRecord;

  end;



  DBGFiltro.DataSource := DsModAprop;







ListaExcluir := TList.Create;
//MeuPrimeiro := 0;





  dmadoFinan.AtualQuery('MODELO');





EditeFiltro2 := TArmeEdicao.Create(self,DBGFiltro2);
EditeFiltro := TArmeEdicao.Create(self,DBGFiltro);

dmadoFinan.AtualQuery('SERVICOMODELO');


with oFiltro2 do
begin
    DBGrid  := DBGFiltro2;
end;
with oFiltro do
begin
    DBGrid  := DBGFiltro;
end;


 MonteGrids;


// if OFiltro.Otable.Active = true then   OFiltro.Otable.Active := false;
// if OFiltro2.Otable.Active = true then OFiltro2.Otable.Active := false;
 oFiltro.oTable.AfterScroll := nil;



 DsModAprop.DataSet.active := true;
 dsAuxAprop.DataSet.active := true;

 // Entra Aqui?


 MudeFiltro1;
 oFiltro.oTable.AfterScroll := FiltroMude2;

 oFiltro.oTable.EnableControls;
 oFiltro2.oTable.EnableControls;



//dsAuxAprop.DataSet.Active := true;

with dbCbModelo do
begin
  Sorted := true;
  DataSource := dsAuxAprop;
  DataField := 'NUM_MOD_CR';
  CharCase := ecuppercase;
  Field.onSetText := tblModeloCodSetText;
  onChange := DBcbModeloChange;  // reinicia o servico
end;


with dbCbModelo_est do
begin
  Sorted := true;
  DataSource := dsAuxAprop;
  DataField := 'NUM_MOD';
  CharCase := ecuppercase;
  Field.onSetText := tblModelo2CodSetText;
  onChange := DBcbModelo2Change;  // reinicia o servico
end;


// preenche modelo
with  Dmadofinan.QrModelo do
begin
  filtered := false;
  First;
  dbCbModelo.Items.Clear;
  dbCbModelo_est.Items.Clear;
  while not eof do
  begin
     objGuarde := TObjDoc.Create;
     objGuarde.tdoc := fieldbyName('NUM').asString;
     dbCbModelo.Items.AddObject(fieldbyName('Descricao').asString,OBJguarde);
     dbCbModelo_est.Items.AddObject(fieldbyName('Descricao').asString,OBJguarde);
     next;
   end;
   First;
end;




with dbCbServicos do
begin
 Sorted := true;
 DataSource := dsAuxAprop;
 DataField := 'CODSER_CRE';
 CharCase := ecuppercase;
 Field.onSetText := tblServicoCodSerSetText;
 onEnter := DBCbServicosEnter; // verifica necessidade de recarregar ITems pela alteraçOes no modelo
end;

with dbCbServicos_est do
begin
 Sorted := true;
 DataSource := dsAuxAprop;
 DataField := 'CODSER';
 CharCase := ecuppercase;
 Field.onSetText := tblServico2CodSerSetText;
 onEnter := DBCbServicos2Enter; // verifica necessidade de recarregar ITems pela alteraçOes no modelo
end;


with dbCbSetores do
begin
 Sorted := true;
 DataSource := dsAuxAprop;
 DataField := 'SETOR_CRE';
 CharCase := ecuppercase;
 Field.onSetText := tblSetorSetText;
 onchange := DBCBSetoresChange;
end;

with dbCbSetoresRat do
begin
 Sorted := true;
 DataSource := dsAuxAprop;
 DataField := 'SETOR_RAT';
 CharCase := ecuppercase;
 Field.onSetText := tblSetorSetText;

end;


Preencha_CbSetores(TCustomCOmboBox(dbcbSetores)); // funcoes_prev

Preencha_CbSetores(TCustomCOmboBox(dbcbSetoresRat)); // funcoes_prev

with dbCbGlebas do
begin
 Sorted := true;
 DataSource := dsAuxAprop;
 DataField := 'CENTRO_CRE';
 CharCase := ecuppercase;
 Field.onSetText := tblGlebaSetText;
 onEnter := DBCBGlebasEnter;
end;

with dbCBProdutos do
begin
   Sorted := true;
   DataSource := dsMODAprop;
   DataField := 'PROD';
   CharCase := ecuppercase;
   Field.onSetText := tblProdSetText;
end;

dmadofinan.AtualQuery('CATPROD');
with  dmadofinan.QrCatProd do
begin
 // if active = false then active := true;
  filtered := false;
  First;
  dbCbProdutos.Items.Clear;
  while not eof do
  begin
     objGuarde := TObjDoc.Create;
     objGuarde.tdoc := fieldbyName('COD').asString;
     dbCbProdutos.Items.AddObject(fieldbyName('DESCRI').asString,OBJguarde);
     next;
   end;
  First;
 //  Active := false;
end;

with DBCBRateio do
begin
   Sorted := true;
   DataSource := dsMODAprop;
   DataField := 'TPRATEIO';
   CharCase := ecuppercase;
   Field.onSetText := tblTpRAteioSetText;
end;

dbCbRateio.Items.Clear;
 objGuarde := TObjDoc.Create;
objGuarde.tdoc := '1';
dbCbRateio.Items.AddObject('1 RATEIO POR PRODUÇÃO  ',OBJguarde);
objGuarde := TObjDoc.Create;
objGuarde.tdoc := '2';
dbCbRateio.Items.AddObject('2 RATEIO COM LANCAMENTO',OBJguarde);
 objGuarde := TObjDoc.Create;
objGuarde.tdoc := '3';
dbCbRateio.Items.AddObject('3 BUSCA AUT. EM TABELA ',OBJguarde);
objGuarde := TObjDoc.Create;
objGuarde.tdoc := '4';
dbCbRateio.Items.AddObject('4 LANÇAR DIRETAMENTE   ',OBJguarde);




  OFiltro2.DbGrid.DataSource := dsAuxAprop;
  OFiltro.DbGrid.DataSource := dsModAprop;

  DBGFiltro.DataSource := dsModAprop;
  DBGFiltro2.DataSource := dsAuxAprop;

   dsDados:= dsModAprop;

   oFiltro.ConfigureDBGrid;
   // alinhei à esquerda pois o tipo do campo originalmente é numero, o gettext é que muda para string...
   oFiltro.DbGrid.Columns[oFiltro.DbGrid.Columns.Count-1].Alignment := taLeftJustify;
   oFiltro2.ConfigureDBGrid;

     with DBGFiltro do
      begin
         if width > parent.width then
         begin
            width :=  parent.width - 12;
            left := 6;
         end
         else
            Left :=  ((parent.width - width) div 2) - 1;

      end;



      with DBGFiltro2 do
      begin
         if width > parent.width then
         begin
            width :=  parent.width - 12;
            left := 6;
         end
         else
            Left :=  ((parent.width - width) div 2) - 1;

      end;

      oFiltro.Otable.First;

      oFiltro.DBGrid.Refresh;
      oFiltro2.DBGrid.Refresh;






    MonteEdits;

     with EditeFiltro do
    begin
       EPanel.Parent := PnEditar.Parent;
       Top := PnEditar.top + 5 ;
       Left := PnEditar.Left + ((PnEditar.width - Epanel.width) div 2) - 1;
    end;

    with EditeFiltro2 do
    begin
       EPanel.Parent := PnEditar.Parent;
       Top := PnEditar.top + 5 ;
       Left := PnEditar.Left + ((PnEditar.width - Epanel.width) div 2) - 1;
    end;
   // Recomece := false;

    //PgGeraL.Visible := true;
    //PgGeral.ActivePage := tsMestre;








end;

procedure TFrmModAprop.FormDestroy(Sender: TObject);
begin
  with oFiltro do
  begin
    if oTable.Active then
       oTable.Active := False;
  end;
  oFiltro.Destroy;
  with oFiltro2 do
  begin
  if oTable.Active then
     oTable.Active := False;
  end;
  oFiltro2.Destroy;
  EditeFiltro2.Destroy;
  EditeFiltro.Destroy;
//  ListaExcluir.Free;
//  frmCelulas.Destroy;
end;



procedure TFrmModAprop.MonteEdits;
begin

   dbCBModelo.Field.onValidate := Valide_Modelo;
   dbCBServicos.Field.onValidate := Valide_Servico;
   dbCBSetores.Field.onValidate := Valide_Setor;
   dbCBGlebas.Field.onValidate := Valide_Gleba;

   dbCBModelo_est.Field.onValidate := Valide_Modelo2;
   dbCBServicos_Est.Field.onValidate := Valide_Servico2;


   with EditeFiltro do
    begin
     Clear;
     Add('');
       Cabecalho[Count-1,0] := DBGFiltro.Columns[DESC_].Title.caption;
       OEdite[Count-1,0] := CrieDBEDit(DBGFiltro.Columns[1]);
     Add('');
       Cabecalho[Count-1,0] := DBGFiltro.Columns[PROD_].Title.caption;
       OEdite[Count-1,0] := dbCbProdutos;
     Add('');

       Cabecalho[Count-1,0] := DBGFiltro.Columns[TPRATEIO_].Title.caption;
       OEdite[Count-1,0] := dbCbRAteio;


    end;

    with EditeFiltro2 do
    begin
     Clear;

     Add('');

     Cabecalho[Count-1,0] := DBGFiltro2.Columns[Setor_Cre].Title.caption;
     OEdite[Count-1,0] := dbCbSetores;



     Cabecalho[Count-1,1] := DBGFiltro2.Columns[Gleba_Cre].Title.caption;
     OEdite[Count-1,1] := dbCbGlebas;

     Add('');

     Cabecalho[Count-1,0] := DBGFiltro2.Columns[Modelo_Cre].Title.caption;
     OEdite[Count-1,0] := dbCbModelo;


     Cabecalho[Count-1,1] := DBGFiltro2.Columns[Servico_Cre].Title.caption;
     OEdite[Count-1,1] := dbCbServicos;
     Add('');

     Cabecalho[Count-1,0] := DBGFiltro2.Columns[Modelo].Title.caption;
     OEdite[Count-1,0] := dbCbModelo_est;


     Cabecalho[Count-1,1] := DBGFiltro2.Columns[Servico].Title.caption;
     OEdite[Count-1,1] := dbCbServicos_Est;

     Add('');

     Cabecalho[Count-1,0] := DBGFiltro2.Columns[Setor_Rat].Title.caption;
     OEdite[Count-1,0] := dbCbSetoresRat;


    end;


    EditeFiltro2.ArmeEdicao;

    EditeFiltro.ArmeEdicao;


end;





procedure TFrmModAprop.MudeFiltro1;

var
tmestre : integer;

i,j : integer;

bMark :TBytes;
begin
// Pegue os Dados Do Filtro e Classifique para a PEsquisa
 //CamposFiltro.Add(OrdemCampos.Strings[ind2]+'='+Cells[1,(ind2+1)]);
 with oFiltro do
 begin
     otable.DisableControls;

 end;

 // Prepara para somar valores totais dos detalhes
{ with oDetalhe1 do
 begin

 end;}

oFiltro.oTable := DevolveQuery('SELECT * FROM MODAPROP  ORDER BY MOD_ID',
                        dmadofinan.PATH_TRABALHO,'',oFiltro.oTable);

 with oFiltro.oTable do
 begin
    while not eof do
    begin
      FiltroMude2(oFiltro.oTable);
      Next;
    end;
 end;

 oFiltro.oTable.EnableControls;

 with oFiltro do
 begin
      oTable.First;
 end;

end;

procedure TFrmModAprop.FiltroMude2(DataSet : TDataSet);
var
tmestre : integer;
treg : Longint;
i : integer;
tret : Boolean;
begin



 with oFiltro2 do
 begin

     otable.DisableControls;

 end;

 tmestre := Dataset.FieldbyName('MOD_ID').asInteger;
// if tmestre <> 0 then
// begin
    oFiltro2.oTable := DevolveQuery('SELECT * FROM AUXAPROP WHERE MOD_ID = '+inttostr(tmestre)+ ' ORDER BY OBJ_ID',dmadofinan.PATH_TRABALHO,'',oFiltro2.oTable);
// end;


 with oFiltro2 do
 begin
   otable.EnableControls;
      oTable.First;
 end;





end;



procedure TFrmModAprop.MonteGrids;
var
campo : TField;
begin



    with oFiltro do
    begin

      // if oTable.active = true then oTable.Active := false;

         campo := otable.FindField('PROD');
        if campo <> nil then
        begin
          campo.onGetText := tblProdGetText;
          campo.onSetText := tblProdSetText;
         // campo.Size := 25;
        end;

        campo := otable.FindField('TPRATEIO');
        if campo <> nil then
        begin
          campo.onGetText := tblTpRateioGetText;
          campo.onSetText := tblTpRateioSetText;
          campo.Alignment := TaLeftJustify;
          //campo.Size := 15;

        end;



      if oTable.active = false then oTable.Active := true;


      Campos.Clear;



      Campos.Add('DOC');
      Campos.Cabecalho[Campos.Count-1] := 'Objeto';

      Campos.Add('DESCRI');
      Campos.Cabecalho[Campos.Count-1] := 'Descrição';

      Campos.Add('PROD');
      Campos.Cabecalho[Campos.Count-1] := 'Produto';
      Campos.Tamanho[Campos.Count-1] := 25;

      Campos.Add('TPRATEIO');
      Campos.Cabecalho[Campos.Count-1] := 'Criterio Rateio';
      Campos.Tamanho[Campos.Count-1] := 30;


    end;

    with oFiltro2 do
    begin

   //  if oTable.active = true then oTable.Active := false;
     campo := otable.FindField('NUM_MOD');
     if campo <> nil then
     begin

       campo.OnGetText := tblModeloCodGetText;
       campo.onSetText := tblModelo2CodSetText;
     //  campo.Size := 15;
     end;

     campo := otable.FindField('CODSER');
     if campo <> nil then
     begin

       campo.OnGetText := tblServicoCodSerGetText;
       campo.onSetText := tblServico2CodSerSetText;
      // campo.Size := 20;
     end;

     campo := otable.FindField('NUM_MOD_CR');
     if campo <> nil then
     begin

       campo.OnGetText := tblModeloCodGetText;
       campo.onSetText := tblModeloCodSetText;
       //campo.Size := 15;
     end;

     campo := otable.FindField('CODSER_CRE');
     if campo <> nil then
     begin

       campo.OnGetText := tblServicoCodSerGetText;
       campo.onSetText := tblServicoCodSerSetText;;
      // campo.Size := 20;
     end;

     {campo := otable.FindField('LOTE');
     if campo <> nil then
     begin
       campo.onGetText := tblLOTEGetText;
       campo.onSetText := tlbLoteSetText;
     end;}


//     if oTable.active = false then oTable.Active := true;


      Campos.Clear;

      Campos.Add('SETOR_CRE');
      Campos.Cabecalho[Campos.Count-1] := 'Setor ';

      Campos.Add('CENTRO_CRE');
      Campos.Cabecalho[Campos.Count-1] := 'Centro';

      Campos.Add('NUM_MOD_CR');
      Campos.Cabecalho[Campos.Count-1] := 'Modelo';
      Campos.Tamanho[Campos.Count-1] := 18;

      Campos.Add('CODSER_CRE');
      Campos.Cabecalho[Campos.Count-1] := 'Evento';
      Campos.Tamanho[Campos.Count-1] := 25;


      Campos.Add('NUM_MOD');
      Campos.Cabecalho[Campos.Count-1] := 'Modelo Debito';
      Campos.Tamanho[Campos.Count-1] := 18;

      Campos.Add('CODSER');
      Campos.Cabecalho[Campos.Count-1] := 'Evento Debito';
      Campos.Tamanho[Campos.Count-1] := 25;

      Campos.Add('SETOR_RAT');
      Campos.Cabecalho[Campos.Count-1] := 'Set.Rateio';

      //Campos.Add('LOTE');
     /// Campos.Cabecalho[Campos.Count-1] := 'Por Lote';


    end;








end;








procedure TFrmModAprop.tbl1ModApropBeforePost(DataSet: TDataSet);
begin
  if DataSet.FieldByName('TPRATEIO').isNull or
     DataSet.FieldByName('DOC').isNull or
     DataSet.FieldByName('DESCRI').isNull then
  begin
     ShowMessage('Complete Informações');
     Abort;
  end;

  if not (MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;
  GraveRegistro(DataSet,dmadofinan.PATH_TRABALHO,'MODAPROP');
end;

procedure TFrmModAprop.tbl2AuxApropBeforePost(DataSet: TDataSet);
begin
  if DataSet.FieldByName('CENTRO_CRE').isNull or
     DataSet.FieldByName('NUM_MOD_CR').isNull or
     DataSet.FieldByName('SETOR_CRE').isNull or
     DataSet.FieldByName('CODSER_CRE').isNull then
//     DataSet.FieldByName('NUM_MOD').isNull or DataSet.FieldByName('CODSER').isNull  then
  begin
     ShowMessage('Complete Informações');
     Abort;
  end;

  if not (MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;
  GraveRegistro(DataSet,dmadofinan.PATH_TRABALHO,'AUXAPROP');
end;
procedure TFrmModAprop.tbl2AuxApropNewRecord(DataSet: TDataSet);
begin
  DataSet.fieldbyName('MOD_ID').asInteger := oFiltro.oTable.FieldByName('MOD_ID').AsInteger;
end;


procedure TFrmModAprop.tbl1ModApropNewRecord(DataSet: TDataSet);
var
prox : integer;
begin
  prox := 0;
  QrModAprop := DevolveQuery('Select MAX(MOD_ID) mod_id from ModAProp ',dmadofinan.PATH_TRABALHO,'',QrModAprop);

  with QrModAprop do
  begin
     prox := FieldbyName('MOD_ID').ASInteger;
  end;


  oFiltro.oTable.FieldByName('MOD_ID').AsInteger := (prox  + 1);
  oFiltro.oTable.FieldByName('DOC').asString := 'OBJ'+inttostr((Prox+1));


end;



procedure TFrmModAprop.tblServicoCodSerGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin

     text := ServicoDesc((Sender as TStringField).value)
end;

procedure TFrmModAprop.tblModeloCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin

     text := ModeloDesc((Sender as TStringField).value)
end;

procedure TFrmModAprop.tblProdGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin
     text := ProdutoDesc((Sender as TStringField).value)
end;


procedure TFrmModAprop.tblSetorGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
begin
  text := (Sender as TStringField).value + ' ' +SetorDesc((Sender as TStringField).value);
end;
procedure TFrmModAprop.tblCentroGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
begin
    text := (Sender as TStringField).value + ' ' +GlebaDesc((Sender as TStringField).value);
end;




procedure TfrmModAprop.tblTpRateioGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
begin

    if (Sender as TField).asString = '1' then text :=       '1 RATEIO POR PRODUÇÃO  ';
    if (Sender as TField).asString = '2' then text :=       '2 RATEIO COM LANCAMENTO';
    if (Sender as TField).asString = '3' then text :=       '3 BUSCA AUT. EM TABELA ';
    if (Sender as TField).asString = '4' then text :=       '4 LANÇAR DIRETAMENTE   ';
    if trim((Sender as TField).asString) = '' then  text := '                       ';

end;


procedure TFrmModAprop.tblServicoCodSerSetText(Sender: TField; const Text: String);
begin
  if DBCBServicos.Items.IndexOf(Text) <> -1 then
     (Sender as TStringField).value := TObjDoc(DBCBServicos.Items.Objects[DBCBServicos.Items.IndexOf(Text)]).tdoc
  else
     (Sender as TStringField).value := text;

end;

procedure TFrmModAprop.tblModeloCodSetText(Sender: TField; const Text: String);
begin
  if DBCBModelo.Items.IndexOf(Text) <> -1 then
     (Sender as TStringField).value := TObjDoc(DBCBModelo.Items.Objects[DBCBModelo.Items.IndexOf(Text)]).tdoc
  else
     (Sender as TStringField).value := text;

end;

procedure TFrmModAprop.tblSetorSetText(Sender: TField;
  const Text: String);
begin
  if text <> '' then
     TStringField(Sender).value := copy(text,1,TAM_SETOR)
  else
     TStringField(Sender).value  := '';
end;


procedure TFrmModAprop.tblGLEBASetText(Sender: TField;
  const Text: String);
begin
  if text <> '' then
     TStringField(Sender).value := copy(text,1,TAM_GLEBA)
  else
     TStringField(Sender).value  := '';
end;

// Movest
procedure TFrmModAprop.tblServico2CodSerSetText(Sender: TField; const Text: String);
begin
  if DBCBServicos_est.Items.IndexOf(Text) <> -1 then
     (Sender as TStringField).value := TObjDoc(DBCBServicos_Est.Items.Objects[DBCBServicos_Est.Items.IndexOf(Text)]).tdoc
  else
     (Sender as TStringField).value := text;

end;

procedure TFrmModAprop.tblModelo2CodSetText(Sender: TField; const Text: String);
begin
  if DBCBModelo_Est.Items.IndexOf(Text) <> -1 then
     (Sender as TStringField).value := TObjDoc(DBCBModelo_Est.Items.Objects[DBCBModelo_Est.Items.IndexOf(Text)]).tdoc
  else
     (Sender as TStringField).value := text;

end;


procedure TFrmModAprop.tblProdSetText(Sender: TField;
  const Text: String);
begin
   if DBCBProdutos.Items.IndexOf(Text) <> -1 then
     (Sender as TStringField).value := TObjDoc(DBCBProdutos.Items.Objects[DBCBProdutos.Items.IndexOf(Text)]).tdoc
  else
     (Sender as TStringField).value := text;

end;

procedure TFrmModAprop.tblTpRateioSetText(Sender: TField;
  const Text: String);
begin

   if DBCBRATEIO.Items.IndexOf(Text) <> -1 then
     (Sender as TField).asString := TObjDoc(DBCBRateio.Items.Objects[DBCBRateio.Items.IndexOf(Text)]).tdoc
  else
     (Sender as TField).asString := copy(text,1,1);


end;


procedure TFrmModAprop.DBcbModeloChange(Sender: TObject);
var
 i : integer;
begin
  for i := 0 to DBCBServicos.Items.Count -1 do
  begin
     if DBCBServicos.Items.Objects[i] <> nil  then
        TobjDoc(DBCBServicos.Items.Objects[i]).Free;
  end;
  DBCBServicos.Items.Clear;
  DBCBServicos.Text := '';
  DBCBServicos.Field.AsString := '';
end;



procedure TFrmModAprop.DBCbServicosEnter(Sender: TObject);
var
objguarde : TObjDoc;
begin

  with Sender as TDBComboBox do  begin
     if (Items.Count > 0) and (Items.Objects[0] <> nil) and (oFiltro2.otable.FieldbyName('NUM_MOD_CR').asString =
         TObjDoc(Items.Objects[0]).tnum) then
        EXIT
     else
        Items.Clear;
  end;


//  if Verifique_Cod(DBCBSetores,Copy(DBCBSetores.text,1,TAM_SETOR)) = -1  then exit;
  with Sender as TDBComboBox do
  begin
       dmadoFinan.AtualQuery('SERVICOMODELO');
       with dmadoFinan.QrServicoModelo do
       begin
          filtered := false;
          filter := 'NUM = '''+ oFiltro2.otable.FieldbyName('NUM_MOD_CR').asString+'''';
         // ParambyName('PNum').AsString := oFiltro2.otable.FieldbyName('NUM_MOD_CR').asString;
          filtered := true;
          while not eof do
          begin
            objGuarde := TObjDoc.Create;
             objGuarde.tnum :=  oFiltro2.otable.FieldbyName('NUM_MOD_CR').asString;
             objGuarde.tdoc := fieldbyName('CodServ').asString;
             Items.AddObject(fieldbyName('DescServ').asString,objGuarde);
             next;
         end;
         filtered := false;
       end;

  end;

end;


procedure TFrmModAprop.DBCBSetoresChange(Sender: TObject);
begin
DBCBGlebas.Clear;
DBCBGlebas.Text := '';
DBCBGlebas.Field.asString := '';

end;

procedure TFrmModAprop.DBCBGlebasEnter(Sender: TObject);
begin
with Sender as TDBComboBox do if (Items.Count > 0) then EXIT;
if Verifique_Cod(DBCBSetores,Copy(DBCBSetores.text,1,TAM_SETOR)) = -1  then exit;
  Preencha_CbCentro(TCustomComboBox(Sender),TObjDoc(DBCBSetores.Items.Objects[DBCBSetores.ItemIndex]).tdoc);
end;


procedure TFrmModAprop.DBcbModelo2Change(Sender: TObject);
begin
    DBCBServicos_Est.Items.Clear;
    DBCBServicos_est.Text := '';
    DBCBServicos_est.Field.asString := '';
end;



procedure TFrmModAprop.DBCbServicos2Enter(Sender: TObject);
var
objguarde : TObjDoc;
begin
 with Sender as TDBComboBox do  begin
     if (Items.Count > 0) and (Items.Objects[0] <> nil) and (oFiltro2.otable.FieldbyName('NUM_MOD').aSsTRING =
         TObjDoc(Items.Objects[0]).tnum) then
        EXIT
     else
        Items.Clear;
  end;

//  with Sender as TDBComboBox do if (Items.Count > 0) then EXIT;
//  if Verifique_Cod(DBCBSetores,Copy(DBCBSetores.text,1,TAM_SETOR)) = -1  then exit;
  with Sender as TDBComboBox do
  begin
       dmadoFinan.AtualQuery('SERVICOMODELO');
       with dmadoFinan.QrServicoModelo do
       begin
          filtered := false;
          filter := 'NUM = '''+ oFiltro2.otable.FieldbyName('NUM_MOD_CR').asString+'''';
         // ParambyName('PNum').AsString := oFiltro2.otable.FieldbyName('NUM_MOD_CR').asString;
          filtered := true;

          while not eof do
          begin
             objGuarde := TObjDoc.Create;
             objGuarde.tdoc := fieldbyName('CodServ').asString;
             Items.AddObject(fieldbyName('DescServ').asString,objGuarde);
             next;
         end;
         filtered  := false;
       end;

  end;

end;

procedure TFrmModAprop.Valide_Modelo(Sender: TField);
begin
  with sender as TField do
  begin
    if (text = '') and  (dbcbModelo.Text = '') then exit;
    if dbcbModelo.Items.IndexOf(dbcbModelo.text) = - 1 then
       raise ERangeError.CreateFmt('Modelo Invalido',[]);
  end;

end;
procedure TFrmModAprop.Valide_Servico(Sender: TField);
begin
  with sender as TField do
  begin
    if (text = '') and (dbcbServicos.Text = '') then exit;
    if dbcbServicos.Items.IndexOf(dbcbServicos.text) = - 1 then
       raise ERangeError.CreateFmt('Servico Invalido',[]);
  end;
end;

procedure TFrmModAprop.Valide_Setor(Sender: TField);
begin
  with sender as TField do
  begin
    if text = '' then exit;
    if (dbcbSetores.ItemIndex <> -1) and
       (copy(text,1,2) = TObjDoc(dbcbSetores.Items.Objects[dbcbSetores.ItemIndex]).tdoc) then
       exit;
    if Verifique_Cod(TCustomComboBox(dbcbSetores),copy(text,1,2)) = - 1 then
       raise ERangeError.CreateFmt('Setor Invalido',[]);
  end;
end;

procedure TFrmModAprop.Valide_Gleba(Sender: TField);
begin
  with sender as TField do
  begin
    if text = '' then exit;
    if (dbcbGlebas.Items.Count = 0 ) then exit;
    if (dbcbGlebas.ItemIndex <> -1) and
       (copy(text,1,4) = TObjDoc(dbcbGlebas.Items.Objects[dbcbGlebas.ItemIndex]).tdoc) then
       exit;
    if Verifique_Cod(TCustomComboBox(dbcbGlebas),copy(text,1,4)) = - 1 then
       raise ERangeError.CreateFmt('Centro Invalido',[]);
  end;
end;


// MovEst
procedure TFrmModAprop.Valide_Modelo2(Sender: TField);
begin
  with sender as TField do
  begin
    if (text = '') and  (dbcbModelo_Est.Text = '') then exit;
    if dbcbModelo_est.Items.IndexOf(dbcbModelo_Est.text) = - 1 then
       raise ERangeError.CreateFmt('Modelo Invalido',[]);
  end;

end;
procedure TFrmModAprop.Valide_Servico2(Sender: TField);
begin
  with sender as TField do
  begin
    if (text = '') and (dbcbServicos_Est.Text = '') then exit;
    if dbcbServicos_Est.Items.IndexOf(dbcbServicos_Est.text) = - 1 then
       raise ERangeError.CreateFmt('Servico Invalido',[]);
  end;
end;



{procedure TfrmModAprop.DataSetEdit1Execute(Sender: TObject);
begin
//
end;

procedure TfrmModAprop.DataSetEdit1Update(Sender: TObject);
begin
//
end;

procedure TfrmModAprop.ConsultaExecute(Sender: TObject);
begin
//
end;

procedure TfrmModAprop.ConsultaUpdate(Sender: TObject);
begin
//
end;
 }
procedure TFrmModAprop.SairUpdate(Sender: TObject);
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




{procedure TFrmModAprop.ConsultarExecute(Sender: TObject);
begin
  if not (dsDados.DataSet.state in [dsBrowse]) then    exit;
  if (EditeDados <> nil) and EditeDados.Focused then EditeDados.Close;
//  frmfiltroModAprop.Show;


end;


procedure TFrmModAprop.ConsultarUpdate(Sender: TObject);
begin
if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
   (Sender as TAction).enabled := true;

end;

 }
procedure TFrmModAprop.DBGFiltro2Enter(Sender: TObject);
begin
  if (oFiltro.oTable.Eof and oFiltro.oTable.bof) then
  begin
     SelectNext(Sender as TWincontrol,true,true);
     exit;
  end;

  if (dsDados.Dataset <> nil) and(dsDados.Dataset.State in dsEditModes)
     and (dsDados.name <> dsAuxAprop.name) then abort;

 (Sender as TDBGrid).color := clwhite;
  inherited;

  EditeDados := EditeFiltro2;
  dsDados :=  dsAuxAprop;

end;




//var
 // FrmPadrao3: TFrmPadrao3;

//implementation

//{$R *.dfm}


procedure TFrmModAprop.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  inherited;
  if not (dsDados.DataSet.state in [dsBrowse]) then
     abort;


 Action := CAFREE;
end;

procedure TFrmModAprop.Action1Execute(Sender: TObject);
begin

    if dsDados.Dataset <> nil then
  begin
    if (dsDados.Dataset.State in dsEditModes)then
       (Sender as TAction).enabled := false
    else  (Sender as TAction).enabled := true;
  end
  else
   (Sender as TAction).enabled := true;

  Close;
end;

procedure TFrmModAprop.DBGFiltroEnter(Sender: TObject);
begin
  inherited;
   if (dsDados.Dataset <> nil) and(dsDados.Dataset.State in dsEditModes)
     and (dsDados.name <> dsModAprop.name) then abort;

 //(Sender as TDBGrid).color := clwhite;
  inherited;


  EditeDados := EditeFiltro;
  dsDados :=  dsModAprop;


end;

end.
