unit FRatAprop;

interface

uses
    Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, DBCtrls, Grids, DBGrids, ExtCtrls, NTableAdo, Db, //DbTables,dbfuncoes,
  Buttons,  funcoesFiltro, Funcoes_Edite, funcoes_prev, uFormPad,//Funcoes,
  ComCtrls, ToolWin, DBActns, ActnList, ImgList, Menus, funcoes_server,funcoes_conversao,
  Data.Win.ADODB,eventos_finan, System.Actions;
   //DBFuncoes,


type
  TFrmRatAprop = class(TFrmPadrao1)
    Panel1: TPanel;
    DBGFiltro: TDBGrid;
    Panel2: TPanel;
    DBGFiltro2: TDBGrid;
    DBCBSetores: TDBComboBox;
    DBcbModelo: TDBComboBox;
    DBCbServicos: TDBComboBox;
    DBCBGlebas: TDBComboBox;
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
    ToolButton12: TToolButton;
    ToolButton13: TToolButton;
    ToolButton1: TToolButton;
    ToolButton14: TToolButton;
    ToolButton19: TToolButton;
    dsCredito: TDataSource;
    dsDebito: TDataSource;
    QrRateioCR: TADODataSet;
    Sair: TAction;
    DBCBSetoresRat: TDBComboBox;
    DBCBProdutos: TDBComboBox;
    DBCBCentroCR: TDBComboBox;
    otblRATEIOCR: TADODataSet;
    tblRATEIODB: TADODataSet;
    QrObjetos: TADODataSet;
    QrCentrosObj: TADODataSet;
    qrTotDeb: TADODataSet;
    sgTotais: TStatusBar;
    lbPeriodo: TLabel;
    procedure tbl1ModApropBeforePost(DataSet: TDataSet);
    procedure tbl1ModApropNewRecord(DataSet: TDataSet);

    procedure tbl2AuxApropNewRecord(DataSet: TDataSet);
    procedure tbl2AuxApropBeforePost(DataSet: TDataSet);
    procedure tbl2AuxApropAfterPost(DataSet: TDataSet);
    procedure tblBeforeDelete(DataSet: TDataSet);
    procedure GraveAprop(DataSet: TDataSet);



    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
    procedure DBGFiltro2Enter(Sender: TObject);

    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure Action1Execute(Sender: TObject);
    procedure DBGFiltroEnter(Sender: TObject);
    procedure DBGFiltro2Exit(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);

   // procedure CampoServicoChange(Sender: TField);
  private
    { Private declarations }
   procedure MudeFiltro1;
   procedure FiltroMude2(DATASET:TDataSet);

 {   procedure tblServicoCodSerSetText(Sender: TField; const Text: String);
    procedure tblModeloCodSetText(Sender: TField; const Text: String);
    procedure tblSetorSetText(Sender: TField;  const Text: String);
}
    procedure tblGlebaSetText(Sender: TField;  const Text: String);

  {  procedure Valide_Modelo(Sender: TField);
    procedure Valide_Servico(Sender: TField);
    procedure Valide_Setor(Sender: TField);
    procedure Valide_Gleba(Sender: TField);}

{    procedure tblServico2CodSerSetText(Sender: TField; const Text: String);
    procedure tblModelo2CodSetText(Sender: TField; const Text: String);
    procedure tblProdSetText(Sender: TField;  const Text: String);
    procedure tblTpRateioSetText(Sender: TField;  const Text: String);}


//    procedure Valide_Modelo2(Sender: TField);
 //   procedure Valide_Servico2(Sender: TField);
    procedure MonteGrids;




    procedure MonteEdits;

  //  procedure SetEdit_AtualTotal(Sender: TField; const Text: String);
//    procedure Change_AtualTotal(Sender: TField);
//    procedure Valide_RangeDetalhe(Sender: TField);




  public
    // para restriçoes vindas do chamador

    oFiltro : TAdoFiltroEspecial;
    oFiltro2 : TAdoFiltroEspecial;

    Prox : Integer;

    EditeFiltro,EditeFiltro2 : TArmeEdicao;
    objetoSelecionado : string;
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
    tDoc, tnum  : string;
  end;

  TObjGleba = class(TObject)
    //tcod : string;
    Quant_FR  : double;
    Quant_PA  : double;
    Quant_RI  : double;
    setor : string;
  end;



const
  TAM_SETOR = 2;
  TAM_GLEBA = 4;



  CENTRO_CR_ = 1;
 // QUANT_CR_ = 2;
  VALOR_CR_ = 2;
  LOTE_CR_ = 3;


  Setor_DB_ = 0;
  Gleba_DB_ = 1;
  Modelo_DB_ = 2;
  Servico_DB_ = 3;
  QUANT_DB_ = 4;
  VALOR_DB_ = 5;




var
  FrmRatAprop: TFrmRatAprop;

implementation
Uses u_dmadofinan,ffiltroRateio;//dmtrabalho, fFiltroRateio, dmfinanc;
{$R *.DFM}

procedure TFrmRatAprop.FormCreate(Sender: TObject);
var

OBJguarde : TObjDoc;

begin

 lbPeriodo.AutoSize := true;

 ObjetoSelecionado :=  copy(FrmFiltroRateio.cbObjetos.Items[FrmFiltroRateio.cbObjetos.ItemIndex],1,4);


 lbPeriodo.Caption :=  FrmFiltroRateio.cbObjetos.Items[FrmFiltroRateio.cbObjetos.ItemIndex];
 lbPeriodo.Caption := lbPeriodo.Caption + '       '+'Periodo:'+FormatDateTime('dd/mm/yyyy',FrmFiltroRateio.dtData1.Date)+ ' a '+
                                FormatDateTime('dd/mm/yyyy',FrmFiltroRateio.dtData2.Date);

 oFiltro := TAdoFiltroEspecial.Create(self);

 oFiltro2 := TAdoFiltroEspecial.Create(self);
 EditeFiltro2 := TArmeEdicao.Create(self,DBGFiltro2);
 EditeFiltro := TArmeEdicao.Create(self,DBGFiltro);

 otblRateioCr := DevolveQuery('SELECT * FROM  RATEIOCR WHERE id = null',dmadofinan.Path_trabalho,'',otblRateioCr);

 with oFiltro  do
 begin
     oTable := otblRateioCr;
     oTable.Name := 'tblRatCre';
     DsCredito.DAtaSet := oTAble;
     oTable.BeforePost  := tbl1ModApropBeforePost;
     oTable.OnNewRecord := tbl1ModApropNewRecord;
     oTable.BeforeDelete  := tblBeforeDelete;
  end;


 tblRateioDb := DevolveQuery('SELECT * FROM  RATEIODB WHERE id = null',dmadofinan.Path_trabalho,'',tblRateioDb);


  DsDebito.DataSet  := tblRateioDB;

  with oFiltro2  do
  begin
     oTable := tblRateioDb;
     oTable.Name := 'tblRatDebito';
     DsDebito.DAtaSet := oTAble;
     oTable.OnNewRecord := tbl2AuxApropNewRecord;
  end;



  DBGFiltro.DataSource := DsCredito;




QrOBJETOS := DevolveQuery(' SELECT DISTINCT AUXAPROP.CENTRO_CRE ,AUXAPROP.SETOR_CRE,AUXAPROP.NUM_MOD_CR,AUXAPROP.CODSER_CRE FROM MODAPROP, '+
     ' AUXAPROP WHERE (modAprop.mod_id = auxAprop.mod_ID) AND '+
     ' ( MODAPROP.doc = '''+TRIM(ObjetoSelecionado)+''')'  +
     ' order by AUXAPROP.CENTRO_CRE',
      dmadofinan.Path_trabalho,'',QrOBJETOS);




{with QrServico do
  begin
     Params.CreateParam(ftString,'PNUM',ptunKnown);
     With SQL do
     begin
       Clear;
" asDSC" as DescServ,TIPO,PROD FROM MODELO ');
       Add('INNER JOIN "SERVIC.DBF" SERV ON (MODELO.COD = SERV.COD)');
       Add(' where ');
       Add(' ( NUM =  :PNUM)');
       Add('and ( COD <> "" )' );
       Add(' order by SERV."SC"');
     end;
     prepare;
  end;
 }
with oFiltro2 do
begin
    DBGrid  := DBGFiltro2;
    sbTotal := sgTotais;
end;

with oFiltro do
begin
    DBGrid  := DBGFiltro;
end;


 MonteGrids;


// if OFiltro.Otable.Active = true then   OFiltro.Otable.Active := false;
// if OFiltro2.Otable.Active = true then OFiltro2.Otable.Active := false;
 oFiltro.oTable.AfterScroll := nil;



// DsCredito.DataSet.active := true;
// DsDebito.DataSet.active := true;

 // Entra Aqui?


 MudeFiltro1;
 oFiltro.oTable.AfterScroll := FiltroMude2;

 oFiltro.oTable.EnableControls;
 oFiltro2.oTable.EnableControls;



//DsDebito.DataSet.Active := true;

{with dbCbModelo do
begin
  Sorted := true;
  DataSource := DsDebito;
  DataField := 'NUM_MOD';
  CharCase := ecuppercase;
  Field.onSetText := tblModeloCodSetText;
  onChange := DBcbModeloChange;  // reinicia o servico
end;


{with dbCbModelo_est do
begin
  Sorted := true;
  DataSource := DsDebito;
  DataField := 'NUM_MOD';
  CharCase := ecuppercase;
  Field.onSetText := tblModelo2CodSetText;
  onChange := DBcbModelo2Change;  // reinicia o servico
end;

}
// preenche modelo
{with  QrModelo do
begin
  if active = false then active := true;
  First;
  dbCbModelo.Items.Clear;

  while not eof do
  begin
     objGuarde := TObjDoc.Create;
     objGuarde.tdoc := fieldbyName('NUM').asString;
     dbCbModelo.Items.AddObject(fieldbyName('Descricao').asString,OBJguarde);
  //   dbCbModelo_est.Items.AddObject(fieldbyName('Descricao').asString,OBJguarde);
     next;
   end;
   Active := false;
end;




with dbCbServicos do
begin
 Sorted := true;
 DataSource := DsDebito;
 DataField := 'CODSER';
 CharCase := ecuppercase;
 Field.onSetText := tblServicoCodSerSetText;
 onEnter := DBCbServicosEnter; // verifica necessidade de recarregar ITems pela alteraçOes no modelo
end;



with dbCbSetores do
begin
 Sorted := true;
 DataSource := DsDebito;
 DataField := 'SETOR';
 CharCase := ecuppercase;
 Field.onSetText := tblSetorSetText;
 onchange := DBCBSetoresChange;
end;


Preencha_CbSetores(TCustomCOmboBox(dbcbSetores)); // funcoes_prev
}
with dbCbCentroCR do
begin
 Sorted := true;
 DataSource := DsCredito;
 DataField := 'CENTRO_CRE';
 CharCase := ecuppercase;
 Field.onSetText := tblGlebaSetText;
end;

with dbCbCentroCR do
begin
  Items.clear;
  with QrObjetos do begin
  //   if Active = false then Active := true;
     first;
     while not eof do
     begin
       objguarde := TObjDoc.Create;
       objguarde.tDoc := fieldbyName('CENTRO_CRE').AsString;
       Items.AddObject(fieldbyName('CENTRO_CRE').AsString+' ' + GLEBADEsc(fieldbyName('CENTRO_CRE').AsString),objguarde);
       next;
     end;
    // Active := false;
   end;
end;



{with dbCbGlebas do
begin
 Sorted := true;
 DataSource := DsDebito;
 DataField := 'CENTRO';
 CharCase := ecuppercase;
 Field.onSetText := tblGlebaSetText;
 onEnter := DBCBGlebasEnter;
end;

{with dbCBProdutos do
begin
   Sorted := true;
   DataSource := DsCredito;
   DataField := 'PROD';
   CharCase := ecuppercase;
   Field.onSetText := tblProdSetText;
end;


with  dmtrab.tblCatProd do
begin
  if active = false then active := true;
  First;
  dbCbProdutos.Items.Clear;
  while not eof do
  begin
     objGuarde := TObjDoc.Create;
     objGuarde.tdoc := fieldbyName('COD').asString;
     dbCbProdutos.Items.AddObject(fieldbyNamring,OBJguarde);
     next;
   end;
   Active := false;
end;
}

  OFiltro2.DbGrid.DataSource := DsDebito;
  OFiltro.DbGrid.DataSource := DsCredito;

  DBGFiltro.DataSource := DsCredito;
  DBGFiltro2.DataSource := DsDebito;

   dsDados:= DsCredito;

   oFiltro.ConfigureDBGrid;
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

      oFiltro2.ColocaTotal;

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

procedure TFrmRatAprop.FormDestroy(Sender: TObject);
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

end;



procedure TFrmRatAprop.MonteEdits;
begin

  // dbCBModelo.Field.onValidate := Valide_Modelo;
  // dbCBServicos.Field.onValidate := Valide_Servico;
  // dbCBSetores.Field.onValidate := Valide_Setor;
  // dbCBGlebas.Field.onValidate := Valide_Gleba;

 {  dbCBModelo_est.Field.onValidate := Valide_Modelo2;
   dbCBServicos_Est.Field.onValidate := Valide_Servico2;}


   with EditeFiltro do
    begin
     Clear;
     Add('');
       Cabecalho[Count-1,0] := DBGFiltro.Columns[CENTRO_CR_].Title.caption;
       OEdite[Count-1,0] := dbCbCentroCR;

     Add('');

      Cabecalho[Count-1,0] := DBGFiltro.Columns[VALOR_CR_].Title.caption;
       OEdite[Count-1,0] := CrieDBEDit(DBGFiltro.Columns[VALOR_CR_]);
      (OEdite[Count-1,0] as TDBEdit).Width := (OEdite[Count-1,0] as TDBEdit).Width + 18;

       Add('');

      Cabecalho[Count-1,0] := DBGFiltro.Columns[LOTE_CR_].Title.caption;
       OEdite[Count-1,0] := CrieDBEDit(DBGFiltro.Columns[LOTE_CR_]);

    end;

   { with EditeFiltro2 do
    begin
     Clear;

     Add('');

     Cabecalho[Count-1,0] := DBGFiltro2.Columns[Setor_DB_].Title.caption;
     OEdite[Count-1,0] := dbCbSetores;


     Cabecalho[Count-1,1] := DBGFiltro2.Columns[Gleba_DB_].Title.caption;
     OEdite[Count-1,1] := dbCbGlebas;

     Add('');

     Cabecalho[Count-1,0] := DBGFiltro2.Columns[Modelo_DB_].Title.caption;
     OEdite[Count-1,0] := dbCbModelo;


     Cabecalho[Count-1,1] := DBGFiltro2.Columns[Servico_DB_].Title.caption;
     OEdite[Count-1,1] := dbCbServicos;

     Add('');
      Cabecalho[Count-1,0] := DBGFiltro2.Columns[QUANT_DB_].Title.caption;
      OEdite[Count-1,0] := CrieDBEDit(DBGFiltro2.Columns[QUANT_DB_]);
      (OEdite[Count-1,0] as TDBEdit).Field.onSetText := SetEdit_AtualTotal;
      (OEdite[Count-1,0] as TDBEdit).Field.onChange := Change_AtualTotal;
      (OEdite[Count-1,0] as TDBEdit).Field.onValidate := Valide_RangeDetalhe;
      (OEdite[Count-1,0] as TDBEdit).Width := (OEdite[Count-1,0] as TDBEdit).Width + 18;


    //   Cabecalho[Count-1,1] := DBGFiltro2.Columns[VALOR_CR_].Title.caption;
    //   OEdite[Count-1,1] := CrieDBEDit(DBGFiltro2.Columns[VALOR_DB_]);





    end;


    EditeFiltro2.ArmeEdicao;}

    EditeFiltro.ArmeEdicao;


end;





procedure TFrmRatAprop.MudeFiltro1;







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

 oFiltro.oTable := DevolveQuery('SELECT * FROM RATEIOCR WHERE (DOC = '''+ObjetoSelecionado+ ''') '+
             ' AND (RAT_ID <> null) AND (DATA BETWEEN  CTOD('''+FormatDateTime('mm/dd/yyyy',FrmFiltroRateio.dtData1.DateTime)+''') AND '+
       ' CTOD('''+FormatDateTime('mm/dd/yyyy',FrmFiltroRateio.dtData2.DateTime)+''') ) ORDER BY DOC,DATA ',
        dmadofinan.PATH_TRABALHO,'',oFiltro.oTable);


    while (not oFiltro.oTable.eof)
    do
    begin
       FiltroMude2(oFiltro.oTable);
       Next;
    end;



 oFiltro.oTable.EnableControls;
  with oFiltro do
 begin
      oTable.First;

 end;


end;

procedure TFrmRatAprop.FiltroMude2(DataSet : TDataSet);
var
tmestre : integer;

i : integer;

begin



 with oFiltro2 do
 begin
      for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;

 end;

  tmestre := DataSet.FieldbyName('RAT_ID').asInteger;

 oFiltro2.oTable := DevolveQuery('SELECT * FROM RATEIODB WHERE RAT_ID = '+inttostr(tmestre)+ ' ORDER BY RAT_ID DESC',
    dmadofinan.PATH_TRABALHO,'',oFiltro2.oTable);
   while not oFiltro2.oTable.eof  do
   begin
        FuncaoSoma(oFiltro2.Campos,oFiltro2.oTable,false);
        oFiltro2.oTable.next;
   end;



 with oFiltro2 do
 begin
      oTable.First;
    //  oTable.Refresh;
 end;

  if not (oFiltro2.oTable.ControlsDisabled ) then  oFiltro2.ColocaTotal;



end;



procedure TFrmRatAprop.MonteGrids;
var
campo : TField;
begin



    with oFiltro do
    begin

     // if oTable.active = false then oTable.Active := true;


      Campos.Clear;
      Campos.Add('DATA');
      Campos.Cabecalho[Campos.Count-1] := 'Data';

      Campos.Add('CENTRO_CRE');
      Campos.Cabecalho[Campos.Count-1] := 'Centro';

    //  Campos.Add('Quant');
    //  Campos.Cabecalho[Campos.Count-1] := 'Base Rateio';

      Campos.Add('Valor');
      Campos.Cabecalho[Campos.Count-1] := '     Valor(R$)';
      Campos.Tamanho[Campos.Count-1] := 15;

      Campos.Add('LOTE');
      Campos.Cabecalho[Campos.Count-1] := 'Lote';


    end;

    with oFiltro2 do
    begin

    if oTable.active = true then oTable.Active := false;

     campo := otable.FindField('NUM_MOD');
     if campo <> nil then
     begin

       campo.OnGetText := tblModeloCodGetText;
       //campo.Size := 15;
     end;

     campo := otable.FindField('CODSER');
     if campo <> nil then
     begin

       campo.OnGetText := tblServicoCodSerGetText;
     //  campo.onSetText := tblServicoCodSerSetText;
       //campo.Size := 20;
     end;



    // if oTable.active = false then oTable.Active := true;


      Campos.Clear;

      Campos.Add('SETOR');
      Campos.Cabecalho[Campos.Count-1] := 'Setor ';

      Campos.Add('CENTRO');
      Campos.Cabecalho[Campos.Count-1] := 'Centro';

      Campos.Add('NUM_MOD');
      Campos.Cabecalho[Campos.Count-1] := 'Modelo';
      Campos.Tamanho[Campos.Count-1] := 18;

      Campos.Add('CODSER');
      Campos.Cabecalho[Campos.Count-1] := 'Evento';
      Campos.Tamanho[Campos.Count-1] := 25;

      Campos.Add('Quant');
      Campos.Cabecalho[Campos.Count-1] := 'Quant.Rateio';
      Campos.Soma[Campos.Count-1] := true;


      Campos.Add('Valor');
      Campos.Cabecalho[Campos.Count-1] := 'Valor Calc.(R$) ';
       Campos.Soma[Campos.Count-1] := true;



      Campos.Add('VLR_FR');
      Campos.Cabecalho[Campos.Count-1] :=  'Vlr Empresa';
       Campos.Soma[Campos.Count-1] := true;


      Campos.Add('VLR_PA');
      Campos.Cabecalho[Campos.Count-1] :=  'Vlr Parceiro';
       Campos.Soma[Campos.Count-1] := true;



    end;
end;



procedure TFrmRatAprop.tbl1ModApropBeforePost(DataSet: TDataSet);
var
bMark : TBookMark;
Total, tdif : double;
velhoCursor : TCursor;
begin



  if DataSet.FieldByName('CENTRO_CRE').isNull or
       DataSet.FieldByName('VALOR').isNull then
  begin
     ShowMessage('Complete Informações');
     Abort;
  end;


  if not( MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;




  if not (DataSet.State in [dsEdit,dsInsert]) then exit;




 velhoCursor := Screen.Cursor;
 Screen.Cursor := crHourGlass;
 oFiltro2.oTable.DisableControls;

 try
   GraveAprop(DataSet);
   oFiltro2.oTable.EnableControls;
   oFiltro2.ColocaTotal;
 except
   ShowMessage('Erro ao operar gravação RAteiodb');
   exit;
 end;

 GraveRegistro(DataSet,dmadofinan.PATH_TRABALHO,'RATEIOCR');

 oFIltro2.DbGrid.Refresh;
 Screen.Cursor := VelhoCursor;
end;


procedure TFrmRatAprop.GraveAprop(DataSet: TDataSet);
var
tvalor, totProd, resto ,maiorvalor, resto100, totProd2: double;

tdoc : string;
//dia,mes,ano:word;
objGleba : TObjGleba;
tGlebas : TStrings;
tamgle, i, ind : integer;
bMark :TBytes;
tsetor, tcentro, thist, tproduto,tlote, tdescprod, tunidprod ,tnummod,tcodser,tsetor_CRE, tcentro_CRE: string;
velhoCursor : TCursor;
tdata : TdateTime;
adoCusparc,adoproduto : TadoDataSet;
begin

velhoCursor := Screen.Cursor;
Screen.Cursor := crHourGlass;

QrOBJETOS := DevolveQuery(' SELECT  MODAPROP.PROD, MODAPROP.DOC, MODAPROP.DESCRI as HIST, AUXAPROP.CENTRO_CRE ,AUXAPROP.SETOR_CRE,AUXAPROP.NUM_MOD_CR,AUXAPROP.CODSER_CRE '+
     ' , AUXAPROP.NUM_MOD ,AUXAPROP.CODSER,AUXAPROP.SETOR_RAT FROM MODAPROP, '+
     '  AUXAPROP WHERE (modAprop.mod_id = auxAprop.mod_ID) '+
     ' AND '+
     ' ( MODAPROP.DOC = '''+TRIM(ObjetoSelecionado)+''')'  +
     ' and (AUXAPROP.CENTRO_CRE = '''+DataSet.FieldByName('CENTRO_CRE').asString+''') ',
     dmadofinan.PATH_TRABALHO,'',QrObjetos);


with QrOBJETOS do
begin
   if RecordCount > 0 then
   begin
      DataSet.FieldByName('SETOR_CRE').asString := fieldbyName('SETOR_CRE').AsString;
      DataSet.FieldByName('NUM_MOD_CR').asString  := fieldbyName('NUM_MOD_CR').AsString;
      DataSet.FieldByName('CODSER_CRE').asString := fieldbyName('CODSER_CRE').AsString;
      DataSet.FieldByName('DOC').asString  := fieldbyName('DOC').AsString;
      DataSet.FieldByName('PROD').asString := fieldbyName('PROD').AsString;
      DataSet.FieldByName('HIST').asString := fieldbyName('HIST').AsString;
   end
   else
   begin
     ShowMessage('Informe de Objetos Incompleto');
     //result := false;
   end;

end;




tProduto := DataSet.FieldbyName('PROD').asString;
tData    := DataSet.FieldbyName('DATA').asDateTime;
tvalor   :=   DataSet.FieldbyName('VALOR').asCurrency;
tdoc     := DataSet.FieldbyName('DOC').asString;
thist    := DataSet.FieldbyName('HIST').asString;
tcentro_cre := DataSet.FieldbyName('CENTRO_CRE').asString;
tsetor_cre := DataSet.FieldbyName('SETOR_CRE').asString;
tlote := DataSet.FieldbyName('LOTE').asString;

while not oFiltro2.oTable.Eof do oFiltro2.oTable.delete;


adoCusparc := TadoDataSet.Create(self);
adoCusparc := DevolveQuery('SELECT * FROM CUSPARC WHERE (DOC = '''+DataSet.FieldByName('DOC').asString+''') '+
  ' AND (DATA BETWEEN  CTOD('''+FormatDateTime('mm/dd/yyyy',frmFiltroRAteio.dtData1.DateTime)+''') AND '+
       ' CTOD('''+FormatDateTime('mm/dd/yyyy',frmFiltroRAteio.dtData2.DateTime)+''') )ORDER BY DOC,DATA',
                  dmadofinan.PATH_TRABALHO,'',adoCusparc);



with adoCusparc do
begin
   while (not eof)
   do
   begin
     if (tproduto <> '') and (tproduto <> FieldbyName('PROD').asString) then
     begin
        next;
        continue;
     end;
     if (trim(tLote) <> trim(FieldbyName('CODSER_CRE').asString)) then
     begin
        next;
        continue;
     end;
     if (trim(tcentro_cre) <> trim(FieldbyName('CENTRO_CRE').asString)) then
     begin
        next;
        continue;
     end;
     tsetor := '';
     QrObjetos.First;
     while not QrObjetos.eof do
     begin
        if (QrObjetos.FieldbyName('SETOR_RAT').asString = FieldbyName('SETOR').asString) then
        begin
            tsetor := QrObjetos.FieldbyName('SETOR_RAT').asString;
            break;
        end;
        QrObjetos.Next;
     end;

     if tsetor <> '' then
     begin
        DeleteRegistro(adocusparc,dmadofinan.Path_Trabalho,'CUSPARC');
        delete;
     end
     else
       next;
   end;
end;



if tvalor = 0 then exit;


tGlebas := TStringList.Create;
totprod := 0;
totprod2 := 0;
tGlebas.Clear;

adoProduto := TadoDataSet.Create(self);
adoProduto := DevolveQuery('SELECT * FROM CUSPARC WHERE  '+
  ' (DATAP BETWEEN  CTOD('''+FormatDateTime('mm/dd/yyyy',frmFiltroRAteio.dtData1.DateTime)+''') AND '+
       ' CTOD('''+FormatDateTime('mm/dd/yyyy',frmFiltroRAteio.dtData2.DateTime)+''') )ORDER BY DATAP ',
                  dmadofinan.PATH_TRABALHO,'',adoProduto);

with adoProduto do
begin
   while (not eof)
   do
   begin
     tsetor := '';
     QrObjetos.First;
     while not QrObjetos.eof do
     begin
        if (QrObjetos.FieldbyName('SETOR_RAT').asString = FieldbyName('SETOR').asString) then
        begin
            tsetor := QrObjetos.FieldbyName('SETOR_RAT').asString;
            break;
        end;
        QrObjetos.Next;
     end;

     if tsetor = '' then
     begin
        Next;
        Continue;
     end;
     if (tproduto <> '') and (tproduto <> FieldbyName('PROD').asString) then
     begin
        next;
        continue;
     end;
     if (tlote <> '') and (trim(tLote) <> trim(FieldbyName('LOTE').asString)) then
     begin
        next;
        continue;
     end;
     totprod := totprod +(FieldbyName('QUANT_FR').asFloat + FieldbyName('QUANT_PA').asFloat
                 + FieldbyName('QUANT_RI').asFloat);
     i :=  tGlebas.IndexOf(FieldbyName('GLEBA').asString);
     if i = -1 then
     begin
        objGleba := TObjGleba.Create;
        objGleba.Setor    := '';
        objGleba.Quant_FR := 0;
        objGleba.Quant_PA := 0;
        tGlebas.AddObject(FieldbyName('GLEBA').asString,
              objGleba);
        i := (tGlebas.Count-1);
     end
     else
        objGleba := TObjGleba(tglebas.Objects[i]);

     objGleba.setor := FieldbyName('SETOR').asString;
     objGleba.Quant_FR := objGleba.Quant_FR + FieldbyName('QUANT_FR').asFloat;
     objGleba.Quant_PA := objGleba.Quant_PA + FieldbyName('QUANT_PA').asFloat
                 + FieldbyName('QUANT_RI').asFloat;
     objGleba.Quant_RI := objGleba.Quant_RI  + FieldbyName('QUANT_RI').asFloat;

     tglebas.Objects[i] := objGleba;
     next;

   end;
end;

AdoProduto.Destroy;

if TotProd = 0 then begin
with oFiltro2 do
begin
   for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
          Campos.Total[i] := 0;
end;

end;

totProd2 := totProd;


resto := tvalor;
resto100 := 100;
maiorvalor := 0;
BMark := nil;
tsetor := '';
tnummod := '';
tcodser := '';
for i := 0 to (tglebas.Count -1) do
begin
  objGleba := TObjGleba(tglebas.Objects[i]);
  if tsetor <>  objGleba.setor then
  begin
    tnummod := '';
    tcodser := '';
    QrObjetos.First;
    while not QrObjetos.eof do
    begin
      if (QrObjetos.FieldbyName('SETOR_RAT').asString = objGleba.setor) then
      begin
        tnummod := QrObjetos.FieldbyName('NUM_MOD').asString;
        tcodser := QrObjetos.FieldbyName('CODSER').asString;
        break;
      end;
      QrObjetos.Next;
    end;
    tsetor :=  objGleba.setor;
  end;
  if (objGleba.quant_Pa = 0) and (objGleba.quant_fr = 0) then continue;

  oFiltro2.oTable.Append;
  oFIltro2.oTable.Fieldbyname('CENTRO').AsString := tglebas.Strings[i];
  oFIltro2.oTable.FieldbyName('SETOR').asString := objGleba.setor;
  oFIltro2.oTable.fieldbyName('RAT_ID').asInteger := DataSet.FieldByName('RAT_ID').AsInteger;
  oFIltro2.oTable.fieldbyName('DATA').asDateTime :=  DataSet.FieldByName('DATA').AsDateTime;
  oFIltro2.oTable.Fieldbyname('DOC').AsString    := tdoc;
  oFIltro2.oTable.Fieldbyname('PROD').AsString   := tproduto;
  oFIltro2.oTable.Fieldbyname('PARC').AsString   := 'N';
  oFIltro2.oTable.FieldbyName('NUM_MOD').asString := tnummod;
  oFIltro2.oTable.FieldbyName('CODSER').asString := tcodSer;
  oFIltro2.oTable.fieldbyName('CENTRO_CRE').asString :=  DAtaSet.FieldByName('CENTRO_CRE').AsString;
  oFIltro2.oTable.fieldbyName('SETOR_CRE').asString :=  DataSet.FieldByName('SETOR_CRE').AsString;
  oFIltro2.oTable.fieldbyName('NUM_MOD_CR').asString :=  DataSet.FieldByName('NUM_MOD_CR').AsString;
  oFIltro2.oTable.fieldbyName('CODSER_CRE').asString :=  DataSet.FieldByName('CODSER_CRE').AsString;
  oFIltro2.oTable.Fieldbyname('PROD').AsString   := tproduto;
  oFIltro2.oTable.FieldbyName('HIST').asString := tHist+' '+tdescProd;
  if (objGleba.quant_Pa <> 0) then
  begin
      oFIltro2.oTable.Fieldbyname('PARC').AsString   := 'P';
      oFIltro2.oTable.Fieldbyname('BASERAT_PA').asCurrency   := ((objGleba.quant_PA/totProd)* 100);
      oFIltro2.oTable.Fieldbyname('VLR_PA').asCurrency := ((objGleba.quant_PA/totProd)* tvalor);
      oFIltro2.oTable.Fieldbyname('QUANT_PA').AsFloat := objGleba.quant_PA;
  end;
  if (objGleba.quant_fr <> 0) then
  begin
     oFIltro2.oTable.Fieldbyname('BASERAT_FR').AsCurrency   := ((objGleba.quant_fr/totProd)* 100);
     oFIltro2.oTable.Fieldbyname('VLR_FR').asCurrency := ((objGleba.quant_fr/totProd)* tvalor);
     oFIltro2.oTable.Fieldbyname('QUANT_FR').asFLoat := objGleba.quant_FR;
  end;
  oFIltro2.oTable.Fieldbyname('VALOR').asCurrency  := oFIltro2.oTable.Fieldbyname('VLR_PA').asCurrency
                       + oFIltro2.oTable.Fieldbyname('VLR_FR').asCurrency;
   oFIltro2.oTable.Fieldbyname('QUANT').asFloat  := oFIltro2.oTable.Fieldbyname('QUANT_PA').asFloat
                       + oFIltro2.oTable.Fieldbyname('QUANT_FR').asFloat;
  oFIltro2.oTable.Fieldbyname('BASERAT').asCurrency  := oFIltro2.oTable.Fieldbyname('BASERAT_PA').asCurrency
                       + oFIltro2.oTable.Fieldbyname('BASERAT_FR').asCurrency;

  resto := resto - oFIltro2.oTable.Fieldbyname('VALOR').asCurrency;
  resto100 := resto100 - oFIltro2.oTable.Fieldbyname('BASERAT').asCurrency;
  GraveRegistro(oFIltro2.oTable,dmadofinan.PATH_TRABALHO,'RATEIODB');

  oFIltro2.oTable.Post;
  if oFIltro2.oTable.Fieldbyname('VALOR').asCurrency  > maiorValor then
  begin
      MaiorValor :=  oFIltro2.oTable.Fieldbyname('VALOR').asCurrency;
      bmark := oFIltro2.oTable.GetBookMark;
  end;

end;

if (resto <> 0) and (bMark <> nil) then
begin
    oFIltro2.oTable.GotoBookmark(Bmark);
    oFIltro2.oTable.Edit;
    oFIltro2.oTable.Fieldbyname('VALOR').asCurrency  :=
       oFIltro2.oTable.Fieldbyname('VALOR').asCurrency + resto;
    oFIltro2.oTable.Fieldbyname('VLR_FR').asCurrency  :=
       oFIltro2.oTable.Fieldbyname('VLR_FR').asCurrency + resto;
    oFIltro2.oTable.Fieldbyname('BASERAT').asCurrency  :=
       oFIltro2.oTable.Fieldbyname('BASERAT').asCurrency + resto100;
    oFIltro2.oTable.Fieldbyname('BASERAT_FR').asCurrency  :=
       oFIltro2.oTable.Fieldbyname('BASERAT_FR').asCurrency + resto100;
    GraveRegistro(oFIltro2.oTable,dmadofinan.PATH_TRABALHO,'RATEIODB');
    oFIltro2.oTable.Post;
end;


  // Começa o processo de rateio propriamente dito



if Bmark <> nil then  oFiltro2.otable.FreeBookmark(BMark);


with oFiltro2 do
begin
   for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
          Campos.Total[i] := 0;
end;

with oFiltro2.oTable do
begin
   First;
   while not eof do
   begin
      FuncaoSoma(oFiltro2.Campos,oFiltro2.oTable,false);
      if (FieldbyName('VLR_Pa').asCurrency <> 0) then
      begin
         AdoCusParc.Append;
         AdoCusParc.Fieldbyname('DATA').AsDateTime := Fieldbyname('DATA').AsDateTime;
         AdoCusParc.Fieldbyname('DOC').AsString    := Fieldbyname('DOC').AsString;
         AdoCusParc.Fieldbyname('CENTRO').AsString := Fieldbyname('CENTRO').AsString;
         AdoCusParc.FieldbyName('SETOR').asString := FieldbyName('SETOR').asString;
         AdoCusParc.Fieldbyname('PARC').AsString   := 'P';
         AdoCusParc.Fieldbyname('PROD').AsString   := Fieldbyname('PROD').AsString;
         AdoCusParc.FieldbyName('HIST').asString := FieldbyName('HIST').asString;
         AdoCusParc.FieldbyName('CODSER_CRE').asString := tlote;
         AdoCusParc.FieldbyName('SETOR_CRE').asString := FieldbyName('SETOR_CRE').asString;
         AdoCusParc.FieldbyName('CENTRO_CRE').asString := FieldbyName('CENTRO_CRE').asString;

         AdoCusParc.Fieldbyname('BASERAT').AsCurrency   := Fieldbyname('BASERAT_PA').AsCurrency;
         AdoCusParc.Fieldbyname('VALOR').AsCurrency := Fieldbyname('VLR_PA').AsCurrency;
         AdoCusParc.Fieldbyname('QUANT').AsFloat := Fieldbyname('QUANT_PA').AsFloat;
         GraveRegistro(adocusparc,dmadofinan.Path_Trabalho,'CUSPARC');
         AdoCusParc.Post;
      end;
      if (Fieldbyname('VLR_FR').AsCurrency <> 0) then
      begin
         AdoCusParc.Append;
         AdoCusParc.Fieldbyname('DATA').AsDateTime := Fieldbyname('DATA').AsDateTime;
         AdoCusParc.Fieldbyname('DOC').AsString    := Fieldbyname('DOC').AsString;
         AdoCusParc.Fieldbyname('CENTRO').AsString := Fieldbyname('CENTRO').AsString;
         AdoCusParc.FieldbyName('SETOR').asString := FieldbyName('SETOR').asString;
         AdoCusParc.Fieldbyname('PARC').AsString   := 'N';
         AdoCusParc.Fieldbyname('PROD').AsString   := Fieldbyname('PROD').AsString;
         AdoCusParc.FieldbyName('HIST').asString := FieldbyName('HIST').asString;
         AdoCusParc.FieldbyName('CODSER_CRE').asString := tlote;
         AdoCusParc.FieldbyName('SETOR_CRE').asString := FieldbyName('SETOR_CRE').asString;
         AdoCusParc.FieldbyName('CENTRO_CRE').asString := FieldbyName('CENTRO_CRE').asString;
         AdoCusParc.Fieldbyname('BASERAT').AsCurrency   := Fieldbyname('BASERAT_FR').AsCurrency;
         AdoCusParc.Fieldbyname('VALOR').AsCurrency := Fieldbyname('VLR_FR').AsCurrency;
         AdoCusParc.Fieldbyname('QUANT').AsFloat := Fieldbyname('QUANT_FR').AsFloat;
          GraveRegistro(adocusparc,dmadofinan.Path_Trabalho,'CUSPARC');
         AdoCusParc.Post;
       end;
       next;
   end;
   First;
end;

//if dmTRab.tblCusParc.active = true then dmTRab.tblCusParc.active := false;
// Gravação Do CustPArc

adoCusparc.Destroy;



end;






procedure TFrmRatAprop.tbl2AuxApropBeforePost(DataSet: TDataSet);
begin
//
end;

procedure TFrmRatAprop.tbl2AuxApropAfterPost(DataSet: TDataSet);
var
 tdif : double;
begin
  QrTotDeb := DevolveQuery('SELECT RAT_ID, SUM(QUANT) as TotQuant, SUM(VALOR) as TotVALOR FROM RATEIODB '+
               ' WHERE RAT_ID = '+  INTTOSTR(oFiltro.oTable.FieldbyName('RAT_ID').asInteger) + ' GROUP BY RAT_ID ',
            '',dmadofinan.PATH_TRABALHO,QrTotDeb);

end;

procedure TFrmRatAprop.tbl2AuxApropNewRecord(DataSet: TDataSet);
begin
  DataSet.fieldbyName('RAT_ID').asInteger := oFiltro.oTable.FieldByName('RAT_ID').AsInteger;

end;


procedure TFrmRatAprop.tbl1ModApropNewRecord(DataSet: TDataSet);
var
prox : integer;
begin
  prox := 0;
  QrRateioCR := DevolveQuery('SELECT MAX(RAT_ID) FROM RATEIOCR',dmadofinan.PATH_TRABALHO,'',QrRateioCr);
  with QrRateioCR do
  begin
    if RecordCount > 0 then
       prox := FieldbyName('RAT_ID').ASInteger;
  end;
  DataSet.FieldByName('RAT_ID').AsInteger := (prox  + 1);
  DataSet.fieldbyName('DATA').asDateTime :=  frmFiltroRateio.dtData2.Date;
  DataSet.FieldbyName('DOC').AsString := ObjetoSelecionado;
  DataSet.FieldbyName('PROD').AsString :=  TobjDoc(frmFiltroRateio.cbObjetos.Items.Objects[frmFiltroRateio.cbObjetos.ItemIndex]).tnum;

end;

procedure TFrmRatAprop.tblBeforeDelete(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Exclusão?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
   begin
     Abort;
   end;
  if DataSet.Name = 'tblRatCre' then
  begin
     if oFiltro2.oTable.RecordCount > 0 then
     begin
        ShowMessage('Zere Primeiro o Valor do Crédito');
        Abort;
        exit;
     end;
  end
  else
  begin
     FuncaoSub(oFiltro2.Campos,DataSet,false);
     oFiltro2.ColocaTotal;
  end;
  DeleteRegistro(DataSet,dmadofinan.PATH_TRABALHO,'RATEIOCR');
end;




procedure TFrmRatAprop.tblServicoCodSerGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin

     text := ServicoDesc((Sender as TStringField).value)
end;

procedure TFrmRatAprop.tblModeloCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin

     text := ModeloDesc((Sender as TStringField).value)
end;

procedure TFrmRatAprop.tblProdGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin
     text := ProdutoDesc((Sender as TStringField).value)
end;


procedure TFrmRatAprop.tblSetorGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
begin
  text := (Sender as TStringField).value + ' ' +SetorDesc((Sender as TStringField).value);
end;
procedure TFrmRatAprop.tblCentroGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
begin
    text := (Sender as TStringField).value + ' ' +GlebaDesc((Sender as TStringField).value);
end;




procedure TFrmRatAprop.tblTpRateioGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
begin

end;


{procedure TFrmRatAprop.tblServicoCodSerSetText(Sender: TField; const Text: String);
begin
  if DBCBServicos.Items.IndexOf(Text) <> -1 then
     (Sender as TStringField).value := TObjDoc(DBCBServicos.Items.Objects[DBCBServicos.Items.IndexOf(Text)]).tdoc
  else
     (Sender as TStringField).value := text;

end;

procedure TFrmRatAprop.tblModeloCodSetText(Sender: TField; const Text: String);
begin
  if DBCBModelo.Items.IndexOf(Text) <> -1 then
     (Sender as TStringField).value := TObjDoc(DBCBModelo.Items.Objects[DBCBModelo.Items.IndexOf(Text)]).tdoc
  else
     (Sender as TStringField).value := text;

end;

procedure TFrmRatAprop.tblSetorSetText(Sender: TField;
  const Text: String);
begin
  if text <> '' then
     TStringField(Sender).value := copy(text,1,TAM_SETOR)
  else
     TStringField(Sender).value  := '';
end;
}

procedure TFrmRatAprop.tblGLEBASetText(Sender: TField;
  const Text: String);
begin
  if text <> '' then
     TStringField(Sender).value := copy(text,1,TAM_GLEBA)
  else
     TStringField(Sender).value  := '';
end;

// Movest




{procedure TFrmRatAprop.DBCbServicosEnter(Sender: TObject);
var
objguarde : TObjDoc;
begin

  with Sender as TDBComboBox do  begin
     if (Items.Count > 0) and (Items.Objects[0] <> nil) and (oFiltro2.otable.FieldbyName('NUM_MOD').asString =
         TObjDoc(Items.Objects[0]).tnum) then
        EXIT
     else
        Items.Clear;
  end;


//  if Verifique_Cod(DBCBSetores,Copy(DBCBSetores.text,1,TAM_SETOR)) = -1  then exit;
  with Sender as TDBComboBox do
  begin
       with QrServico do
       begin
          Active := false;
          ParambyName('PNum').AsString := oFiltro2.otable.FieldbyName('NUM_MOD').asString;
          Active := true;
          First;
          while not eof do
          begin
            objGuarde := TObjDoc.Create;
             objGuarde.tnum :=  oFiltro2.otable.FieldbyName('NUM_MOD').asString;
             objGuarde.tdoc := fieldbyName('CodServ').asString;
             Items.AddObject(fieldbyName('DescServ').asString,objGuarde);
             next;
         end;
         Active := false;
       end;

  end;

end;


procedure TFrmRatAprop.DBCBSetoresChange(Sender: TObject);
begin
DBCBGlebas.Clear;
DBCBGlebas.Text := '';
DBCBGlebas.Field.asString := '';

end;

procedure TFrmRatAprop.DBCBGlebasEnter(Sender: TObject);
begin
with Sender as TDBComboBox do if (Items.Count > 0) then EXIT;
if Verifique_Cod(DBCBSetores,Copy(DBCBSetores.text,1,TAM_SETOR)) = -1  then exit;
  Preencha_CbCentro(TCustomComboBox(Sender),TObjDoc(DBCBSetores.Items.Objects[DBCBSetores.ItemIndex]).tdoc);
end;


procedure TFrmRatAprop.DBcbModelo2Change(Sender: TObject);
begin

end;



procedure TFrmRatAprop.DBCbServicos2Enter(Sender: TObject);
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
       with QrServico do
       begin
          Active := false;
          ParambyName('PNum').AsString :=oFiltro2.otable.FieldbyName('NUM_MOD').aSsTRING;
          Active := true;
          First;
          while not eof do
          begin
             objGuarde := TObjDoc.Create;
             objGuarde.tdoc := fieldbyName('CodServ').asString;
             Items.AddObject(fieldbyName('DescServ').asString,objGuarde);
             next;
         end;
         Active := false;
       end;

  end;

end;

procedure TFrmRatAprop.Valide_Modelo(Sender: TField);
begin
  with sender as TField do
  begin
    if (text = '') and  (dbcbModelo.Text = '') then exit;
    if dbcbModelo.Items.IndexOf(dbcbModelo.text) = - 1 then
       raise ERangeError.CreateFmt('Modelo Invalido',[]);
  end;

end;
procedure TFrmRatAprop.Valide_Servico(Sender: TField);
begin
  with sender as TField do
          begin
    if (text = '') and (dbcbServicos.Text = '') then exit;
    if dbcbServicos.Items.IndexOf(dbcbServicos.text) = - 1 then
       raise ERangeError.CreateFmt('Servico Invalido',[]);
  end;
end;

procedure TFrmRatAprop.Valide_Setor(Sender: TField);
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

procedure TFrmRatAprop.Valide_Gleba(Sender: TField);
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
{procedure TFrmRatLanc.Valide_Modelo2(Sender: TField);
begin
  with sender as TField do
  begin
    if (text = '') and  (dbcbModelo_Est.Text = '') then exit;
    if dbcbModelo_est.Items.IndexOf(dbcbModelo_Est.text) = - 1 then
       raise ERangeError.CreateFmt('Modelo Invalido',[]);
  end;

end;
procedure TFrmRatLanc.Valide_Servico2(Sender: TField);
begin
  with sender as TField do
  begin
    if (text = '') and (dbcbServicos_Est.Text = '') then exit;
    if dbcbServicos_Est.Items.IndexOf(dbcbServicos_Est.text) = - 1 then
       raise ERangeError.CreateFmt('Servico Invalido',[]);
  end;
end;

}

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
procedure TFrmRatAprop.SairUpdate(Sender: TObject);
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


procedure TFrmRatAprop.DBGFiltro2Enter(Sender: TObject);
begin
  if (oFiltro.oTable.Eof and oFiltro.oTable.bof) then
  begin
     SelectNext(Sender as TWincontrol,true,true);
     exit;
  end;

 // EditeDados := nil;
 //  dsDados.DataSet :=  nil;


 if (dsDados.Dataset <> nil) and(dsDados.Dataset.State in dsEditModes)
     and (dsDados.name <> DsDebito.name) then abort;

 (Sender as TDBGrid).color := clwhite;
  inherited;

  EditeDados := nil;
 // dsDados :=  DsDebito;

end;



procedure TFrmRatAprop.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  inherited;
  if (dsDados.DataSet <> nil) and (not (dsDados.DataSet.state in [dsBrowse])) then
     abort;
  Action := CAFREE;
end;

procedure TFrmRatAprop.Action1Execute(Sender: TObject);
begin

  if (dsDados.Dataset <> nil) then
  begin
    if (dsDados.Dataset.State in dsEditModes)then
       (Sender as TAction).enabled := false
    else  (Sender as TAction).enabled := true;
  end
  else
   (Sender as TAction).enabled := true;

  Close;
end;

procedure TFrmRatAprop.DBGFiltroEnter(Sender: TObject);
begin

   if (dsDados.Dataset <> nil) and(dsDados.Dataset.State in dsEditModes)
     and (dsDados.name <> DsCredito.name) then abort;

 //(Sender as TDBGrid).color := clwhite;
  inherited;

  EditeDados := EditeFiltro;
  dsDados :=  DsCredito;

end;


{procedure TFrmRatAprop.SetEdit_AtualTotal(Sender: TField; const Text: String);
var
tvalor : double;
begin
 try
   tvalor := checkstrtofloat(text);
 except
   raise ERangeError.CreateFmt('Não é um número válido',[]);
 end;
  with Sender as TFloatField do
  begin

       IndFuncaoSoma(oFiltro2.Campos,'QUANT',value,false,false);
       IndFuncaoSoma(oFiltro2.Campos,'QUANT',tvalor,true,false);

     try
      value := tvalor;
     except
         IndFuncaoSoma(oFiltro2.Campos,'QUANT',value,true,false);
         IndFuncaoSoma(oFiltro2.Campos,'QUANT',tvalor,false,false);
     end;


  end;
  inherited;
end;


procedure TFrmRatAprop.Change_AtualTotal(Sender: TField);
var
tvalor : double;
begin
  with Sender as TField do
  begin
    with oFiltro2 do
       if (Campos.IndexOf(FieldName) <> -1) and
          Campos.Soma[Campos.IndexOf(FieldName)] then
          ColocaTotal;
  end;



end;




procedure TFrmRatAprop.Valide_RangeDetalhe(Sender: TField);
var
ttotal,tvalor : double;
begin
  with sender as TField do
  begin
    if oFiltro.otable.Eof then
          oFiltro.otable.GotoAtual;
       with oFiltro2 do
       if (Campos.IndexOf(FieldName) <> -1) and
          Campos.Soma[Campos.IndexOf(FieldName)] and
           Emaior(Campos.Total[Campos.IndexOf(FieldName)],oFiltro.otable.FieldByName(FieldName).asFloat) then
             raise
               ERangeError.CreateFmt('Número Ultrapassa  Mestre',[oFiltro.otable.FieldByName(FieldName).asFloat]);

  end;

end;

}



procedure TFrmRatAprop.DBGFiltro2Exit(Sender: TObject);
begin
  EditeDados := EditeFiltro;
  dsDados :=  DsCredito;

  inherited;
end;






procedure TFrmRatAprop.DataSetDelete1Update(Sender: TObject);
begin
  if  (dsDados <> nil) and (dsdados.DataSet <> nil) and
     not (dsDados.Dataset.State in dsEditModes) and
      (UpperCase(dsdados.DataSet.Name) = 'TBLRATCRE') then
     (Sender as TAction).enabled := true

  else
   (Sender as TAction).enabled := false;


end;

end.
