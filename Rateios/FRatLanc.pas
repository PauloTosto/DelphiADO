unit FRatLanc;

interface

uses
    Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, DBCtrls, Grids, DBGrids, ExtCtrls, NTableAdo, Db, //DbTables,
  Buttons,   funcoes_prev, uFormPad,funcoes_parceria,   Funcoes_Edite,
  ComCtrls, ToolWin, DBActns, ActnList, ImgList, Menus, Data.Win.ADODB,funcoes_server,funcoes_conversao,
  System.Actions,eventos_finan;   //DBFuncoes,
                                    //dbfuncoes,

type
  TObjParcIns = class(TObject)
    Quant_PA : double;
    QUANT_FR : double;
    VLR_PA : double;
    VLR_FR : double;
    tprod : string;
  end;

  TFrmRatLanc = class(TFrmPadrao1)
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
    sgTotais: TStatusBar;
    lbPeriodo: TLabel;
    ToolButton11: TToolButton;
    DataSetEdit2: TDataSetEdit;
    QrTotDeb: TADODataSet;
    procedure tbl1ModApropBeforePost(DataSet: TDataSet);
    procedure tbl1ModApropNewRecord(DataSet: TDataSet);

    procedure tbl2AuxApropNewRecord(DataSet: TDataSet);
    procedure tbl2AuxApropBeforePost(DataSet: TDataSet);
    procedure tbl2AuxApropAfterPost(DataSet: TDataSet);
    procedure tblBeforeDelete(DataSet: TDataSet);
    procedure tblAfterCancel(DataSet: TDataSet);
    procedure tblBeforeCancel(DataSet: TDataSet);



    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
    procedure DBGFiltro2Enter(Sender: TObject);

    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure Action1Execute(Sender: TObject);
    procedure DBGFiltroEnter(Sender: TObject);
    procedure DataSetEdit2Update(Sender: TObject);
    procedure DataSetEdit2Execute(Sender: TObject);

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


//    procedure Valide_Modelo2(Sender: TField);
 //   procedure Valide_Servico2(Sender: TField);
    procedure MonteGrids;

    procedure DBCbServicosEnter(Sender: TObject);
    procedure DBCBGlebasEnter(Sender: TObject);

    procedure DBCBSetoresChange(Sender: TObject);
    procedure DBcbModeloChange(Sender: TObject);

    procedure DBCbServicos2Enter(Sender: TObject);
    procedure DBcbModelo2Change(Sender: TObject);
    procedure MonteEdits;

    procedure SetEdit_AtualTotal(Sender: TField; const Text: String);
    procedure Change_AtualTotal(Sender: TField);
    procedure Valide_RangeDetalhe(Sender: TField);

    function Grave(DataSet:TDATASET):Boolean;


  public
    // para restriçoes vindas do chamador

    oFiltro : TAdoFiltroEspecial;
    oFiltro2 : TAdoFiltroEspecial;

    Prox : Integer;
    Atualize : Boolean;

    oParceria: TdadosParceiro;
    adoCusparc:TAdoDataSet;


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

    function ValoresParc(DataSet : TDataSet):TObjParcIns;
    { Public declarations }
  end;

  TObjDOc = class(TObject)
    tDoc, tnum , tsetor, tcodser : string;
  end;



const
  TAM_SETOR = 2;
  TAM_GLEBA = 4;



  CENTRO_CR_ = 1;
  QUANT_CR_ = 2;
  VALOR_CR_ = 3;



  Setor_DB_ = 0;
  Gleba_DB_ = 1;
  Modelo_DB_ = 2;
  Servico_DB_ = 3;
  QUANT_DB_ = 4;
  VALOR_DB_ = 5;




var
  FrmRatLanc: TFrmRatLanc;

implementation
Uses  fFiltroRateio, u_dmadofinan;//, dmfinanc;dmtrabalho,
{$R *.DFM}

procedure TFrmRatLanc.FormCreate(Sender: TObject);
var

OBJguarde : TObjDoc;

begin

 oParceria := TdadosParceiro.create();
   adoCusparc:=TAdoDataSet.Create(self);
 Atualize := false;
 lbPeriodo.AutoSize := true;

 ObjetoSelecionado :=  copy(FrmFiltroRateio.cbObjetos.Items[FrmFiltroRateio.cbObjetos.ItemIndex],1,4);
 lbPeriodo.Caption :=  FrmFiltroRateio.cbObjetos.Items[FrmFiltroRateio.cbObjetos.ItemIndex];
 lbPeriodo.Caption := lbPeriodo.Caption + '       '+'Periodo:'+FormatDateTime('dd/mm/yyyy',FrmFiltroRateio.dtData1.Date)+ ' a '+
                                FormatDateTime('dd/mm/yyyy',FrmFiltroRateio.dtData2.Date);

 oFiltro := TAdoFiltroEspecial.Create(self);

 oFiltro2 := TAdoFiltroEspecial.Create(self);
 EditeFiltro2 := TArmeEdicao.Create(self,DBGFiltro2);
 EditeFiltro := TArmeEdicao.Create(self,DBGFiltro);

 otblRateioCr := DevolveQuery('Select * from RATEIOCR WHERE id = null',dmadofinan.PATH_TRABALHO,'',otblRateioCr);
 tblRateioDb := DevolveQuery('Select * from RATEIODB WHERE id = null',dmadofinan.PATH_TRABALHO,'',tblRateioDB);
// DsCredito.DataSet  := otblRateioCr;

  with oFiltro  do
  begin
     oTable := otblRateioCr;
     oTable.Name := 'tblRatCre';
     DsCredito.DAtaSet := oTAble;
     oTable.BeforePost  := tbl1ModApropBeforePost;
     oTable.OnNewRecord := tbl1ModApropNewRecord;
     oTable.BeforeDelete  := tblBeforeDelete;
  end;





  DsDebito.DataSet  := tblRateioDB;

  with oFiltro2  do
  begin
     oTable := tblRateioDb;
     oTable.Name := 'tblRatDebito';
     DsDebito.DAtaSet := oTAble;
     oTable.BeforePost  := tbl2AuxApropBeforePost;
     oTable.OnNewRecord := tbl2AuxApropNewRecord;
     oTable.AfterPost   := tbl2AuxApropAfterPost;
     oTable.BeforeDelete  := tblBeforeDelete;
     oTable.BeforeCancel  := tblBeforeCancel;
     oTable.AfterCancel  := tblAfterCancel;
  end;



  DBGFiltro.DataSource := DsCredito;




//MeuPrimeiro := 0;







{  with QrTotDeb do
  begin
    close;
    databasename := 'DBTRABALHO';
    params.clear;
    Params.CreateParam(ftInteger,'PRAT_ID',ptunKnown);
    With SQL do
    begin
     Clear;
     Add('SELECT  SUM(QUANT) as TotQuant, SUM(VALOR) as TotVALOR ');
     ADD(' , SUM(VLR_FR) as TotFR, SUM(VLR_PA) as TotPa FROM RATEIODB ');
     Add('where ');
     Add('( RAT_ID = :PRAT_ID ) ' );
    end;
    prepare;

  end;


  with QrOBJETOS do
  begin
    params.clear;
    With SQL do
    begin
     Clear;

     Add(' SELECT DISTINCT AUXAPROP.CENTRO_CRE ,AUXAPROP.SETOR_CRE,AUXAPROP.NUM_MOD_CR,AUXAPROP.CODSER_CRE FROM MODAPROP ');
     ADD(' inner join AUXAPROP on (modAprop.mod_id = auxAprop.mod_ID) ');
     Add(' where ');
     Add(' ( MODAPROP.TPRATEIO = '+FrmFiltroRateio.TipoRateio+')'  );
     Add(' order by AUXAPROP.CENTRO_CRE');
    end;
    prepare;
  end;




with QrServico do
  begin
     Params.CreateParam(ftString,'PNUM',ptunKnown);
     With SQL do
     begin
       Clear;
       Add('SELECT NUM,SEQ,COD," as Descricao,Serv.Cod as Codserv, " as DescServ,TIPO,PROD FROM MODELO ');
       Add('INNER JOIN "SERVIC.DBF" SERV ON (MODELO.COD = SERV.COD)');
       Add(' where ');
       Add(' ( NUM =  :PNUM)');
       Add('and ( COD <> "" )' );
       Add(' order by SERVSC"');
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


 if OFiltro.Otable.Active = true then   OFiltro.Otable.Active := false;
 if OFiltro2.Otable.Active = true then OFiltro2.Otable.Active := false;
 oFiltro.oTable.AfterScroll := nil;



 DsCredito.DataSet.active := true;
 DsDebito.DataSet.active := true;

 // Entra Aqui?


 MudeFiltro1;
 oFiltro.oTable.AfterScroll := FiltroMude2;

 oFiltro.oTable.EnableControls;
 oFiltro2.oTable.EnableControls;



//DsDebito.DataSet.Active := true;

with dbCbModelo do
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

Dmadofinan.AtualQuery('MODELO');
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
 DataSource := DsDebito;
 DataField := 'CODSER';
 CharCase := ecuppercase;
 Field.onSetText := tblServicoCodSerSetText;
 onEnter := DBCbServicosEnter; // verifica necessidade de recarregar ITems pela alteraçOes no modelo
end;

{with dbCbServicos_est do
begin
 Sorted := true;
 DataSource := DsDebito;
 DataField := 'CODSER';
 CharCase := ecuppercase;
 Field.onSetText := tblServico2CodSerSetText;
 onEnter := DBCbServicos2Enter; // verifica necessidade de recarregar ITems pela alteraçOes no modelo
end;}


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
     if Active = false then Active := true;
     first;
     while not eof do
     begin
       objguarde := TObjDoc.Create;
       objguarde.tDoc := fieldbyName('CENTRO_CRE').AsString;
       Items.AddObject(fieldbyName('CENTRO_CRE').AsString+' ' + GLEBADEsc(fieldbyName('CENTRO_CRE').AsString),objguarde);
       next;
     end;
   end;
end;



with dbCbGlebas do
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
     dbCbProdutos.Items.AddObject(fieldbyName(C').asString,OBJguarde);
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

procedure TFrmRatLanc.FormDestroy(Sender: TObject);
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
  oParceria.Destroy;
  adoCusparc.Destroy;
end;



procedure TFrmRatLanc.MonteEdits;
begin

   dbCBModelo.Field.onValidate := Valide_Modelo;
   dbCBServicos.Field.onValidate := Valide_Servico;
   dbCBSetores.Field.onValidate := Valide_Setor;
   dbCBGlebas.Field.onValidate := Valide_Gleba;

 {  dbCBModelo_est.Field.onValidate := Valide_Modelo2;
   dbCBServicos_Est.Field.onValidate := Valide_Servico2;}


   with EditeFiltro do
    begin
     Clear;
     Add('');
       Cabecalho[Count-1,0] := DBGFiltro.Columns[CENTRO_CR_].Title.caption;
       OEdite[Count-1,0] := dbCbCentroCR;

     Add('');

       Cabecalho[Count-1,0] := DBGFiltro.Columns[QUANT_CR_].Title.caption;
       OEdite[Count-1,0] := CrieDBEDit(DBGFiltro.Columns[QUANT_CR_]);

       //(OEdite[Count-1,0] as TDBEdit).Field.onSetText := SetEdit_AtualTotal;
       //(OEdite[Count-1,0] as TDBEdit).Field.onChange := Change_AtualTotal;

       Cabecalho[Count-1,1] := DBGFiltro.Columns[VALOR_CR_].Title.caption;
       OEdite[Count-1,1] := CrieDBEDit(DBGFiltro.Columns[VALOR_CR_]);
      (OEdite[Count-1,1] as TDBEdit).Width := (OEdite[Count-1,1] as TDBEdit).Width + 18;
       //(OEdite[Count-1,1] as TDBEdit).Field.onSetText := SetEdit_AtualTotal;
      // (OEdite[Count-1,1] as TDBEdit).Field.onChange := Change_AtualTotal;
    end;

    with EditeFiltro2 do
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
     {  (OEdite[Count-1,1] as TDBEdit).Field.onSetText := SetEdit_AtualTotal;
       (OEdite[Count-1,1] as TDBEdit).Field.onChange := Change_AtualTotal;}





    end;


    EditeFiltro2.ArmeEdicao;

    EditeFiltro.ArmeEdicao;


end;





procedure TFrmRatLanc.MudeFiltro1;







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

procedure TFrmRatLanc.FiltroMude2(DataSet : TDataSet);
var
tmestre : integer;

i : integer;

begin



 with oFiltro2 do
 begin
      for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
   //  otable.DisableControls;

 end;


 tmestre := DataSet.FieldbyName('RAT_ID').asInteger;

 oFiltro2.oTable := DevolveQuery('SELECT * RATEIODB WHERE RAT_ID = '+inttostr(tmestre)+ 'ORDER BY RAT_ID DESC',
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



procedure TFrmRatLanc.MonteGrids;
var
campo : TField;
begin



    with oFiltro do
    begin

      if oTable.active = false then oTable.Active := true;


      Campos.Clear;
      Campos.Add('DATA');
      Campos.Cabecalho[Campos.Count-1] := 'Data';

      Campos.Add('CENTRO_CRE');
      Campos.Cabecalho[Campos.Count-1] := 'Centro';

      Campos.Add('Quant');
      Campos.Cabecalho[Campos.Count-1] := 'Base Rateio';


      Campos.Add('Valor');
      Campos.Cabecalho[Campos.Count-1] := 'Valor(R$) ';
    end;

    with oFiltro2 do
    begin

    if oTable.active = true then oTable.Active := false;

     campo := otable.FindField('NUM_MOD');
     if campo <> nil then
     begin

       campo.OnGetText := tblModeloCodGetText;
       campo.onSetText := tblModeloCodSetText;
       campo.Size := 15;
     end;

     campo := otable.FindField('CODSER');
     if campo <> nil then
     begin

       campo.OnGetText := tblServicoCodSerGetText;
       campo.onSetText := tblServicoCodSerSetText;
       campo.Size := 20;
     end;

   {  campo := otable.FindField('VLR_PA');
     if campo <> nil then
     begin
       campo.OnSetText := tblRateioDBVLR_PASETTEXT;
     end;}




     if oTable.active = false then oTable.Active := true;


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


      Campos.Add('Vlr_FR');
      Campos.Cabecalho[Campos.Count-1] := 'Valor Empresa(R$) ';
      Campos.Soma[Campos.Count-1] := true;

      Campos.Add('Vlr_PA');
      Campos.Cabecalho[Campos.Count-1] := 'Valor Parc.(R$) ';
      Campos.Soma[Campos.Count-1] := true;


    end;
end;



procedure TFrmRatLanc.tbl1ModApropBeforePost(DataSet: TDataSet);
var
bMark : TBytes;
Total, tdif : double;
objIns : TObjParcIns;
begin
  if DataSet.FieldByName('CENTRO_CRE').isNull or
     DataSet.FieldByName('QUANT').isNull or
     DataSet.FieldByName('VALOR').isNull then
  begin
     ShowMessage('Complete Informações');
     Abort;
  end;


  if not(MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;

  if not DataSet.Modified then exit;
  if (DataSet.State in [dsEdit,dsInsert]) then
  begin


{ with QrOBJETOS do
  begin
    close;
    params.clear;
    Params.CreateParam(ftString,'PCENTRO_CRE',ptUnKnown);
    With SQL do
    begin
     Clear;

     Add(' SELECT  AUXAPROP.CENTRO_CRE ,AUXAPROP.SETOR_CRE,AUXAPROP.NUM_MOD_CR,AUXAPROP.CODSER_CRE FROM MODAPROP ');
     ADD(' inner join AUXAPROP on (modAprop.mod_id = auxAprop.mod_ID) ');
     Add(' where ');
     Add(' ( MODAPROP.TPRATEIO = '+FrmFiltroRateio.TipoRateio+')'  );
     Add(' and (AUXAPROP.CENTRO_CRE = :PCENTRO_CRE) ');
    end;
    prepare;
  end;

 }
    QrOBJETOS := DevolveQuery(' SELECT  AUXAPROP.CENTRO_CRE ,AUXAPROP.SETOR_CRE,AUXAPROP.NUM_MOD_CR,AUXAPROP.CODSER_CRE FROM MODAPROP, '+
     ' AUXAPROP WHERE (modAprop.mod_id = auxAprop.mod_ID) AND '+
     ' ( MODAPROP.TPRATEIO = '''+FrmFiltroRateio.TipoRateio+''') AND '+
      ' and (AUXAPROP.CENTRO_CRE = '''+DataSet.FieldByName('CENTRO_CRE').asString+''') ',
      dmadofinan.Path_trabalho,'',QrOBJETOS);

    with QrOBJETOS do
    begin
       if RecordCount > 0 then
       begin
          DataSet.FieldByName('SETOR_CRE').asString := fieldbyName('SETOR_CRE').AsString;
          DataSet.FieldByName('NUM_MOD_CR').asString  := fieldbyName('NUM_MOD_CR').AsString;
          DataSet.FieldByName('CODSER_CRE').asString := fieldbyName('CODSER_CRE').AsString;
       end
       else
       begin

       end;
       //active := false;
    end;
  end;


  if not (DataSet.State in [dsEdit]) then exit;

  QrTotDeb := DevolveQuery('SELECT  SUM(QUANT) as TotQuant, SUM(VALOR) as TotVALOR '+
        ' , SUM(VLR_FR) as TotFR, SUM(VLR_PA) as TotPa FROM RATEIODB WHERE ' +
       ' ( RAT_ID = '+Inttostr(DataSet.FieldbyName('RAT_ID').asInteger)+' )',
       dmadofinan.PATH_TRABALHO,'',qrtotdeb);
  if (qrTotDeb.FieldByName('TOTQUANT').asFloat <> DataSet.FieldByName('QUANT').AsFloat) or
    (qrTotDeb.FieldByName('TOTVALOR').asFloat <> DataSet.FieldByName('VALOR').AsFloat)  then
  begin
      if not (oFiltro2.oTable.Eof) then
      begin
        with oFiltro2.oTable do
        begin
          bMark := GetBookmark;
          BeforePost := nil;
          AfterPost  := nil;
          disablecontrols;
          first;
          total := 0;
          while not eof do
          begin
             Edit;
             fieldbyName('CENTRO_CRE').asString :=  DataSet.FieldByName('CENTRO_CRE').AsString;
             fieldbyName('SETOR_CRE').asString :=  DataSet.FieldByName('SETOR_CRE').AsString;
             fieldbyName('NUM_MOD_CR').asString :=  DataSet.FieldByName('NUM_MOD_CR').AsString;
             fieldbyName('CODSER_CRE').asString :=  DataSet.FieldByName('CODSER_CRE').AsString;

             FieldByName('VALOR').asCurrency := ptRound(((DataSet.FieldByName('VALOR').AsFloat/
                                             DataSet.FieldByName('QUANT').AsFloat) *
                                             FieldByName('QUANT').asFloat),2);
             objIns := ValoresParc(oFiltro2.oTable);
             FieldbyName('QUANT_PA').asFloat := objins.Quant_PA;
             FieldbyName('QUANT_FR').asFloat := objins.Quant_FR;
             FieldbyName('VLR_FR').asFloat := objins.VLR_FR;
             if (FieldbyName('VLR_PA').asFloat <> objins.VLR_PA) then Atualize := true;
             FieldbyName('VLR_PA').asFloat := objins.VLR_PA;
             FieldbyName('PROD').asString := objins.tprod;

             Post;
             if (qrTotDeb.FieldByName('TOTQUANT').asFloat = DataSet.FieldByName('QUANT').AsFloat) then
             begin
                 Total := total + FieldByName('VALOR').asCurrency;
             end;
             next;
          end;
          GotoBookMark(bMark);
          FreeBookMark(bMark);
          if (qrTotDeb.FieldByName('TOTQUANT').asFloat = DataSet.FieldByName('QUANT').AsFloat) then
          begin
              tdif := DataSet.FieldByName('VALOR').asCurrency - total;
              if (tdif > -1) and (tdif < 1) then
              begin
                 Edit;
                 FieldByName('VALOR').asCurrency := FieldByName('VALOR').asCurrency + tdif;
                 objIns := ValoresParc(oFiltro2.oTable);
                 FieldbyName('QUANT_PA').asFloat := objins.Quant_PA;
                 FieldbyName('QUANT_FR').asFloat := objins.Quant_FR;
                 FieldbyName('VLR_FR').asFloat := objins.VLR_FR;
                 if (FieldbyName('VLR_PA').asFloat <> objins.VLR_PA) then Atualize := true;
                 FieldbyName('VLR_PA').asFloat := objins.VLR_PA;
                 FieldbyName('PROD').asString := objins.tprod;
                 Post;
              end;
          end;
          enablecontrols;
          BeforePost := tbl2AuxApropBeforePost;
          AfterPost := tbl2AuxApropAfterPost;
        end
      end;
      QrTotDeb.Active := false;
      QrTotDeb.Active := true;

      if oFiltro2.Campos.Soma[oFiltro2.Campos.IndexOf('VALOR')]  then
      begin
        oFiltro2.Campos.Total[oFiltro2.Campos.IndexOf('VALOR')] := qrTotDeb.FieldByName('TOTVALOR').asCurrency;
        if oFiltro2.Campos.Soma[oFiltro2.Campos.IndexOf('VLR_FR')]  then
                   oFiltro2.Campos.Total[oFiltro2.Campos.IndexOf('VLR_FR')] := qrTotDeb.FieldByName('TOTFR').asCurrency;
        if oFiltro2.Campos.Soma[oFiltro2.Campos.IndexOf('VLR_PA')]  then
                   oFiltro2.Campos.Total[oFiltro2.Campos.IndexOf('VLR_PA')] := qrTotDeb.FieldByName('TOTPA').asCurrency;

        oFiltro2.ColocaTotal;
      end;
      //QrTotDeb.Active := false;
  end
  else
  begin
      if not (oFiltro2.oTable.Eof) then
      begin
        with oFiltro2.oTable do
        begin
          bMark := GetBookmark;
          BeforePost := nil;
          AfterPost  := nil;
          disablecontrols;
          first;
          if (fieldbyName('CENTRO_CRE').asString =  DataSet.FieldByName('CENTRO_CRE').AsString) and
             (fieldbyName('SETOR_CRE').asString =  DataSet.FieldByName('SETOR_CRE').AsString) and
             (fieldbyName('NUM_MOD_CR').asString =  DataSet.FieldByName('NUM_MOD_CR').AsString)and
             (fieldbyName('CODSER_CRE').asString =  DataSet.FieldByName('CODSER_CRE').AsString) then
          begin
             GotoBookMark(bMark);
             FreeBookMark(bMark);
             enablecontrols;
             BeforePost := tbl2AuxApropBeforePost;
             AfterPost := tbl2AuxApropAfterPost;
             exit;
          end;
          while not eof do
          begin
             Edit;
             fieldbyName('CENTRO_CRE').asString :=  DataSet.FieldByName('CENTRO_CRE').AsString;
             fieldbyName('SETOR_CRE').asString :=  DataSet.FieldByName('SETOR_CRE').AsString;
             fieldbyName('NUM_MOD_CR').asString :=  DataSet.FieldByName('NUM_MOD_CR').AsString;
             fieldbyName('CODSER_CRE').asString :=  DataSet.FieldByName('CODSER_CRE').AsString;

             FieldByName('VALOR').asCurrency := ptRound(((DataSet.FieldByName('VALOR').AsFloat/
                                             DataSet.FieldByName('QUANT').AsFloat) *
                                             FieldByName('QUANT').asFloat),2);
             objIns := ValoresParc(oFiltro2.oTable);
             FieldbyName('QUANT_PA').asFloat := objins.Quant_PA;
             FieldbyName('QUANT_FR').asFloat := objins.Quant_FR;
             FieldbyName('VLR_FR').asFloat := objins.VLR_FR;
             if (FieldbyName('VLR_PA').asFloat <> objins.VLR_PA) then Atualize := true;
             FieldbyName('VLR_PA').asFloat := objins.VLR_PA;
             FieldbyName('PROD').asString := objins.tprod;

             Post;
             next;
          end;
          GotoBookMark(bMark);
          FreeBookMark(bMark);
          enablecontrols;
          BeforePost := tbl2AuxApropBeforePost;
          AfterPost := tbl2AuxApropAfterPost;
        end;
      end;
  end;
  qrtotdeb.Active := false;
end;





procedure TFrmRatLanc.tbl2AuxApropBeforePost(DataSet: TDataSet);
var
objIns : TObjParcIns;
begin
  if DataSet.FieldByName('SETOR').isNull or
     DataSet.FieldByName('NUM_MOD').isNull or
     DataSet.FieldByName('CENTRO').isNull or
     DataSet.FieldByName('CODSER').isNull or
     DataSet.FieldByName('QUANT').isNull  then
  begin
     ShowMessage('Complete Informações');
     Abort;
  end;

  if MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
     Abort;

//BeforePostGereMax_Id(DataSet);
  DataSet.FieldByName('VALOR').asCurrency := ptRound(((oFiltro.oTable.FieldByName('VALOR').AsFloat/
                                             oFiltro.oTable.FieldByName('QUANT').AsFloat) *
                                             DataSet.FieldByName('QUANT').asFloat),2);
 objIns := ValoresParc(DataSet);
      DataSet.FieldbyName('QUANT_PA').asFloat := objins.Quant_PA;
      DataSet.FieldbyName('QUANT_FR').asFloat := objins.Quant_FR;
      DataSet.FieldbyName('VLR_FR').asFloat := objins.VLR_FR;
      if (DataSet.FieldbyName('VLR_PA').asFloat <> objins.VLR_PA) then Atualize := true;
      DataSet.FieldbyName('VLR_PA').asFloat := objins.VLR_PA;
      DataSet.FieldbyName('PROD').asString := objins.tprod;



end;

procedure TFrmRatLanc.tbl2AuxApropAfterPost(DataSet: TDataSet);
var
 tdif : double;
 objIns : TObjParcIns;
begin
    QrTotDeb := DevolveQuery('SELECT  SUM(QUANT) as TotQuant, SUM(VALOR) as TotVALOR '+
        ' , SUM(VLR_FR) as TotFR, SUM(VLR_PA) as TotPa FROM RATEIODB WHERE ' +
       ' ( RAT_ID = '+Inttostr(oFiltro.oTable.FieldbyName('RAT_ID').asInteger)+' )',
       dmadofinan.PATH_TRABALHO,'',qrtotdeb);

  if (qrTotDeb.FieldByName('TOTQUANT').asFloat > oFiltro.oTable.FieldByName('QUANT').AsFloat) then
  begin
      ShowMessage('Quant Rateada Maior que Base do Rateio ');
      exit;
  end;
  if (qrTotDeb.FieldByName('TOTQUANT').asFloat = oFiltro.oTable.FieldByName('QUANT').AsFloat) then
  begin
     if (qrTotDeb.FieldByName('TOTVALOR').asCurrency <> oFiltro.oTable.FieldByName('VALOR').AsCurrency) then
     begin
        tdif := (oFiltro.oTable.FieldByName('VALOR').AsCurrency - qrTotDeb.FieldByName('TOTVALOR').asCurrency );
        dataset.BeforePost := nil;
        dataset.AfterPost := nil;
        if (tdif > -1) and (tdif < 1) then
        begin
          dataset.Edit;
          dataSet.FieldByName('VALOR').asCurrency := dataSet.FieldByName('VALOR').asCurrency + tdif;
          objIns := ValoresParc(DataSet);
          DataSet.FieldbyName('QUANT_PA').asFloat := objins.Quant_PA;
          DataSet.FieldbyName('QUANT_FR').asFloat := objins.Quant_FR;
          DataSet.FieldbyName('VLR_FR').asFloat := objins.VLR_FR;
          if  (DataSet.FieldbyName('VLR_PA').asFloat <> objins.VLR_PA) then  Atualize := true;

          DataSet.FieldbyName('VLR_PA').asFloat := objins.VLR_PA;
          DataSet.FieldbyName('PROD').asString := objins.tprod;

          DAtaset.Post;
        end;
        dataset.BeforePost := tbl2AuxApropBeforePost;
        dataset.AfterPost := tbl2AuxApropAfterPost;
     end;
      QrTotDeb := DevolveQuery('SELECT  SUM(QUANT) as TotQuant, SUM(VALOR) as TotVALOR '+
        ' , SUM(VLR_FR) as TotFR, SUM(VLR_PA) as TotPa FROM RATEIODB WHERE ' +
       ' ( RAT_ID = '+Inttostr(oFiltro.oTable.FieldbyName('RAT_ID').asInteger)+' )',
       dmadofinan.PATH_TRABALHO,'',qrtotdeb);

  end;
  if oFiltro2.Campos.Soma[oFiltro2.Campos.IndexOf('VALOR')]  then
  begin
     oFiltro2.Campos.Total[oFiltro2.Campos.IndexOf('VALOR')] := qrTotDeb.FieldByName('TOTVALOR').asCurrency;
     if oFiltro2.Campos.Soma[oFiltro2.Campos.IndexOf('VLR_FR')]  then
                oFiltro2.Campos.Total[oFiltro2.Campos.IndexOf('VLR_FR')] := qrTotDeb.FieldByName('TOTFR').asCurrency;
     if oFiltro2.Campos.Soma[oFiltro2.Campos.IndexOf('VLR_PA')]  then
                   oFiltro2.Campos.Total[oFiltro2.Campos.IndexOf('VLR_PA')] := qrTotDeb.FieldByName('TOTPA').asCurrency;

     oFiltro2.ColocaTotal;
  end;
 // QrTotDeb.Active := false;
end;

procedure TFrmRatLanc.tbl2AuxApropNewRecord(DataSet: TDataSet);
begin

  DataSet.fieldbyName('RAT_ID').asInteger := oFiltro.oTable.FieldByName('RAT_ID').AsInteger;
  DataSet.fieldbyName('DATA').asDateTime :=  oFiltro.oTable.FieldByName('DATA').AsDateTime;
  DataSet.fieldbyName('CENTRO_CRE').asString :=  oFiltro.oTable.FieldByName('CENTRO_CRE').AsString;
  DataSet.fieldbyName('SETOR_CRE').asString :=  oFiltro.oTable.FieldByName('SETOR_CRE').AsString;
  DataSet.fieldbyName('NUM_MOD_CR').asString :=  oFiltro.oTable.FieldByName('NUM_MOD_CR').AsString;
  DataSet.fieldbyName('CODSER_CRE').asString :=  oFiltro.oTable.FieldByName('CODSER_CRE').AsString;
  DataSet.FieldbyName('DOC').AsString := ObjetoSelecionado;

end;


procedure TFrmRatLanc.tbl1ModApropNewRecord(DataSet: TDataSet);
var
prox : integer;
begin
  prox := 0;
  QrRateioCR := DevolveQuery('SELECT MAX(RAT_ID) FROM RATEIOCR ',dmadofinan.PATH_TRABALHO,'',QrRateioCr);
  with QrRateioCR do
  begin
    if RecordCount > 0 then
       prox := FieldbyName('RAT_ID').ASInteger;
  end;
  DataSet.FieldByName('RAT_ID').AsInteger := (prox  + 1);
  DataSet.fieldbyName('DATA').asDateTime :=  frmFiltroRateio.dtData2.Date;
  DataSet.FieldbyName('DOC').AsString := ObjetoSelecionado;

end;



procedure TFrmRatLanc.tblBeforeDelete(DataSet: TDataSet);
begin
  if MessageDlg('Confirma Exclusão?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
   begin
     Abort;
   end;
  if (DataSet as TAdoDataset).Name = 'tblRatCre' then
  begin
     if oFiltro2.oTable.RecordCount > 0 then
     begin
        ShowMessage('Exclua Registros Detalhe Primeiro');
        Abort;
        exit;
     end;
  end
  else
  begin
     if DataSet.FieldbyName('VLR_PA').asCurrency <> 0 then   Atualize := true;
     FuncaoSub(oFiltro2.Campos,DataSet,false);
     oFiltro2.ColocaTotal;
  end;

end;

procedure TFrmRatLanc.tblAfterCancel(DataSet: TDataSet);
begin

 FuncaoSoma(oFiltro2.Campos,DataSet,false);

end;

procedure TFrmRatLanc.tblBeforeCancel(DataSet: TDataSet);
begin
 if DataSet.state in [dsInsert] then
    (DataSet as TAdoDataSet).AfterCancel := nil
 else
    (DataSet as TadoDataSet).AfterCancel := tblAfterCancel;
  FuncaoSub(oFiltro2.Campos,DataSet,false);

end;



procedure TFrmRatLanc.tblServicoCodSerGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin

     text := ServicoDesc((Sender as TStringField).value)
end;

procedure TFrmRatLanc.tblModeloCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin

     text := ModeloDesc((Sender as TStringField).value)
end;

procedure TFrmRatLanc.tblProdGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin
     text := ProdutoDesc((Sender as TStringField).value)
end;


procedure TFrmRatLanc.tblSetorGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
begin
  text := (Sender as TStringField).value + ' ' +SetorDesc((Sender as TStringField).value);
end;
procedure TFrmRatLanc.tblCentroGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
begin
    text := (Sender as TStringField).value + ' ' +GlebaDesc((Sender as TStringField).value);
end;




procedure TFrmRatLanc.tblTpRateioGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
begin

end;


procedure TFrmRatLanc.tblServicoCodSerSetText(Sender: TField; const Text: String);
begin
  if DBCBServicos.Items.IndexOf(Text) <> -1 then
     (Sender as TStringField).value := TObjDoc(DBCBServicos.Items.Objects[DBCBServicos.Items.IndexOf(Text)]).tdoc
  else
     (Sender as TStringField).value := text;

end;

procedure TFrmRatLanc.tblModeloCodSetText(Sender: TField; const Text: String);
begin
  if DBCBModelo.Items.IndexOf(Text) <> -1 then
     (Sender as TStringField).value := TObjDoc(DBCBModelo.Items.Objects[DBCBModelo.Items.IndexOf(Text)]).tdoc
  else
     (Sender as TStringField).value := text;

end;

procedure TFrmRatLanc.tblSetorSetText(Sender: TField;
  const Text: String);
begin
  if text <> '' then
     TStringField(Sender).value := copy(text,1,TAM_SETOR)
  else
     TStringField(Sender).value  := '';
end;


procedure TFrmRatLanc.tblGLEBASetText(Sender: TField;
  const Text: String);
begin
  if text <> '' then
     TStringField(Sender).value := copy(text,1,TAM_GLEBA)
  else
     TStringField(Sender).value  := '';
end;

// Movest
procedure TFrmRatLanc.tblServico2CodSerSetText(Sender: TField; const Text: String);
begin
  if DBCBServicos_est.Items.IndexOf(Text) <> -1 then
     (Sender as TStringField).value := TObjDoc(DBCBServicos_Est.Items.Objects[DBCBServicos_Est.Items.IndexOf(Text)]).tdoc
  else
     (Sender as TStringField).value := text;

end;

procedure TFrmRatLanc.tblModelo2CodSetText(Sender: TField; const Text: String);
begin
  if DBCBModelo_Est.Items.IndexOf(Text) <> -1 then
     (Sender as TStringField).value := TObjDoc(DBCBModelo_Est.Items.Objects[DBCBModelo_Est.Items.IndexOf(Text)]).tdoc
  else
     (Sender as TStringField).value := text;

end;


procedure TFrmRatLanc.tblProdSetText(Sender: TField;
  const Text: String);
begin
   if DBCBProdutos.Items.IndexOf(Text) <> -1 then
     (Sender as TStringField).value := TObjDoc(DBCBProdutos.Items.Objects[DBCBProdutos.Items.IndexOf(Text)]).tdoc
  else
     (Sender as TStringField).value := text;

end;

procedure TFrmRatLanc.tblTpRateioSetText(Sender: TField;
  const Text: String);
begin

end;


procedure TFrmRatLanc.DBcbModeloChange(Sender: TObject);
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



procedure TFrmRatLanc.DBCbServicosEnter(Sender: TObject);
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


procedure TFrmRatLanc.DBCBSetoresChange(Sender: TObject);
begin
DBCBGlebas.Clear;
DBCBGlebas.Text := '';
DBCBGlebas.Field.asString := '';

end;

procedure TFrmRatLanc.DBCBGlebasEnter(Sender: TObject);
begin
with Sender as TDBComboBox do if (Items.Count > 0) then EXIT;
if Verifique_Cod(DBCBSetores,Copy(DBCBSetores.text,1,TAM_SETOR)) = -1  then exit;
  Preencha_CbCentro(TCustomComboBox(Sender),TObjDoc(DBCBSetores.Items.Objects[DBCBSetores.ItemIndex]).tdoc);
end;


procedure TFrmRatLanc.DBcbModelo2Change(Sender: TObject);
begin
    DBCBServicos_Est.Items.Clear;
    DBCBServicos_est.Text := '';
    DBCBServicos_est.Field.asString := '';
end;



procedure TFrmRatLanc.DBCbServicos2Enter(Sender: TObject);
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
             objGuarde.tnum :=  oFiltro2.otable.FieldbyName('NUM_MOD_CR').asString;
             objGuarde.tdoc := fieldbyName('CodServ').asString;
             Items.AddObject(fieldbyName('DescServ').asString,objGuarde);
             next;
         end;
         filtered := false;
       end;

  end;

end;

procedure TFrmRatLanc.Valide_Modelo(Sender: TField);
begin
  with sender as TField do
  begin
    if (text = '') and  (dbcbModelo.Text = '') then exit;
    if dbcbModelo.Items.IndexOf(dbcbModelo.text) = - 1 then
       raise ERangeError.CreateFmt('Modelo Invalido',[]);
  end;

end;
procedure TFrmRatLanc.Valide_Servico(Sender: TField);
begin
  with sender as TField do
  begin
    if (text = '') and (dbcbServicos.Text = '') then exit;
    if dbcbServicos.Items.IndexOf(dbcbServicos.text) = - 1 then
       raise ERangeError.CreateFmt('Servico Invalido',[]);
  end;
end;

procedure TFrmRatLanc.Valide_Setor(Sender: TField);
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

procedure TFrmRatLanc.Valide_Gleba(Sender: TField);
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
procedure TFrmRatLanc.SairUpdate(Sender: TObject);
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


procedure TFrmRatLanc.DBGFiltro2Enter(Sender: TObject);
begin
  if (oFiltro.oTable.Eof and oFiltro.oTable.bof) then
  begin
     SelectNext(Sender as TWincontrol,true,true);
     exit;
  end;

  if (dsDados.Dataset <> nil) and(dsDados.Dataset.State in dsEditModes)
     and (dsDados.name <> DsDebito.name) then abort;

 (Sender as TDBGrid).color := clwhite;
  inherited;

  EditeDados := EditeFiltro2;
  dsDados :=  DsDebito;

end;



procedure TFrmRatLanc.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  inherited;
  if not (dsDados.DataSet.state in [dsBrowse]) then
     abort;
  if Atualize then
  begin
    ShowMessage('Necessário Atualizar Custo Parceiros antes de Fechar');
    oFiltro.DbGrid.SetFocus;
  end;
  Action := CAFREE;
end;

procedure TFrmRatLanc.Action1Execute(Sender: TObject);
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

procedure TFrmRatLanc.DBGFiltroEnter(Sender: TObject);
begin
  inherited;
   if (dsDados.Dataset <> nil) and(dsDados.Dataset.State in dsEditModes)
     and (dsDados.name <> DsCredito.name) then abort;

 //(Sender as TDBGrid).color := clwhite;
  inherited;

  EditeDados := EditeFiltro;
  dsDados :=  DsCredito;
  if Atualize then
  begin
     Grave(ofiltro.oTable);
     Atualize := false;
  end;

end;


procedure TfrmRatLanc.SetEdit_AtualTotal(Sender: TField; const Text: String);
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


procedure TfrmRatLanc.Change_AtualTotal(Sender: TField);
var
tvalor : double;
begin
  with Sender as TField do
  begin
    with oFiltro2 do
       if (Campos.IndexOf(FieldName) <> -1) and
          Campos.Soma[Campos.IndexOf(FieldName)] then
          ColocaTotal;
{     end
     else if (dataset as TTable).Name = 'TabDet1' then
          begin
          with dmfinan.oDetalhe1 do
          if (Campos.IndexOf(FieldName) <> -1) and
              Campos.Soma[Campos.IndexOf(FieldName)] then
             ColocaTotal;
          end
     else if (dataset as TTable).Name = 'TabDet2' then
          begin
          with dmfinan.oDetalhe2 do
          if (Campos.IndexOf(FieldName) <> -1) and
              Campos.Soma[Campos.IndexOf(FieldName)] then
              ColocaTotal;
          end
     else if (dataset as TTable).Name = 'TabCentro' then
          begin
          with dmfinan.oDetalheCentro do
          if (Campos.IndexOf(FieldName) <> -1) and
              Campos.Soma[Campos.IndexOf(FieldName)] then
              ColocaTotal;
          end
     else if (dataset as TTable).Name = 'TabEst' then
          begin
          with dmfinan.oDetalheEst do
          if (Campos.IndexOf(FieldName) <> -1) and
              Campos.Soma[Campos.IndexOf(FieldName)] then
              ColocaTotal;
          end
     else if (dataset as TTable).Name = 'TabVendas' then
          begin
          with dmfinan.oVendas do
          if (Campos.IndexOf(FieldName) <> -1) and
              Campos.Soma[Campos.IndexOf(FieldName)] then
              ColocaTotal;
          end;
  }
  end;



end;




procedure TfrmRatLanc.Valide_RangeDetalhe(Sender: TField);
var
ttotal,tvalor : double;
begin
  with sender as TField do
  begin
    //if oFiltro.otable.Eof then
      //    oFiltro.otable.GotoAtual;
       with oFiltro2 do
       if (Campos.IndexOf(FieldName) <> -1) and
          Campos.Soma[Campos.IndexOf(FieldName)] and
           Emaior(Campos.Total[Campos.IndexOf(FieldName)],oFiltro.otable.FieldByName(FieldName).asFloat) then
             raise
               ERangeError.CreateFmt('Número Ultrapassa  Mestre',[oFiltro.otable.FieldByName(FieldName).asFloat]);

  end;

end;





function TfrmRatLanc.ValoresParc(DataSet : TDataSet):TObjParcIns;

begin
 result := TObjParcIns.Create;
 with DATASET DO begin
   with result do begin
      Quant_PA := 0;
      Quant_FR := FieldbyName('QUANT').asFloat;
      Vlr_Pa := 0;
      Vlr_FR := FieldbyName('VALOR').asCurrency;
      tprod := '';

  end;
  if FieldbyName('NUM_MOD').isNull then exit;
  if (trim(ModeloNatureza(FieldbyName('NUM_MOD').asString)) <> 'CUSTEIO') AND
      (trim(ModeloNatureza(FieldbyName('NUM_MOD').asString)) <> 'CUST.PARCEIRO')
      AND
      (trim(ModeloNatureza(FieldbyName('NUM_MOD').asString)) <> 'CUST.OUTORGAN')
   then exit;
    // verificar se é CULT ou PROD
  result.tprod := ModeloProduto(FieldbyName('NUM_MOD').asString);
  if result.tprod = '' then exit;
   {if result.tprod = '  5' then
      result.tprod := '  5';}
  oParceria.VerifiqueParceria('',
        FieldByName('CENTRO').asString,result.tprod,FIELDBYNAME('DATA').asDateTime
        ); // alterado em out/2007
  if oParceria.EParceiro then

  //if Ver_Parceria('',FieldbyName('CENTRO').asString,
    //       result.tprod,FIELDBYNAME('DATA').asDateTime) = true then
  begin
      with Result do begin
        if trim(ModeloNatureza(FieldbyName('NUM_MOD').asString)) = 'CUSTEIO' then
        begin
           Quant_PA := ptRound((FieldbyName('QUANT').asFloat/2),2);
           Quant_FR := FieldbyName('QUANT').asFloat - Quant_PA;
           Vlr_PA := ptRound((FieldbyName('VALOR').asFloat/2),2);
           Vlr_FR := FieldbyName('VALOR').asFloat - Vlr_PA;
        end
        else
        if trim(ModeloNatureza(FieldbyName('NUM_MOD').asString)) = 'CUST.OUTORGAN' then
        begin
           Quant_PA := 0;//ptRound((FieldbyName('QUANT').asFloat/2),2);
           Quant_FR := FieldbyName('QUANT').asFloat;
           Vlr_PA :=  0;//ptRound((FieldbyName('VALOR').asFloat/2),2);
           Vlr_FR := FieldbyName('VALOR').asFloat;
        end
        else
        begin
           Quant_FR := 0;
           Quant_PA := FieldbyName('QUANT').asFloat;
           Vlr_FR :=  0;
           Vlr_Pa := FieldbyName('VALOR').asFloat;
        end;
      end;
   end;
 end;
end;




procedure TFrmRatLanc.DataSetEdit2Update(Sender: TObject);
begin
  inherited;
  if (dsDados.Dataset <> nil)
     and (dsDados.name <> DsCredito.name) then
  begin
    (Sender as TAction).enabled := false;
    exit;
  end;
  if (dsDados.Dataset <> nil) and (dsDados.Dataset.State in dsEditModes)
     and (dsDados.name = DsCredito.name) then
  begin
    (Sender as TAction).enabled := false;
    exit;
  end;


 (Sender as TAction).enabled := Atualize;

end;



function TFrmRatLanc.Grave(DataSet:TDATASET):Boolean;
var
thist, tcentro_cre, tsetor_cre : string;
begin


thist    := DataSet.FieldbyName('HIST').asString;
if trim(thist) = '' then
   thist := trim(copy(FrmFiltroRateio.cbObjetos.Items[FrmFiltroRateio.cbObjetos.ItemIndex],5,25));
tcentro_cre := DataSet.FieldbyName('CENTRO_CRE').asString;
tsetor_cre := DataSet.FieldbyName('SETOR_CRE').asString;



adoCusparc := DevolveQuery('SELECT * FROM CUSPARC WHERE (DOC = '''+DataSet.FieldByName('DOC').asString+''') '+
  ' AND (DATA BETWEEN  CTOD('''+FormatDateTime('mm/dd/yyyy',frmFiltroRAteio.dtData1.DateTime)+''') AND '+
       ' CTOD('''+FormatDateTime('mm/dd/yyyy',frmFiltroRAteio.dtData2.DateTime)+''') )ORDER BY DOC,DATA',
                  dmadofinan.PATH_TRABALHO,'',adoCusparc);


with adoCusparc do //dmTrab.tblCusPArc do
begin
   while (not eof)
   do
   begin
     if (trim(tcentro_cre) <> trim(FieldbyName('CENTRO_CRE').asString)) then
     begin
        next;
        continue;
     end;
     DeleteRegistro(adoCusparc,dmadofinan.PATH_TRABALHO,'CUSPARC');
     delete;

   end;
end;




oFiltro2.oTable.DisAbleControls;

with oFiltro2.oTable do
begin
   First;
   while not eof do
   begin
     // FuncaoSoma(oFiltro2.Campos,oFiltro2.oTable,false);
      if (FieldbyName('VLR_Pa').asCurrency <> 0) then
      begin
         adoCusParc.Append;
         adoCusParc.Fieldbyname('DATA').AsDateTime := DataSet.Fieldbyname('DATA').AsDateTime;
         adoCusParc.Fieldbyname('DOC').AsString    := DataSet.Fieldbyname('DOC').AsString;
         adoCusParc.Fieldbyname('CENTRO').AsString := Fieldbyname('CENTRO').AsString;
         adoCusParc.FieldbyName('SETOR').asString := FieldbyName('SETOR').asString;
         adoCusParc.Fieldbyname('PARC').AsString   := 'P';
         adoCusParc.Fieldbyname('PROD').AsString   := Fieldbyname('PROD').AsString;
         adoCusParc.FieldbyName('HIST').asString := thist+ ' '+ServicoDesc(Fieldbyname('CODSER').AsString);//FieldbyName('HIST').asString;
         adoCusParc.FieldbyName('SETOR_CRE').asString := FieldbyName('SETOR_CRE').asString;
         adoCusParc.FieldbyName('CENTRO_CRE').asString := FieldbyName('CENTRO_CRE').asString;

         adoCusParc.Fieldbyname('VALOR').AsCurrency := Fieldbyname('VLR_PA').AsCurrency;
         adoCusParc.Fieldbyname('QUANT').AsFloat := Fieldbyname('QUANT_PA').AsFloat;
          GraveRegistro(adoCusParc,dmadofinan.PATH_TRABALHO,'CUSPARC');
         adoCusParc.Post;
         if (FieldbyName('VLR_FR').asCurrency <> 0) then
         begin

           adoCusParc.Append;
           adoCusParc.Fieldbyname('DATA').AsDateTime := DAtaSet.Fieldbyname('DATA').AsDateTime;
           adoCusParc.Fieldbyname('DOC').AsString    := DataSet.Fieldbyname('DOC').AsString;
           adoCusParc.Fieldbyname('CENTRO').AsString := Fieldbyname('CENTRO').AsString;
           adoCusParc.FieldbyName('SETOR').asString := FieldbyName('SETOR').asString;
           adoCusParc.Fieldbyname('PARC').AsString   := 'N';
           adoCusParc.Fieldbyname('PROD').AsString   := Fieldbyname('PROD').AsString;
           adoCusParc.FieldbyName('HIST').asString := thist+' '+ServicoDesc(Fieldbyname('CODSER').AsString); //FieldbyName('HIST').asString;
          //adoCusParc.FieldbyName('CODSER_CRE').asString := tlote;

           adoCusParc.FieldbyName('SETOR_CRE').asString := FieldbyName('SETOR_CRE').asString;
           adoCusParc.FieldbyName('CENTRO_CRE').asString := FieldbyName('CENTRO_CRE').asString;
        // adoCusParc.Fieldbyname('BASERAT').AsCurrency   := Fieldbyname('BASERAT_FR').AsCurrency;
           adoCusParc.Fieldbyname('VALOR').AsCurrency := Fieldbyname('VLR_FR').AsCurrency;
           adoCusParc.Fieldbyname('QUANT').AsFloat := Fieldbyname('QUANT_FR').AsFloat;
            GraveRegistro(adoCusParc,dmadofinan.PATH_TRABALHO,'CUSPARC');
           adoCusParc.Post;
         end;
       end;
       next;
   end;
   First;
end;

oFiltro2.oTable.EnableControls;


end;




procedure TFrmRatLanc.DataSetEdit2Execute(Sender: TObject);
begin

  Grave(oFiltro.oTable);
  Atualize := false;
end;

end.
