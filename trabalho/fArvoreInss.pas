unit fArvoreInss;

interface

uses

   Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ComCtrls, ExtCtrls, Menus, StdCtrls, DBCtrls, Db,funcoes_conversao,NTableADo, Grids,
  DBGrids, ImgList, DBActns, ActnList, Funcoes_Edite, ToolWin,//dbfuncoes,
   funcoes_obj, funcoes_prev, Mask,ADODB,funcoes_server, System.Actions; //,BDE;


type
  TObjInss = class(TObject)
    data : TDate;
    faixa : cardinal;
  end;

  TfrmArvoreInss = class(TForm)
    tvProgramas: TTreeView;
    PageControl1: TPageControl;
    tsAnalitica: TTabSheet;
    DBGGeral: TDBGrid;
    ToolBar1: TToolBar;
    ToolInserte: TToolButton;
    ToolButton2: TToolButton;
    ToolEdite: TToolButton;
    ToolButton4: TToolButton;
    ToolDelete: TToolButton;
    ToolButton6: TToolButton;
    ToolConfirme: TToolButton;
    ToolButton8: TToolButton;
    ToolCancele: TToolButton;
    ToolButton14: TToolButton;
    ToolConsulta: TToolButton;
    ToolSair: TToolButton;
    ToolButton1: TToolButton;
    PnEditar: TPanel;
    dsInss: TDataSource;
    ActionList1: TActionList;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    Sair: TDataSetInsert;
    ImageList1: TImageList;
    DsTxAssoc: TDataSource;
    dsIRenda: TDataSource;
    DsSalFam: TDataSource;
    DsGeral: TDataSource;
    DsSalMin: TDataSource;
    NovaData: TDataSetInsert;
    dtData1: TDateTimePicker;
    dsIndices: TDataSource;
    DsIRDEDU: TDataSource;
    DsSEFIP: TDataSource;
       procedure FormActivate(Sender: TObject);
    procedure NovaDataConfirma(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure DataSetInsert1Execute(Sender: TObject);
    procedure DataSetInsert1Update(Sender: TObject);
    procedure tvProgramasChange(Sender: TObject; Node: TTreeNode);
    procedure Nivelinferior1Click(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure tblNUMCONTASetText(Sender: TField;  const Text: String);
    procedure DataSetEdit1Execute(Sender: TObject);
    procedure DataSetDelete1Execute(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure DataSetPost1Update(Sender: TObject);
    procedure DataSetPost1Execute(Sender: TObject);
    procedure DataSetCancel1Execute(Sender: TObject);
    procedure DataSetCancel1Update(Sender: TObject);
    procedure SairExecute(Sender: TObject);

    procedure DBGGeralKeyPress(Sender: TObject; var Key: Char);
    procedure tvProgramasEnter(Sender: TObject);
    procedure ConsultaUpdate(Sender: TObject);
    procedure DataSetEdit1Update(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
    procedure NovaDataUpdate(Sender: TObject);
    procedure NovaDataExecute(Sender: TObject);
    procedure Valide_EntSai(Sender: TField);
  private
     procedure tblPlanoNumContaGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
     procedure mONTEeDITS;
     procedure MonteGrids;
     procedure tblGeralBeforePost(DataSet: TDataSet);
     procedure tblGeralBeforeDelete(DataSet: TDataSet);
     procedure tblDivsOnNewRecord(DataSet: TDataSet);
     function NovoCrieDbEdit(oField:TField):TDBEdit;

     procedure SelecioneFiltro(tdata:TDateTime;tblTable : TADODATASET);

    { Private declarations }
  public
    { Public declarations }
    oInss, oSalMin, oSalFam, oIrenda , oFiltro, oIndices,oIRdedu,oSEFIP : TAdoFiltroEspecial;//, oTxAssoc
    EditeGeral ,EditeInss, EditeSalMin, EditeSalFam ,EditeIrenda , EditeData, EditeIndices ,EditeIRDEDU,EditeSEFIP: TArmeEdicao;//, EditeTxAssoc
    AdoTabInss,AdoSalFam,AdoSalMin,AdoIRenda,AdoIRDedu,adoSefip,AdoIndices : TAdoDataSet;//AdoTxAssoc,





  end;





const


    FAIXA_I = 0;
    VALOR1_I = 1;
    VALOR2_I = 2;
    TAXA_I = 3;

    VALOR_S = 0;
    FGTS_S  = 1;

    FAIXA_SF =0;
    VALOR1_SF = 1;
    VALOR2_SF = 2;
    SALFAM_SF = 3;

{    IC_T = 0;
    CARNE_T = 1;
    TXADM_T = 2;
    FUNDO_T = 3;
    IRFONTE_T = 4;
    INSS_REMP_T = 5;
    INSS_EMP_T = 6;
    COFINS_T = 7;
    PIS_T = 8;
    VLRMIN_T = 9;
    TXMIN_T = 10;
    VLRMAX_T = 11;
    TXMAX_T = 12;
    TX_T = 13;
 }

    FAIXA_R = 0;
    BASE1_R = 1;
    BASE2_R = 2;
    ALIQ_R = 3;
    DEDUZIR_R = 4;

    CACAU_ = 0;
    DOLAR_ = 1;
    UFIR_ = 2;

    // irdedu


    DEDUCAO_IR = 0;

   // tabsefip

     COD_SEFIP = 0;
     DESCRICAO_SEFIP = 1;
     ENTSAI_SEFIP = 2;



var
  frmArvoreInss: TfrmArvoreInss;

implementation

uses u_dmadofinan;//DmTrabalho, dmfinanc;

{$R *.DFM}
procedure TFrmArvoreInss.FormCreate(Sender: TObject);
var

objInss : TObjInss;
begin


 dsGeral := nil;
 EditeGeral := nil;
 oFiltro := nil;
 oInss := TAdoFiltroEspecial.Create(self);
 oSAlMin := TAdoFiltroEspecial.Create(self);
 oSalFAm := TAdoFiltroEspecial.Create(self);
 oIRenda := TAdoFiltroEspecial.Create(self);

 oIndices := TAdoFiltroEspecial.Create(self);

 oIRDEDU := TAdoFiltroEspecial.Create(self);
 oSefip := TAdoFiltroEspecial.Create(self);


  AdoTabInss := TAdoDataSet.Create(self);
  AdoSalFam := TAdoDataSet.Create(self);
  AdoSalMin := TAdoDataSet.Create(self);
  AdoIRenda := TAdoDataSet.Create(self);
  AdoIRDedu  := TAdoDataSet.Create(self);
  adoSefip   := TAdoDataSet.Create(self);
  AdoIndices := TAdoDataSet.Create(self);

  adoTabInss := DevolveQuery('Select * from TabInss order by data,faixa',dmadofinan.PATH_TRABALHO,'',adotabinss);
  adoSalMin :=DevolveQuery('Select * from TabSal order by data',dmadofinan.PATH_TRABALHO,'',adosalMin);
  adoSalFam :=DevolveQuery('Select * from SalFam order by data,faixa',dmadofinan.PATH_TRABALHO,'',adoSalFam);
  adoIRenda :=DevolveQuery('Select * from TABIR order by data,faixa',dmadofinan.PATH_TRABALHO,'',adoIRenda);
  adoIRDedu :=DevolveQuery('Select * from IRDEDU order by data',dmadofinan.PATH_TRABALHO,'',adoIRDedu);
  AdoIndices := DevolveQuery('Select * from INDICES order by data',dmadofinan.PATH_TRABALHO,'',AdoIndices);
  AdoSefip := DevolveQuery('Select * from TABSEFIP order by COD',dmadofinan.PATH_TRABALHO,'',AdoSefip);
 //TABSEFIP





 with oInss do
 begin
  oTable := adoTabInss;
  oTable.Name := 'TBLTABINSS';
  dsInss.DataSet := oTable;
  oTable.BeforePost := tblGeralBeforePost;
  oTable.BeforeDelete := tblGeralBeforeDelete;
  oTable.onNewRecord := tblDivsOnNewRecord;

 end;

 with oSalMin  do
 begin
  oTable := adoSalMin;
  oTable.Name := 'TBLTABSAL';
//  dsSAlMin.DataSet.Active := False;
  dsSalMin.DataSet := oTable;
  oTable.BeforePost := tblGeralBeforePost;
  oTable.BeforeDelete := tblGeralBeforeDelete;
  oTable.onNewRecord := tblDivsOnNewRecord;

 end;

 with oSalFam  do
 begin
  oTable := adoSalFam;
  oTable.Name := 'TBLTABSALFAM';
 // dsSalFam.DataSet.Active := False;
  dsSalFam.DataSet := oTable;
  oTable.BeforePost := tblGeralBeforePost;
  oTable.BeforeDelete := tblGeralBeforeDelete;
  oTable.onNewRecord := tblDivsOnNewRecord;

 end;

 with oIRenda  do
 begin
  oTable := adoIRenda;
  oTable.Name := 'TBLTABIR';
  dsIRenda.DataSet := oTable;
  oTable.BeforePost := tblGeralBeforePost;
  oTable.BeforeDelete := tblGeralBeforeDelete;
  oTable.onNewRecord := tblDivsOnNewRecord;
 end;

 with oIRDEDU  do
 begin
  oTable := AdoIrDedu;
  oTable.Name := 'TBLDEDIRFONTE';
  dsIRDEDU.DataSet := oTable;
  oTable.BeforePost := tblGeralBeforePost;
  oTable.BeforeDelete := tblGeralBeforeDelete;
  oTable.onNewRecord := tblDivsOnNewRecord;
  end;

 with oSEFIP  do
 begin
  oTable := AdoSefip;
  oTable.Name := 'TBLTABSEFIP';
  dsSEFIP.DataSet := oTable;
  oTable.BeforePost := tblGeralBeforePost;
  oTable.BeforeDelete := tblGeralBeforeDelete;
 end;




{$ifdef MLSA}
 with oIndices  do
 begin
  oTable := adoIndices;
  oTable.Name := 'TBLINDPRECO';
  dsIndices.DataSet := oTable;
  oTable.BeforePost := tblGeralBeforePost;
  oTable.BeforeDelete := tblGeralBeforeDelete;
  oTable.onNewRecord := tblDivsOnNewRecord;

 end;

{$endif}





  MonteGrids;


  EditeInss := TArmeEdicao.Create(self,DBGGeral);
  EditeSALMIN := TArmeEdicao.Create(self,DBGGeral);
  EditeSAlFAm := TArmeEdicao.Create(self,DBGGeral);
  EditeIRenda := TArmeEdicao.Create(self,DBGGeral);
//  EditeTxAssoc := TArmeEdicao.Create(self,DBGGeral);
  EditeIndices := TArmeEdicao.Create(self,DBGGeral);
  EditeIRDEDU := TArmeEdicao.Create(self,DBGGeral);
  EditeSEFIP := TArmeEdicao.Create(self,DBGGeral);


  EditeData := TArmeEdicao.Create(self,nil);

  //dmTrab.tblFornCli.Active := true;


  DBGGeral.Visible := false;

 dtDAta1.Date := date;




end;

procedure TFrmArvoreInss.FormDestroy(Sender: TObject);
var
i : integer;
begin


 oInss.Destroy;
 oSalMIn.Destroy;
 oSalFAm.Destroy;
 oIRENDA.Destroy;
// otxAssoc.Destroy;
 oIndices.Destroy;
 oSefip.Destroy;
 oIRDEDU.Destroy;

 EditeInss.Destroy;
 EditeSAlMin.Destroy;
 EditeSalFaM.Destroy;
 EditeIRenda.Destroy;
// EditeTxAssoc.Destroy;
 EDiteData.Destroy;
 EditeIndices.Destroy;
 EditeIRDEDU.Destroy;
 EditeSEFIP.Destroy;


end;

procedure TFrmArvoreInss.FormActivate(Sender: TObject);
var
 tnum, tnum_mod  : string;
 nivel : array of TTreeNode;
 tdata : TDateTime;
 ind   : integer;
  objInss : TObjInss;
begin

 DBGGeral.Visible := false;
 tvProgramas.OnChange := nil;
 tvProgramas.Items.Clear;
 SetLength(Nivel,3);
 Nivel[0] := tvProgramas.Items.Add(nil,'Tabelas e Indices');


      Nivel[1] := tvProgramas.Items.AddChildObject(Nivel[0],'SEFIP',
             oSefip.oTable);


      objInss := TObjInss.Create;
      objInss.data := 0;
      Nivel[2] := tvProgramas.Items.AddChildObject(Nivel[1],'GERAL',Objinss);



  Nivel[1] := tvProgramas.Items.AddChildObject(Nivel[0],'INSS',
             oInss.oTable);


 with oInss.oTable do //adoTabInss do
 begin
   First;
   ind := 0;
   while not(Eof = true) do
   begin
      if FieldbyName('DATA').isNull then
      begin
         next;
         continue;
      end;
      tdata := FieldbyName('DATA').asDAteTime;

      objInss := TObjInss.Create;
      objinss.data := tdata;
      Nivel[2] := tvProgramas.Items.AddChildObject(Nivel[1],formatDAteTime('mm/yyyy',FieldbyName('DATA').asDAteTime),
             objinss);
      while not eof and (formatDAteTime('yyyymm',tdata) = formatDAteTime('yyyymm',FieldbyName('DATA').asDAteTime))
      do
        next;
     end;

 end;


 Nivel[1] := tvProgramas.Items.AddChildObject(Nivel[0],'SALARIO MINIMO & FGTS',
             oSalMin.oTable);

 with oSalMin.oTable do
 begin
   First;
   ind := 0;
   while not(Eof = true) do
   begin
      if FieldbyName('DATA').isNull then
      begin
         next;
         continue;
      end;
      tdata := FieldbyName('DATA').asDAteTime;
      objInss := TObjInss.Create;
      objinss.data := tdata;

      Nivel[2] := tvProgramas.Items.AddChildObject(Nivel[1],formatDAteTime('mm/yyyy',FieldbyName('DATA').asDAteTime),
             objinss);
      while not eof and (formatDAteTime('yyyymm',tdata) = formatDAteTime('yyyymm',FieldbyName('DATA').asDAteTime))
      do
        next;
     end;

 end;

 Nivel[1] := tvProgramas.Items.AddChildObject(Nivel[0],'SALARIO FAMILIA',
             oSalFam.oTable);

 with oSalFam.oTable do
 begin
   First;
   ind := 0;
   while not(Eof = true) do
   begin
      if FieldbyName('DATA').isNull then
      begin
         next;
         continue;
      end;
      tdata := FieldbyName('DATA').asDAteTime;
      objInss := TObjInss.Create;
      objinss.data := tdata;

      Nivel[2] := tvProgramas.Items.AddChildObject(Nivel[1],formatDAteTime('mm/yyyy',FieldbyName('DATA').asDAteTime),
             objInss);
      while not eof and (formatDAteTime('yyyymm',tdata) = formatDAteTime('yyyymm',FieldbyName('DATA').asDAteTime))
      do
        next;
     end;

 end;
{ Nivel[1] := tvProgramas.Items.AddChildObject(Nivel[0],'TAXAS COOPERATIVA DE TRABALHO',
             dmTRab.tblTABASSOC);

 with dmTRab.tblTABAssoc do
 begin
   if Active = false then Active := true;
   IndexDefs.Update;
   IndexName := 'IASSOC1';
   First;
   ind := 0;
   while not(Eof = true) do
   begin
      if FieldbyName('DATA').isNull then
      begin
         next;
         continue;
      end;
      tdata := FieldbyName('DATA').asDAteTime;
      objInss := TObjInss.Create;
      objinss.data := tdata;

      Nivel[2] := tvProgramas.Items.AddChildObject(Nivel[1],formatDAteTime('mm/yyyy',FieldbyName('DATA').asDAteTime),
             objInss);
      while not eof and (formatDAteTime('yyyymm',tdata) = formatDAteTime('yyyymm',FieldbyName('DATA').asDAteTime))
      do
        next;
     end;

 end;
 }
 Nivel[1] := tvProgramas.Items.AddChildObject(Nivel[0],'IMPOSTO DE RENDA NA FONTE ',
             oIrenda.oTable );

 with oIrenda.oTable do
 begin
   First;
   ind := 0;
   while not(Eof = true) do
   begin
      if FieldbyName('DATA').isNull then
      begin
         next;
         continue;
      end;
      tdata := FieldbyName('DATA').asDAteTime;
      objInss := TObjInss.Create;
      objinss.data := tdata;

      Nivel[2] := tvProgramas.Items.AddChildObject(Nivel[1],formatDAteTime('mm/yyyy',FieldbyName('DATA').asDAteTime),
             objInss);
      while not eof and (formatDAteTime('yyyymm',tdata) = formatDAteTime('yyyymm',FieldbyName('DATA').asDAteTime))
      do
        next;
     end;
 end;

 Nivel[1] := tvProgramas.Items.AddChildObject(Nivel[0],'DEDUÇÃO POR DEPENDENTE I.RENDA NA FONTE ',
             oIRDedu.oTable );

  with  oIRDedu.oTable do
 begin
   First;
   ind := 0;
   while not(Eof = true) do
   begin
      if FieldbyName('DATA').isNull then
      begin
         next;
         continue;
      end;
      tdata := FieldbyName('DATA').asDAteTime;
      objInss := TObjInss.Create;
      objinss.data := tdata;

      Nivel[2] := tvProgramas.Items.AddChildObject(Nivel[1],formatDAteTime('mm/yyyy',FieldbyName('DATA').asDAteTime),
             objInss);
      while not eof and (formatDAteTime('yyyymm',tdata) = formatDAteTime('yyyymm',FieldbyName('DATA').asDAteTime))
      do
        next;
     end;
 end;



{$ifdef MLSA}
 Nivel[1] := tvProgramas.Items.AddChildObject(Nivel[0],'INDICES DE PREÇO ',
             oIndices.oTable );

 with oIndices.oTable do
 begin
   First;
   ind := 0;
   while not(Eof = true) do
   begin
      if FieldbyName('DATA').isNull then
      begin
         next;
         continue;
      end;
      tdata := FieldbyName('DATA').asDAteTime;
      objInss := TObjInss.Create;
      objinss.data := tdata;

      Nivel[2] := tvProgramas.Items.AddChildObject(Nivel[1],formatDAteTime('mm/yyyy',FieldbyName('DATA').asDAteTime),
             objInss);
      while not eof and (formatDAteTime('yyyymm',tdata) = formatDAteTime('yyyymm',FieldbyName('DATA').asDAteTime))
      do
        next;
     end;

 end;

{$endif}



 tvProgramas.OnChange := tvProgramasChange;

// oInss.oTable.Active := false;

 MonteEdits;


 with EditeInss do
 begin
    EPanel.Parent := PnEditar.Parent;
    Top := PnEditar.top + 5 ;
    Left := PnEditar.Left + ((PnEditar.width - Epanel.width) div 2) - 1;
 end;

 with EditeSalMin do
 begin
    EPanel.Parent := PnEditar.Parent;
    Top := PnEditar.top + 5 ;
    Left := PnEditar.Left + ((PnEditar.width - Epanel.width) div 2) - 1;
 end;

 with EditeSALFAM do
 begin
    EPanel.Parent := PnEditar.Parent;
    Top := PnEditar.top + 5 ;
    Left := PnEditar.Left + ((PnEditar.width - Epanel.width) div 2) - 1;
 end;

 with EditeIRENDA do
 begin
    EPanel.Parent := PnEditar.Parent;
    Top := PnEditar.top + 5 ;
    Left := PnEditar.Left + ((PnEditar.width - Epanel.width) div 2) - 1;
 end;

 with EditeIRDEDU do
 begin
    EPanel.Parent := PnEditar.Parent;
    Top := PnEditar.top + 5 ;
    Left := PnEditar.Left + ((PnEditar.width - Epanel.width) div 2) - 1;
 end;

 with EditeSefip do
 begin
    EPanel.Parent := PnEditar.Parent;
    Top := PnEditar.top + 10 ;
    Left := PnEditar.Left + 5;
 end;


{ with EditeTXAssoc do
 begin
    EPanel.Parent := PnEditar.Parent;
    Top := PnEditar.top + 5 ;
    Left := PnEditar.Left + ((PnEditar.width - Epanel.width) div 2) - 1;
 end;
 }
 with EditeIndices do
 begin
    EPanel.Parent := PnEditar.Parent;
    Top := PnEditar.top + 5 ;
    Left := PnEditar.Left + ((PnEditar.width - Epanel.width) div 2) - 1;
 end;



 with EditeData do
 begin
    EPanel.Parent := PnEditar.Parent;
    Top := PnEditar.top + 5 ;
    Left := PnEditar.Left + ((PnEditar.width - Epanel.width) div 2) - 1;
 end;
 EditeData.OnConfirma :=  NovaDataConfirma;

 {with DBGAnalitica do
 begin
   if DBGAnalitica.parent.width < width then
   begin
       width := DBGAnalitica.parent.width;
       left := 0;
   end
   else
    Left :=  ((DBGAnalitica.Parent.width - DBGAnalitica.width) div 2) - 1;
 end;}

// dsInss.DataSet.Active := true;
// dsSalMin.DataSet.Active := true;
// dsSalFam.DataSet.Active := true;
// dsIRenda.DataSet.Active := true;
// dsTxAssoc.DataSet.Active := true;

// dsIRDEDU.DataSet.Active := true;
// dsSEFIP.DataSet.Active := true;


// dsIndices.DataSet.Active := true;


 //oAnalitica.oTable.AfterScroll := FiltrocomDBGrid;

end;




procedure TFrmArvoreInss.FormClose(Sender: TObject;
  var Action: TCloseAction);
procedure DevolvaCampos(oTableOrigem,otableDestino:TAdoDataSet);
begin
try
 while otableOrigem.FieldCount <> 0 do
     oTableOrigem.Fields[0].DAtaset := oTableDestino;
except
  exit;
end;

end;

begin
if  (dsGeral <> nil) and (((DsGeral.DataSet) <> nil) and (not (dsGeral.DataSet.state in [dsBrowse])))
   then
   abort;


{dsInss.DataSet.Active := false;
dsSalMin.DataSet.Active := false;
dsSalFam.DataSet.Active := false;
dsIRenda.DataSet.Active := false;
dsTxAssoc.DataSet.Active := false;
dsIRDEDU.DataSet.Active := false;
dsSEFIP.DataSet.Active := false;
 }
{$ifdef MLSA}
//dsIndices.DataSet.Active := false;
{$endif}

{dmtrab.tblTabSALFAM.Active := false;
dmtrab.tblTabSAL.active := false;
dmtrab.tblTabASSOC.active := false;
dmtrab.tblTabIR.active := false;
dmtrab.TblDEDIRFONTE.active := false;
dmtrab.tblTABINSS.active := false;
dmtrab.TblTABSEFIP.active := false;
 }
{$ifdef MLSA}
//dmtrab.tblIndPreco.active := false;
{$endif}


Action := CAFree;
end;

procedure TFrmArvoreInss.MonteGrids;
var
Campo : TField;
begin
with oINSS do
 begin
    Campos.Clear;
    Campos.AddvALORES('FAIXA','Faixa',0,FALSE,0);
    Campos.AddValores('VALOR1','Vlr Inicial',0,false,0);
    Campos.AddValores('VALOR2','Vlr Final',0,false,0);
    Campos.AddValores('TAXA','Taxa',0,false,0);
 end;

 with oSalMin do
 begin
    Campos.Clear;
    Campos.AddValores('VALOR','Valor ',0,false,0);
    Campos.AddValores('FGTS','F.G.T.S.(%)',0,false,0);
 end;

 with oSalFAm do
 begin
    Campos.Clear;
    Campos.AddvALORES('FAIXA','Faixa',0,FALSE,0);
    Campos.AddValores('VALOR1','Vlr Inicial',0,false,0);
    Campos.AddValores('VALOR2','Vlr Final',0,false,0);
    Campos.AddValores('SALFAM','Sal.FAmilia',0,false,0);
 end;

{ with oTxAssoc do
 begin
    Campos.Clear;
    Campos.AddvALORES('IC','Integ.Capital',0,FALSE,0);
    Campos.AddValores('CARNE','Carne Inss',0,false,0);
    Campos.AddValores('TXADM','Tx.Adm',0,false,0);
    Campos.AddValores('FUNDO','Fundo Coop.',0,false,0);
    Campos.AddValores('IRFONTE','I.R.Fonte',0,false,0);
    Campos.AddValores('INSS_REMP','(%)s/Carne',0,false,0);
    Campos.AddValores('INSS_EMP', '(%)s/Prolabore',0,false,0);
    Campos.AddValores('COFINS','CoFins',0,false,0);
    Campos.AddValores('PIS','PIS',0,false,0);
    Campos.AddValores('VLRMIN_I','Teto Min.(INSS)',0,false,0);
    Campos.AddValores('TXMIN_I','Vlr.Minimo',0,false,0);
    Campos.AddValores('VLRMAX_I','Teto Máx.(INSS)',0,false,0);
    Campos.AddValores('TXMAX_I','Vlr.Máximo',0,false,0);
    Campos.AddValores('TX_I','Taxa INSS(%)',0,false,0);

  end;
 }
 with oIRenda do
 begin
    Campos.Clear;
    Campos.AddvALORES('FAIXA','Faixa',0,FALSE,0);
    Campos.AddValores('BASE1','Base Inicial',0,false,0);
    Campos.AddValores('BASE2','Base Final',0,false,0);
    Campos.AddValores('ALIQ','Aliquota',0,false,0);
    Campos.AddValores('DEDUZIR','Parc.Deduzir',0,false,0);
 end;

 with oIRDEDU do
 begin
    Campos.Clear;
    Campos.AddvALORES('DEDUCAO','Dedução/Dependente',0,FALSE,0);
  end;

 with oSEFIP do
 begin
    Campos.Clear;
    Campos.AddvALORES('COD','Codigo',2,FALSE,0);
    Campos.AddvALORES('DESCRICAO','Descricao',90,FALSE,0);
    Campos.AddvALORES('TIPO','E/S',2,FALSE,0);
  end;


 with oIndices do
 begin
    Campos.Clear;
    Campos.AddValores('CACAU','Cacau',0,false,0);
    Campos.AddValores('DOLAR','Dolar',0,false,0);
    Campos.AddValores('UFIR','UFIR',0,false,0);

 end;





end;


procedure TFrmArvoreInss.MonteEdits;
begin

   DBGGEral.DataSource := DsInss;
   oInss.DbGrid := DBGGEral;
  // dsINss.DataSet.Active := true;
   oINss.ConfigureDBGrid;
  // dsINss.DataSet.Active := true;

   with EditeINss do
   begin
     Clear;
     Add('');
     Cabecalho[Count-1,0] := DBGGeral.Columns[FAIXA_I].Title.caption ;
     OEdite[Count-1,0] := CrieDBEDit(DBGGeral.Columns[FAIXA_I]);
     with OEdite[Count-1,0] as  TDBEdit do
     with Field as TNumericField do
     begin
        EditFormat := '#';
     end;
    { with OEdite[Count-1,0] as TDBEdit do
     begin
       Field.onValidate := Valide_NumConta;
       Field.onSetText := tblNUMCONTASetText;
       Field.OnGetText := tblPlanoNumcontaGetText;
     end;}

     Cabecalho[Count-1,1] := DBGGeral.Columns[VALOR1_I].Title.caption ;
     OEdite[Count-1,1] := CrieDBEDit(DBGGeral.Columns[VALOR1_I]);

     Cabecalho[Count-1,2] := DBGGeral.Columns[VALOR2_I].Title.caption ;
     OEdite[Count-1,2] := CrieDBEDit(DBGGeral.Columns[VALOR2_I]);

     Add('');
     Cabecalho[Count-1,0] := DBGGeral.Columns[TAXA_I].Title.caption ;
     OEdite[Count-1,0] := CrieDBEDit(DBGGeral.Columns[TAXA_I]);


   end;
   EditeInss.ArmeEdicao;



   DBGGEral.DataSource := DsSAlMin;
   oSAlMin.DbGrid := DBGGEral;
//   dsSAlMin.DataSet.Active := true;
   oSAlMin.ConfigureDBGrid;
 //  dsSAlMin.DataSet.Active := true;



   with EditeSAlMin do
   begin
     Clear;
      Add('');
     Cabecalho[Count-1,0] := DBGGeral.Columns[VALOR_S].Title.caption ;
     OEdite[Count-1,0] := CrieDBEDit(DBGGeral.Columns[VALOR_S]);
    { with OEdite[Count-1,0] as TDBEdit do
     begin
       Field.onValidate := Valide_NumConta;
       Field.onSetText := tblNUMCONTASetText;
       Field.OnGetText := tblPlanoNumcontaGetText;
     end;}

     Cabecalho[Count-1,1] := DBGGeral.Columns[FGTS_S].Title.caption ;
     OEdite[Count-1,1] := CrieDBEDit(DBGGeral.Columns[FGTS_S]);

   end;
   EditeSalMin.ArmeEdicao;


   DBGGEral.DataSource := DsSalFAm;
   oSalFAm.DbGrid := DBGGEral;
//   dsSalFAm.DataSet.Active := true;
   oSalFAm.ConfigureDBGrid;
  // dsSalFAm.DataSet.Active := active;

   with EditeSalFAm do
   begin
     Clear;
     Add('');
     Cabecalho[Count-1,0] := DBGGeral.Columns[FAIXA_SF].Title.caption ;
     OEdite[Count-1,0] := CrieDBEDit(DBGGeral.Columns[FAIXA_SF]);
     { with OEdite[Count-1,0] as  TDBEdit do
        with Field as TNumericField do
        begin
          EditFormat := '9';
        end;}

     Cabecalho[Count-1,1] := DBGGeral.Columns[VALOR1_SF].Title.caption ;
     OEdite[Count-1,1] := CrieDBEDit(DBGGeral.Columns[VALOR1_SF]);

     Cabecalho[Count-1,2] := DBGGeral.Columns[VALOR2_SF].Title.caption ;
     OEdite[Count-1,2] := CrieDBEDit(DBGGeral.Columns[VALOR2_SF]);

     Add('');
     Cabecalho[Count-1,0] := DBGGeral.Columns[SALFAM_SF].Title.caption ;
     OEdite[Count-1,0] := CrieDBEDit(DBGGeral.Columns[SALFAM_SF]);


   end;

   EditeSalfam.ArmeEdicao;


   DBGGEral.DataSource := DsIRenda;
   oIRenda.DbGrid := DBGGEral;
   oIRenda.ConfigureDBGrid;

   with EditeIRenda do
   begin
     Clear;
     Add('');
     Cabecalho[Count-1,0] := DBGGeral.Columns[FAIXA_R].Title.caption ;
     OEdite[Count-1,0] := CrieDBEDit(DBGGeral.Columns[FAIXA_R]);

     Cabecalho[Count-1,1] := DBGGeral.Columns[BASE1_R].Title.caption ;
     OEdite[Count-1,1] := CrieDBEDit(DBGGeral.Columns[BASE1_R]);

     Cabecalho[Count-1,2] := DBGGeral.Columns[BASE2_R].Title.caption ;
     OEdite[Count-1,2] := CrieDBEDit(DBGGeral.Columns[BASE2_R]);

     Add('');
     Cabecalho[Count-1,0] := DBGGeral.Columns[ALIQ_R].Title.caption ;
     OEdite[Count-1,0] := CrieDBEDit(DBGGeral.Columns[ALIQ_R]);

     Cabecalho[Count-1,1] := DBGGeral.Columns[DEDUZIR_R].Title.caption ;
     OEdite[Count-1,1] := CrieDBEDit(DBGGeral.Columns[DEDUZIR_R]);

     ArmeEdicao;

   end;

   DBGGEral.DataSource := DsIRDEDU;
   oIRDEDU.DbGrid := DBGGEral;
 //  dsIRDEDU.DataSet.Active := true;
   oIRDEDU.ConfigureDBGrid;
  // dsIRDEDU.DataSet.Active := true;

   with EditeIRDEDU do
   begin
     Clear;
     Add('');
     Cabecalho[Count-1,0] := DBGGeral.Columns[DEDUCAO_IR].Title.caption ;
     OEdite[Count-1,0] := CrieDBEDit(DBGGeral.Columns[DEDUCAO_IR]);

     ArmeEdicao;

   end;

   DBGGEral.DataSource := DsSefip;
   oSEFIP.DbGrid := DBGGEral;
 //  dsSEFIP.DataSet.Active := true;
   oSEFIP.ConfigureDBGrid;
  // dsSEFIP.DataSet.Active := true;

   with EditeSEFIP do
   begin
     Clear;
     Add('');
     Cabecalho[Count-1,0] := DBGGeral.Columns[COD_SEFIP].Title.caption ;
     OEdite[Count-1,0] := CrieDBEDit(DBGGeral.Columns[COD_SEFIP]);
     Add('');
     Cabecalho[Count-1,0] := DBGGeral.Columns[DESCRICAO_SEFIP].Title.caption ;
     OEdite[Count-1,0] := CrieDBEDit(DBGGeral.Columns[DESCRICAO_SEFIP]);

     Add('');
     Cabecalho[Count-1,0] := DBGGeral.Columns[ENTSAI_SEFIP].Title.caption ;
     OEdite[Count-1,0] := CrieDBEDit(DBGGeral.Columns[ENTSAI_SEFIP]);
     with OEdite[Count-1,0] as TDBEdit do
         Field.onValidate := Valide_ENTSAI;



     ArmeEdicao;

   end;






   DBGGEral.DataSource := DsIndices;
   oIndices.DbGrid := DBGGEral;
 //  dsIndices.DataSet.Active := true;
   oIndices.ConfigureDBGrid;
  // dsIndices.DataSet.Active := true;





   with EditeIndices do
   begin
     Clear;
     Add('');
     Cabecalho[Count-1,0] := DBGGeral.Columns[CACAU_].Title.caption ;
     OEdite[Count-1,0] := CrieDBEDit(DBGGeral.Columns[CACAU_]);

     Cabecalho[Count-1,1] := DBGGeral.Columns[DOLAR_].Title.caption ;
     OEdite[Count-1,1] := CrieDBEDit(DBGGeral.Columns[DOLAR_]);

     Cabecalho[Count-1,2] := DBGGeral.Columns[UFIR_].Title.caption ;
     OEdite[Count-1,2] := CrieDBEDit(DBGGeral.Columns[UFIR_]);
     ArmeEdicao;

   end;

   with EditeDAta do
   begin
     Clear;
     Add('');
     Cabecalho[Count-1,0] := 'Nova Data';
     OEdite[Count-1,0] := dtdata1;
     ArmeEdicao;
  end;

  // dsFornecedor.DataSet.Active := true;

end;



procedure TFrmArvoreInss.tblPlanoNumContaGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin
     text := copy((Sender as TStringField).value,6,3)

end;

procedure TFrmArvoreInss.tblNUMCONTASetText(Sender: TField;  const Text: String);
var
contasub : string;
begin
  TStringField(Sender).value := text;
end;








// NavegaçaÒ e  Edicao na Arvore




procedure TFrmArvoreInss.SelecioneFiltro(tdata:TDateTime; tblTable:TAdoDataSet);
begin

 if (oFiltro <> nil) then

 with oFiltro do
 begin
    // ListRecord.Clear;
     otable.DisableControls;
  end;

 if uppercase(tblTable.Name) = 'TBLTABINSS' then
 begin
    oInss.oTable := DevolveQuery('Select * from TabInss  WHERE SUBS(DTOS(DATA),1,6) = '''+
       formatDateTime('yyyymm',tdata)+ ''' order by data,faixa',dmadofinan.PATH_TRABALHO,'',oInss.oTable);

    oFiltro := oInss;
    DsGeral := dsInss;
    EditeGEral := EditeInss;
 end
 else
 if uppercase(tblTable.Name) = 'TBLTABSAL' then
 begin
      oSalMin.oTable :=DevolveQuery('Select * from TabSal WHERE SUBS(DTOS(DATA),1,6) = '''+
       formatDateTime('yyyymm',tdata)+ ''' order by data',dmadofinan.PATH_TRABALHO,'',oSalMin.oTable);
      oFiltro := oSAlMin;
      DsGeral := dsSalMin;
      EditeGEral := EditeSalMin;
 end
 else
  if uppercase(tblTable.Name) = 'TBLTABSALFAM' then
   begin
      osalFam.oTable :=DevolveQuery('Select * from SalFam WHERE SUBS(DTOS(DATA),1,6) = '''+
       formatDateTime('yyyymm',tdata)+ ''' order by data,faixa',dmadofinan.PATH_TRABALHO,'',osalFam.oTable);
      oFiltro := oSAlFam;
      dsGEral := dsSalFAm;
      EditeGEral := EditeSalFam;
   end
   else
  if uppercase(tblTable.Name) = 'TBLTABSEFIP' then
  begin
      oFiltro := oSefip;
      dsGEral := dsSefip;
      EditeGEral := EditeSefip;
  end
  else
  if uppercase(tblTable.Name) = 'TBLTABIR' then
  begin
      oIRenda.oTable :=DevolveQuery('Select * from TABIR WHERE SUBS(DTOS(DATA),1,6) = '''+
       formatDateTime('yyyymm',tdata)+ ''' order by data,faixa',dmadofinan.PATH_TRABALHO,'',oIRenda.oTable);
     oFiltro := oIRENDA;
     dsGEral := dsIREnda;
     EditeGEral := EditeIRenda;
  end
  else
  if uppercase(tblTable.Name) = 'TBLDEDIRFONTE' then
  begin
      oIRDedu.oTable :=DevolveQuery('Select * from IRDEDU WHERE SUBS(DTOS(DATA),1,6) = '''+
       formatDateTime('yyyymm',tdata)+ ''' order by data',dmadofinan.PATH_TRABALHO,'',oIRDedu.oTable);
      oFiltro := oIRDEDU;
      dsGEral := dsIRDEDU;
      EditeGEral := EditeIRDEDU;
  end
  else
  if uppercase(tblTable.Name) = 'TBLINDPRECO' then
  begin
      oIndices.oTable := DevolveQuery('Select * from INDICES   WHERE SUBS(DTOS(DATA),1,6) = '''+
       formatDateTime('yyyymm',tdata)+ ''' order by data',dmadofinan.PATH_TRABALHO,'',oIndices.oTable);
      oFiltro := oINDICES;
       dsGEral := dsIndices;
       EditeGEral := EditeIndices;
  end
  else
  begin
      oFiltro := nil;
      dsGEral := nil;
      EditeGEral := nil;
      exit;
   end;



 with oFiltro do
 begin
   oTable.EnableControls;
   oTable.First;
 end;
 DBGGeral.DataSource := DsGeral;
 OFiltro.ConfigureDBGrid;
 with DBGGeral do
 begin
  if DBGGeral.parent.width < width then
  begin
      width := DBGGeral.parent.width;
       left := 0;
  end
  else
      Left :=  ((DBGGeral.Parent.width - DBGGeral.width) div 2) - 1;
 end;

  if (not oFiltro.oTable.Eof) then
  begin
     DBGGeral.Visible := true;
     DBGGeral.Show;
     DBGGeral.Refresh;
     // DsGeral.Dataset.Active := true;
      DsGeral.Dataset.First;
  end;



end;

procedure TFrmArvoreInss.tvProgramasChange(Sender: TObject;
  Node: TTreeNode);
var
tdata : TdateTime;
begin
with Sender as TTreeView do
begin
if tvProgramas.Selected.HasChildren then
begin
  dsGeral := nil;
  editeGeral := nil;
  dbgGeral.Visible := false;
  exit;
end;

if (Node.Data <> nil) and (Node.Parent.Data <> nil) then
begin

  tdata := TObjInss(Node.Data).data;

end
else
begin
  dsGeral := nil;
  editeGeral := nil;

  dbgGeral.Visible := false;
  exit;
end;


 try
   SelecioneFiltro(tdata,TAdoDataSet(Node.Parent.Data));

   dbgGeral.Visible := true;
   dbgGeral.Refresh;
 except
    raise;
 end

end;

end;


procedure TFrmArvoreInss.Nivelinferior1Click(Sender: TObject);
begin
end;

// Funcoes Gerais





// Rotinas de Controle da Gravação e Filtro

procedure TFrmArvoreInss.tblGeralBeforePost(DataSet: TDataSet);
var
nometabela:string;
begin
  if not(MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
  begin
     DataSet.Cancel;
     Abort;
  end;
 if uppercase(DataSet.Name) = 'TBLTABINSS' then nometabela := 'TabInss'
 else
 if uppercase(DataSet.Name) = 'TBLTABSAL' then nometabela := 'TabSal'
 else
 if uppercase(DataSet.Name) = 'TBLTABSALFAM' then nometabela := 'SalFam'
 else
 if uppercase(DataSet.Name) = 'TBLTABSEFIP' then nometabela := 'TABSEFIP'
 else
 if uppercase(DataSet.Name) = 'TBLTABIR' then  nometabela := 'TABIR'
 else
 if uppercase(DataSet.Name) = 'TBLDEDIRFONTE' then nometabela := 'IRDEDU'
 else
 if uppercase(DataSet.Name) = 'TBLINDPRECO' then nometabela := 'INDICES'
 else
    exit;
 GraveRegistro(DataSet,dmadofinan.PATH_TRABALHO,nometabela);
end;

procedure TFrmArvoreInss.tblGeralBeforeDelete(DataSet: TDataSet);
var
nometabela:string;
begin
  if not(MessageDlg('Confirma Exclusão?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
  begin
     DataSet.Cancel;
     Abort;
  end;
  if uppercase(DataSet.Name) = 'TBLTABINSS' then nometabela := 'TabInss'
 else
 if uppercase(DataSet.Name) = 'TBLTABSAL' then nometabela := 'TabSal'
 else
 if uppercase(DataSet.Name) = 'TBLTABSALFAM' then nometabela := 'SalFam'
 else
 if uppercase(DataSet.Name) = 'TBLTABSEFIP' then nometabela := 'TABSEFIP'
 else
 if uppercase(DataSet.Name) = 'TBLTABIR' then  nometabela := 'TABIR'
 else
 if uppercase(DataSet.Name) = 'TBLDEDIRFONTE' then nometabela := 'IRDEDU'
 else
 if uppercase(DataSet.Name) = 'TBLINDPRECO' then nometabela := 'INDICES'
 else
    exit;
 DeleteRegistro(DataSet,dmadofinan.PATH_TRABALHO,nometabela);

end;

procedure TFrmArvoreInss.tblDivsOnNewRecord(DataSet: TDataSet);
begin
  with DataSet as TAdoDataSet do
  begin
    if (not tvProgramas.Selected.HasChildren) and
        (tvProgramas.Selected.Data <> nil) and (tvProgramas.Selected.Parent.Data <> nil) then
    begin
        FieldbyName('DATA').asDateTime := TDate(TObjINss(tvProgramas.Selected.data).data);
    end;

  end;
end;




procedure TFrmArvoreInss.DataSetInsert1Execute(Sender: TObject);
begin
 if EditeGeral <> nil then
 begin

    EditeGeral.Inserte;
    dsGeral.Dataset.Insert;
 end;

end;




procedure TFrmArvoreInss.DataSetInsert1Update(Sender: TObject);
begin
if (dsGeral <> nil) and (dsGeral.Dataset <> nil) then
   (Sender as TAction).Enabled := dsGeral.DataSet.Active and dsGeral.DataSet.CanModify
else
   (Sender as TAction).enabled := false;
end;







procedure TFrmArvoreInss.DataSetEdit1Execute(Sender: TObject);
begin
 if EditeGeral <> nil then
 begin

    EditeGeral.Edite;
    dsGeral.Dataset.Edit;
 end;

end;



procedure TFrmArvoreInss.DataSetDelete1Execute(Sender: TObject);
begin
  dsGeral.Dataset.delete;
end;

procedure TFrmArvoreInss.DataSetDelete1Update(Sender: TObject);
begin
 if (dsGeral <> nil) and (dsGeral.Dataset <> nil) then
    (Sender as TAction).Enabled := dsGeral.DataSet.Active and dsGeral.DataSet.CanModify
            and not (dsGeral.DataSet.Bof and dsGeral.DataSet.Eof)
 else
    (Sender as TAction).enabled := false;


end;

procedure TFrmArvoreInss.DataSetPost1Execute(Sender: TObject);
begin

 if dsGeral.Dataset.State in [ dsInsert,dsEdit ] then
   try
     dsGeral.Dataset.Post;
   except
     dsGeral.DataSet.Cancel;
    end
    else
       dsGeral.Dataset.Cancel;

end;

procedure TFrmArvoreInss.DataSetPost1Update(Sender: TObject);
begin
   if (EditeGeral <> nil) and (dsGeral <> nil) and (dsGeral.Dataset <> nil)  then
     (Sender as TAction).Enabled := dsGeral.DataSet.Active and dsGeral.DataSet.CanModify
        and  (dsGeral.DataSet.State in dsEditModes)
   else
     (Sender as TAction).enabled := false;
end;

procedure TFrmArvoreInss.DataSetCancel1Execute(Sender: TObject);
begin
  dsGeral.Dataset.Cancel;
end;


procedure TFrmArvoreInss.DataSetCancel1Update(Sender: TObject);
begin
 if (dsGeral <> nil) and (EditeGeral <> nil) and (dsGeral.Dataset <> nil) then
   (Sender as TAction).Enabled := dsGeral.DataSet.Active and dsGeral.DataSet.CanModify
        and  (dsGeral.DataSet.State in dsEditModes)
else
   (Sender as TAction).enabled := false;


end;

procedure TFrmArvoreInss.ConsultaUpdate(Sender: TObject);
begin
    (Sender as TAction).enabled := false;
end;



procedure TFrmArvoreInss.SairExecute(Sender: TObject);
begin
Close;
end;


function TFrmArvoreInss.NovoCrieDbEdit(oField:TField):TDBEdit;
begin




end;



procedure TFrmArvoreInss.DBGGeralKeyPress(Sender: TObject;
  var Key: Char);
begin
   if (Key in [#32..#255]) then
   begin
      ToolEdite.Click;
   end;

end;


procedure TFrmArvoreInss.tvProgramasEnter(Sender: TObject);
var
tdata : TdateTime;

begin

with Sender as TTreeView do
begin
if tvProgramas.Selected = nil then exit;
if tvProgramas.Selected.HasChildren then
begin
  dsGeral := nil;
  editeGeral := nil;
  dbgGeral.Visible := false;
  exit;
end;

if (tvProgramas.Selected.Data <> nil) and (tvProgramas.Selected.Parent.Data <> nil) then
begin

  tdata := TObjInss(tvProgramas.Selected.Data).data;

end
else
begin
  dsGeral := nil;
  editeGeral := nil;

  dbgGeral.Visible := false;
  exit;
end;


 try
   SelecioneFiltro(tdata,TAdoDataSet(tvProgramas.Selected.Parent.Data));

   dbgGeral.Visible := true;
   dbgGeral.Refresh;
 except
    raise;
 end

end;

{   dsGeral := nil;
   EditeGeral := nil;}


end;


procedure TfrmArvoreInss.DataSetEdit1Update(Sender: TObject);
begin
if (dsGeral <> nil) and (dsGeral.Dataset <> nil) and
   (oFiltro <> nil) and (not oFiltro.oTable.Eof)  then
   (Sender as TAction).Enabled := dsGeral.DataSet.Active and dsGeral.DataSet.CanModify
else
   (Sender as TAction).enabled := false;

end;

procedure TfrmArvoreInss.SairUpdate(Sender: TObject);
begin
if (dsGeral = nil) then
  (Sender as TAction).enabled := true
else
begin
   if (((DsGeral.DataSet) <> nil) and (not (dsGeral.DataSet.state in [dsBrowse])))
       then
      (Sender as TAction).enabled := false
   else
      (Sender as TAction).enabled := true;
end;

end;

procedure TfrmArvoreInss.NovaDataUpdate(Sender: TObject);
begin
if (dsGeral = nil) and (tvProgramas.Selected.Level = 1) then
  (Sender as TAction).enabled := true
else
  (Sender as TAction).enabled := false;
end;




procedure TfrmArvoreInss.NovaDataExecute(Sender: TObject);

begin
 if tvProgramas.Selected = nil then exit;
 if tvProgramas.Selected.Level <> 1 then exit;
// inicialNode := tvProgramas.Selected;
  EditeData.Edite;
end;

procedure TFrmArvoreInss.NovaDataConfirma(Sender: TObject);
var
objInss : TObjInss;
begin
   if MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) <> mrNo then
  begin

     if tvProgramas.Selected.Level <> 1 then exit;

     objInss := TObjInss.Create;
     objinss.data := dtData1.Date;

     tvProgramas.Items.AddChildObject(tvProgramas.Selected,formatDAteTime('mm/yyyy',objinss.data),
             objinss);
  end;

end;

procedure TfrmArvoreInss.Valide_EntSai(Sender: TField);
begin
  with sender as TField do
  begin
    if (trim(text) = '') then exit;
     if not((trim(text) = 'E') or   (trim(Text) = 'S')) then
       raise ERangeError.CreateFmt('E ou S',[]);
  end;

end;

end.
