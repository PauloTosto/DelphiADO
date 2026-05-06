 unit FFerias;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, DBGrids, ExtCtrls,Db, Vcl.OleServer, WordXP, Vcl.StdCtrls, //Funcoes,
  ComCtrls, SelFerias, variants,
    ntableAdo,  funcoes_check,
  ADODB, funcoes_server, DBXJSON, funcoes_uti, funcoes_conversao,
  funcoes_trab_cliente, System.DateUtils;//, funcoes_NovoSelecao;
                              // DBfuncoes,
                                                           //NTable1, Db, DbTables,
type
  TfrmFerias = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    DBGrid1: TDBGrid;
    dsFerias: TDataSource;
    btnAdiciona: TButton;
    Button1: TButton;
    Button2: TButton;
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure MudeFiltro1;
    procedure tblFeriasNomeSetText(Sender: TField; const Text: String);
    procedure tblFeriasNomeGetText(Sender: TField; var Text: String;
         DisplayText: Boolean);
    procedure tblFeriasTipoSetText(Sender: TField; const Text: String);
    procedure tblFeriasTipoGetText(Sender: TField; var Text: String;
         DisplayText: Boolean);
    procedure Muda_Calcule(Sender: TField);
    procedure Muda_DataPagamento(Sender: TField);
    procedure CalculeCampos(DataSet: TDataSet);
    procedure btnAdicionaClick(Sender: TObject);
    procedure DBGrid1EditButtonClick(Sender: TObject);
    procedure Button1Click(Sender: TObject);
    procedure tblFeriasBeforeDelete(DataSet: TDataSet);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure Button2Click(Sender: TObject);
  private
    FNome : TField;
    FField : Array[0..6] of TField;
    PesquisaGozo : boolean;
    CamposExcluidos : TStrings;

    procedure tblTransfereFeriasBeforePost(DataSet: TDataSet);
    procedure ValideGozo_Fim(Sender: TField);
    procedure ValideAbono(Sender: TField);
    function ConstruaFerias(DataSet: TDataSet): TAdoDataSet;
    { Private declarations }
  public
    WordApplication1 : TWordApplication;
    oFiltro : TAdoFiltroEspecial;
    oAtualFolha : TAtualizaFolha_Cliente;
    adoFerias : TAdoDataSet;
    DataMes: TDateTime;

    adoFeriasAquisicao : TAdoDataSet;
    { Public declarations }

    {

    Vai precisar separar .
    VlR_SALBASE (sem terço )
    VLR_MEDIA  (sem terço )
    ABONO_SEM_TERC
    TERC_ABONO
    ABONO_SALBASE
    ABONO_MEDIA


    }





  end;
 NovoObj = class(TObject)
  cod : string;
  salbase : double;
  admi : TDateTime;
    salmedia :double;
  aquis_fim:Tdatetime;
  nomecad,setor,centro:string;
  FALTAS : INTEGER;
  limitedegozo:Tdatetime;

 end;
  // function Valor_FGts(salario:double;tdata:TDateTime):double;
var
  frmFerias: TfrmFerias;


implementation

uses  u_dmadofinan,           FPesqFerias,frescisaonovo; //dmtrab, dmfinanc;

{$R *.DFM}

procedure TfrmFerias.FormCreate(Sender: TObject);
var
 adoFeriasPadrao : TadoDataSet;
begin
 CamposExcluidos := TStringList.Create;
 CamposExcluidos.Add('CCENTRO');
 CamposExcluidos.Add('NOMECAD');
 CamposExcluidos.Add('CARTTRAB');
 CamposExcluidos.Add('SERIE');
 CamposExcluidos.Add('NUMERO');
 CamposExcluidos.Add('CODCAD');
 CamposExcluidos.Add('LANCADO');
 CamposExcluidos.Add('PAGO');

 if fselferias.medDataDe.Enabled  then
 begin
    PesquisaGozo := true;
    if fselferias.medDataDe.Text <> '  /  /  ' then
        DataMes := StrToDate(fselferias.medDatade.Text);
 end
 else
 begin
    if fselferias.medatapag.Enabled and (fselferias.medatapag.Text <> '  /  /  ')  then
         DataMes := StrToDate(fselferias.medatapag.Text);
     PesquisaGozo := false;
 end;

 adoFeriasPadrao := TAdoDataSet.Create(self);
 adoFeriasPadrao := DevolveQuery('Select * from ferias where id = 0',dmadofinan.PATH_TRABALHO,'',adoFeriasPadrao);

 // se houver id = 0 refaça todos os ids....
 if adoFeriasPadrao.RecordCount > 0 then
 begin
     GenericoAdoEdite('UPDATE FERIAS SET ID = RECNO()',dmadofinan.PATH_TRABALHO);
 end;


 adoFerias := ConstruaFerias(adoFeriasPadrao);

oFiltro := TAdoFiltroEspecial.Create(self);
  with oFiltro  do
  begin
     oTable := adoferias;                  //'tbl1Ferias';
     oTable.BeforeDelete := tblFeriasBeforeDelete;
     oTable.BeforePost :=tblTransfereFeriasBeforePost;

  end;
  dsFerias.Dataset := oFiltro.oTable;
  DBGrid1.DataSource := dsFerias;

  DBGrid1.Columns.Clear;
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('Data');
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('Cod');
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('cCentro');
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('AQUIS_INI');
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('AQUIS_FIM');
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('DIASABONO');

  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('GOZO_INI');
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('GOZO_FIM');

  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('SALBASE');
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('MEDIA');
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('TIPO');

  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('Vlr');
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('TERCVlr');
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('SalCont');
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('VLRABONO');


  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('FERIAS_BASE');
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('FERIAS_MEDIA');
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('ABONO_PEC_BASE');
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('ABONO_PEC_MEDIA');
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('ABONO_TERC');
  {
  FERIAS_BASE
  FERIAS_MEDIA] [numeric](19, 4) NULL,
	    [ABONO_TERC] [numeric](19, 4) NULL,
	 [ABONO_PEC_MEDIA] [numeric](19, 4) NULL,
	 [ABONO_PEC_BASE] [numeric](19, 4) NULL}


  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('SalFam');
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('INss');
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('IRF');

  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('VLRLIQ'); //cLiquido
  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('FGTS');

  DBGrid1.Columns.Add.Field  := dsFerias.DataSet.FieldByName('FALTAS');


  DBGrid1.Columns.Items[0].Title.Caption := 'Pagamento';
  DBGrid1.Columns.Items[0].Width := 6*12;


  DBGrid1.Columns.Items[1].Title.Caption := 'Nome do Trabalhador';
  DBGrid1.Columns.Items[1].Width := 6*35;
   DBGrid1.Columns.Items[1].ReadOnly := true;

  DBGrid1.Columns.Items[2].Title.Caption := 'Centro';
  DBGrid1.Columns.Items[2].Width := 6*5;
   DBGrid1.Columns.Items[1].ReadOnly := true;

  DBGrid1.Columns.Items[3].Title.Caption := 'Aquis.(ini)';
  DBGrid1.Columns.Items[3].Width := 6*12;
 DBGrid1.Columns.Items[3].ReadOnly := true;

  DBGrid1.Columns.Items[4].Title.Caption := 'Aquis.(fim)';
  DBGrid1.Columns.Items[4].Width := 6*12;
 DBGrid1.Columns.Items[4].ReadOnly := true;
 //

  DBGrid1.Columns.Items[5].Title.Caption := 'Abono';
  DBGrid1.Columns.Items[5].Width := 6*5;


  DBGrid1.Columns.Items[6].Title.Caption := 'Gozo(ini)';
  DBGrid1.Columns.Items[6].Width := 6*12;
  DBGrid1.Columns.Items[6].ButtonStyle := cbsEllipsis;

  DBGrid1.Columns.Items[7].Title.Caption := 'Gozo(fim)';
  DBGrid1.Columns.Items[7].Width := 6*12;

  DBGrid1.Columns.Items[8].Title.Caption := 'Salário Base';
  DBGrid1.Columns.Items[8].Width := 6*13;
 DBGrid1.Columns.Items[8].ReadOnly := true;

  DBGrid1.Columns.Items[9].Title.Caption := 'Média Salários';
  DBGrid1.Columns.Items[9].Width := 6*13;
 DBGrid1.Columns.Items[9].ReadOnly := true;

  DBGrid1.Columns.Items[10].Title.Caption := 'Base Cálculo';
  DBGrid1.Columns.Items[10].Width := 6*13;

  DBGrid1.Columns.Items[10].PickList.Add('Salário Base');
  DBGrid1.Columns.Items[10].PickList.Add('Média Salários');




  DBGrid1.Columns.Items[11].Title.Caption := 'Remun. Ferias';
  DBGrid1.Columns.Items[11].Width := 6*13;
  DBGrid1.Columns.Items[11].ReadOnly := true;

  DBGrid1.Columns.Items[12].Title.Caption := 'Adic. Terço';
  DBGrid1.Columns.Items[12].Width := 6*13;
  DBGrid1.Columns.Items[12].ReadOnly := true;

  DBGrid1.Columns.Items[13].Title.Caption := 'Sal. Contrib.';
  DBGrid1.Columns.Items[13].Width := 6*13;
  DBGrid1.Columns.Items[13].ReadOnly := true;

  DBGrid1.Columns.Items[14].Title.Caption := 'Abono Pec.';
  DBGrid1.Columns.Items[14].Width := 6*13;
  DBGrid1.Columns.Items[14].ReadOnly := true;


  DBGrid1.Columns.Items[15].Title.Caption := 'Ferias(Base)';
  DBGrid1.Columns.Items[15].Width := 6*13;
  DBGrid1.Columns.Items[15].ReadOnly := true;

  DBGrid1.Columns.Items[16].Title.Caption := 'Ferias(Me)';
  DBGrid1.Columns.Items[16].Width := 6*13;
  DBGrid1.Columns.Items[16].ReadOnly := true;

  DBGrid1.Columns.Items[17].Title.Caption := 'Abono(Base)';
  DBGrid1.Columns.Items[17].Width := 6*13;
  DBGrid1.Columns.Items[17].ReadOnly := true;

  DBGrid1.Columns.Items[18].Title.Caption := 'Abono(Me)';
  DBGrid1.Columns.Items[18].Width := 6*13;
  DBGrid1.Columns.Items[18].ReadOnly := true;

  DBGrid1.Columns.Items[19].Title.Caption := 'Abono(1/3)';
  DBGrid1.Columns.Items[19].Width := 6*13;
  DBGrid1.Columns.Items[19].ReadOnly := true;





  DBGrid1.Columns.Items[20].Title.Caption := 'Sal. Fam.';
  DBGrid1.Columns.Items[20].Width := 6*11;
 DBGrid1.Columns.Items[20].ReadOnly := true;

  DBGrid1.Columns.Items[21].Title.Caption := ' I N S S';
  DBGrid1.Columns.Items[21].Width := 6*11;
 DBGrid1.Columns.Items[21].ReadOnly := true;

  DBGrid1.Columns.Items[22].Title.Caption := ' IRFONTE';
  DBGrid1.Columns.Items[22].Width := 6*11;
 DBGrid1.Columns.Items[22].ReadOnly := true;

  DBGrid1.Columns.Items[23].Title.Caption := 'Vlr. Liquido';
  DBGrid1.Columns.Items[23].Width := 6*13;
 DBGrid1.Columns.Items[23].ReadOnly := true;

  DBGrid1.Columns.Items[24].Title.Caption := 'Vlr.FGTS ';
  DBGrid1.Columns.Items[24].Width := 6*13;
  DBGrid1.Columns.Items[24].ReadOnly := true;

  DBGrid1.Columns.Items[25].Title.Caption := 'Faltas';
  DBGrid1.Columns.Items[25].Width := 6*8;
 DBGrid1.Columns.Items[25].ReadOnly := true;


Application.CreateForm(TfrmFeriasVenc,frmFeriasVenc);


MudeFiltro1;
end;


procedure TfrmFerias.FormDestroy(Sender: TObject);
begin

  with oFiltro do
  begin
    if oTable.Active then
       oTable.Active := False;
  end;
  oFiltro.Destroy;
  FrmFeriasVenc.Destroy;
end;

function TfrmFerias.ConstruaFerias(DataSet: TDataSet): TAdoDataSet;
var
  // adopesq:TAdoDataSet;
  i: Integer;
begin
  adoFerias := TAdoDataSet.Create(self);
  for i := 0 to DataSet.FieldDefs.Count - 1 do
    begin
      adoFerias.FieldDefs.Add(
         DataSet.FieldDefs[i].Name,
         DataSet.FieldDefs[i].DataType,
         DataSet.FieldDefs[i].Size);

    end;

  with adoFerias.FieldDefs.AddFieldDef do
    begin
      Name := 'Lancado';
      DataType := ftBoolean;
    end;
  with adoFerias.FieldDefs.AddFieldDef do
    begin
      Name := 'Pago';
      DataType := ftBoolean;
    end;
    with adoFerias.FieldDefs.AddFieldDef do
    begin
      Name := 'cCentro';
      DataType := ftString;
      Size := 4;
    end;


  adoFerias.CreateDataSet;

    (adoFerias.FieldByName('TIPO') as TStringField).OnSetText :=
    tblFeriasTipoSetText;
  (adoFerias.FieldByName('TIPO') as TStringField).OnGetText :=
    tblFeriasTipoGetText;
   adoFerias.FieldByName('TIPO').OnChange :=
                       Muda_Calcule;


   (adoFerias.FieldByName('COD') as TStringField).OnSetText := tblFeriasNomeSetText;
   (adoFerias.FieldByName('COD') as TStringField).OnGetText := tblFeriasNomeGetText;

       adoFerias.FieldByName('DATA').onchange := Muda_DataPagamento;

      TBCDField(adoFerias.FieldByName('SALBASE')).DisplayFormat := '#,###,##0.00';
      TBCDField(adoFerias.FieldByName('SALBASE')).EditFormat := '#,###,##0.00';


      TBCDField(adoFerias.FieldByName('MEDIA')).DisplayFormat := '#,###,##0.00';
      TBCDField(adoFerias.FieldByName('MEDIA')).EditFormat := '#,###,##0.00';

      TBCDField(adoFerias.FieldByName('VLR')).DisplayFormat := '#,###,##0.00';
      TBCDField(adoFerias.FieldByName('VLR')).EditFormat := '#,###,##0.00';

      TBCDField(adoFerias.FieldByName('TERCVLR')).DisplayFormat := '#,###,##0.00';
      TBCDField(adoFerias.FieldByName('TERCVLR')).EditFormat := '#,###,##0.00';

      TBCDField(adoFerias.FieldByName('VLRABONO')).DisplayFormat := '#,###,##0.00';
      TBCDField(adoFerias.FieldByName('VLRABONO')).EditFormat := '#,###,##0.00';

     TBCDField(adoFerias.FieldByName('DIASABONO')).DisplayFormat := '#0';
      TBCDField(adoFerias.FieldByName('DIASABONO')).EditFormat := '#0';
        adoFerias.FieldByName('DIASABONO').OnValidate :=  ValideAbono;
       adoFerias.FieldByName('DIASABONO').OnChange :=
                       Muda_Calcule;


      TBCDField(adoFerias.FieldByName('SALCONT')).DisplayFormat := '#,###,##0.00';
      TBCDField(adoFerias.FieldByName('SALCONT')).EditFormat := '#,###,##0.00';


      TBCDField(adoFerias.FieldByName('FERIAS_BASE')).DisplayFormat := '#,###,##0.00';
      TBCDField(adoFerias.FieldByName('FERIAS_BASE')).EditFormat := '#,###,##0.00';

       TBCDField(adoFerias.FieldByName('FERIAS_MEDIA')).DisplayFormat := '#,###,##0.00';
      TBCDField(adoFerias.FieldByName('FERIAS_MEDIA')).EditFormat := '#,###,##0.00';

          TBCDField(adoFerias.FieldByName('ABONO_PEC_BASE')).DisplayFormat := '#,###,##0.00';
      TBCDField(adoFerias.FieldByName('ABONO_PEC_BASE')).EditFormat := '#,###,##0.00';

      TBCDField(adoFerias.FieldByName('ABONO_PEC_MEDIA')).DisplayFormat := '#,###,##0.00';
      TBCDField(adoFerias.FieldByName('ABONO_PEC_MEDIA')).EditFormat := '#,###,##0.00';

       TBCDField(adoFerias.FieldByName('ABONO_TERC')).DisplayFormat := '#,###,##0.00';
      TBCDField(adoFerias.FieldByName('ABONO_TERC')).EditFormat := '#,###,##0.00';




      TDateField(adoFerias.FieldByName('AQUIS_FIM')).EditMask := '99/99/9999;1; ';
      TDateField(adoFerias.FieldByName('AQUIS_INI')).EditMask := '99/99/9999;1; ';


      TDateField(adoFerias.FieldByName('GOZO_FIM')).EditMask := '99/99/9999;1; ';
      TDateField(adoFerias.FieldByName('GOZO_FIM')).onvalidate := ValideGozo_Fim;
      TDateField(adoFerias.FieldByName('GOZO_FIM')).onchange := Muda_DataPagamento;

       TDateField(adoFerias.FieldByName('GOZO_INI')).EditMask := '99/99/9999;1; ';
       TDateField(adoFerias.FieldByName('GOZO_FIM')).onchange := Muda_DataPagamento;

      TBCDField(adoFerias.FieldByName('SALFAM')).DisplayFormat := '###,##0.00';
      TBCDField(adoFerias.FieldByName('SALFAM')).EditFormat := '###,##0.00';

      TBCDField(adoFerias.FieldByName('INSS')).DisplayFormat := '###,##0.00';
      TBCDField(adoFerias.FieldByName('INSS')).EditFormat := '###,##0.00';

      TBCDField(adoFerias.FieldByName('IRF')).DisplayFormat := '###,##0.00';
      TBCDField(adoFerias.FieldByName('IRF')).EditFormat := '###,##0.00';

      TBCDField(adoFerias.FieldByName('VLRLIQ')).DisplayFormat := '#,###,##0.00';
      TBCDField(adoFerias.FieldByName('VLRLIQ')).EditFormat := '#,###,##0.00';   //cliquido

      TBCDField(adoFerias.FieldByName('FALTAS')).DisplayFormat := '##0';
      TBCDField(adoFerias.FieldByName('FALTAS')).EditFormat := '##0';

      TBCDField(adoFerias.FieldByName('FGTS')).DisplayFormat := '#,###,##0.00';
      TBCDField(adoFerias.FieldByName('FGTS')).EditFormat := '#,###,##0.00';   //cliquido


      TBCDField(adoFerias.FieldByName('EDUC')).DisplayFormat := '##,##0.00';
      TBCDField(adoFerias.FieldByName('TERC')).DisplayFormat :=
        '##,##0.00';

    result := adoFerias;
end;





procedure TfrmFerias.Muda_Calcule(Sender: TField);
begin
  if (oFiltro.oTable as TDataSet).State in [dsEdit] then
      CalculeCampos(oFiltro.oTable);
end;

procedure TfrmFerias.Muda_DataPagamento(Sender: TField);
begin
  if (oFiltro.oTable as TDataSet).State in [dsEdit] then
  begin
      oFiltro.oTable.post;
  end;
end;

procedure TfrmFerias.MudeFiltro1;
var
ret : boolean;
BMark : TBytes;
data1 : TDateTime;
Ano,Mes,Dia : word;
str : string;
begin
 DecodeDate(DataMes,Ano,Mes,Dia);
 Dia   := 1;
 Data1 := EncodeDate(Ano,Mes,Dia);
 oFiltro.oTable.DisableControls;
 //oFiltro.oTable.OnCalcFields := nil;
  if PesquisaGozo then                 //'NOMECAD','CARTtRAB','SERIE','NUMERO'
      str := 'SELECT Ferias.*,CLTCAD.GLECAD as cCentro,CLTCAD.CODCAD,CLTCAD.NOMECAD,CLTCAD.CARTTRAB,CLTCAD.SERIE,CLTCAD.NUMERO FROM Ferias,CLTCAD where '+
          ' CLTCAD.CODCAD = Ferias.COD AND '+
        ' SUBSTR(DTOS(GOZO_INI),1,6) = '''+
                 FormatDateTime('yyyymm',Data1)+ ''' ORDER BY GOZO_INI'
  else
      str := 'SELECT Ferias.*,CLTCAD.GLECAD as CCentro,CLTCAD.CODCAD,CLTCAD.NOMECAD,CLTCAD.CARTTRAB,CLTCAD.SERIE,CLTCAD.NUMERO FROM Ferias,CLTCAD where '+
                ' CLTCAD.CODCAD = Ferias.COD AND '+
                  'SUBSTR(DTOS(DATA),1,6) = '''+
                 FormatDateTime('yyyymm',Data1)+ ''' ORDER BY DATA';

  oFiltro.oTable := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',oFiltro.oTable);


 oFiltro.oTable.EnableControls;

end;


procedure TfrmFerias.tblFeriasBeforeDelete(DataSet: TDataSet);
begin
     DeleteRegistro(DataSet,dmadofinan.PATH_TRABALHO,'FERIAS');
end;


procedure TfrmFerias.tblTransfereFeriasBeforePost(DataSet: TDataSet);
begin
  GraveRegistro(oFiltro.oTable,dmadoFinan.PATH_TRABALHO,'FERIAS',CamposExcluidos);
end;



procedure TFrmFerias.tblFeriasNomeGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
begin
    text := ofiltro.oTable.FieldbyName('NOMECAD').AsString;//CltCadNome((Sender as TstringField).Value);
end;

procedure TFrmFerias.tblFeriasNomeSetText(Sender: TField; const Text: String);
begin
  (Sender As TstringField).Value := ofiltro.oTable.FieldbyName('CODCAD').AsString;//CLTCADCod(text);

end;


procedure TFrmFerias.CalculeCampos(DataSet: TDataSet);
var
tbase : double;
tmedia_acres : double;
tBaseOnly : double;
tdepend : integer;
tsalfam : double;

tsalbase,tsalmed, tvlrabonosimples : double;
fatorDiasFerias,tinss : double;
diasgozoferias : double;
tbeforepost : TDataSetNotifyEvent;
begin


  with DataSet  do
  begin

     if DataSet.State in [dsBrowse] then exit;
     tbeforepost := DataSet.Beforepost;
     DataSet.Beforepost := nil;

     if DataSet.State in [dsEdit] then
     begin
        DataSet.Post;
        DataSet.Edit;
     end;



   if (FieldByName('SALBASE').isNull and
      FieldByName('Media').isNull) then
   begin
     // Edit;
      FieldbyName('Vlr').Value := 0;
      FieldbyName('TercVlr').Value := 0;
      FieldbyName('VlrAbono').Value := 0;
      FieldbyName('SalCont').Value := 0;
      GraveRegistro(DataSet,dmadoFinan.PATH_TRABALHO,'FERIAS',CamposExcluidos);
      Post;
      DataSet.Beforepost := tbeforepost;
      exit;
   end;
  // Edit;
   FieldbyName('cCentro').Value := CLTCADCentro(FieldbyName('COD').Value);

   if (FieldByName('TIPO').asString) <> '' then
   begin
      if (FieldByName('MEDIA').isNull) or (FieldByName('MEDIA').value = 0) then
         tbase := 0
      else
         tbase := FieldByName('MEDIA').asFloat;
   end
   else
   begin
      if (FieldByName('SALBASE').isNull) or (FieldByName('SALBASE').value = 0) then
         tbase := 0
      else
         tbase := FieldByName('SALBASE').asFloat;
   end;
   tBaseOnly := FieldByName('SALBASE').asFloat;




   fatorDiasFerias := DireitoFerias_Faltas(FieldByName('FALTAS').asInteger);//FieldByName('DIASFE').asInteger;

    //if  (FormatDateTime('yyyymm',FieldbyName('GOZO_INI').AsDateTime) > '201905')  then
    //BEGIN
       tbase := ptRound((tbase * fatorDiasFerias)/30,2);
       tbaseonly := ptRound((tbaseonly * fatorDiasFerias)/30,2);

       tmedia_acres := tbase - tBaseOnly;

    //END
    //ELSE
    //BEGIN
     //   tbase := ptRound(tbase * (fatorDiasFerias/30),2);
    //END;



   tvlrabonosimples := 0;



   if FieldbyName('DIASABONO').isNull then
   begin
      FieldbyName('Vlr').Value := tbase;
      FieldbyName('TercVlr').Value := ptround(tbase/3,2);
      FieldbyName('VlrAbono').Value := 0;

      FieldbyName('FERIAS_BASE').Value := tbaseOnly;
      FieldbyName('FERIAS_MEDIA').Value := tmedia_acres;

   {   [FERIAS_BASE] [numeric](19, 4) NULL,
	    [FERIAS_MEDIA] [numeric](19, 4) NULL,
	    [ABONO_TERC] [numeric](19, 4) NULL,
	 [ABONO_PEC_MEDIA] [numeric](19, 4) NULL,
	 [ABONO_PEC_BASE] [numeric](19, 4) NULL
    }

   end
   else
   begin
       if  (FormatDateTime('yyyymm',FieldbyName('GOZO_INI').AsDateTime) > '201905')  then
       BEGIN
        FieldbyName('Vlr').Value := ptround(((tbase*(30-FieldbyName('DIASABONO').value))/30),2);
        FieldbyName('TercVlr').Value := ptround(FieldbyName('Vlr').Value/3,2);

        FieldbyName('VlrAbono').Value := ptround(((tbase*FieldbyName('DIASABONO').value)/30),2);

        FieldbyName('FERIAS_BASE').Value := ptround(((tbaseOnly*(30-FieldbyName('DIASABONO').value))/30),2);
        FieldbyName('FERIAS_MEDIA').Value := FieldbyName('Vlr').Value
          -  FieldbyName('FERIAS_BASE').Value;

        FieldbyName('ABONO_PEC_BASE').Value :=  ptround(((tbaseOnly*FieldbyName('DIASABONO').value)/30),2);
        FieldbyName('ABONO_PEC_MEDIA').Value := FieldbyName('VlrAbono').Value - FieldbyName('ABONO_PEC_BASE').Value;
      END
      ELSE
      BEGIN
       FieldbyName('Vlr').Value := ptround(tbase*( (30-FieldbyName('DIASABONO').value)/30),2);
       FieldbyName('TercVlr').Value := ptround(FieldbyName('Vlr').Value/3,2);
       FieldbyName('VlrAbono').Value := ptround(tbase*(FieldbyName('DIASABONO').value/30),2);


      END;
      tvlrabonosimples := FieldbyName('VlrAbono').Value;
      FieldbyName('VlrAbono').Value := FieldbyName('VlrAbono').Value +
       ptround((FieldbyName('VlrAbono').Value/3),2);
      FIELDBYNAME('ABONO_TERC').Value := ptround((tvlrabonosimples/3),2);


   end;


   FieldbyName('SalCont').Value := FieldbyName('Vlr').Value +FieldbyName('TercVlr').Value;

   tdepend := oAtualFOlha.Pesquise_Dep(FieldbyName('COD').asString,Fieldbyname('GOZO_FIM').asDateTime);  // pg_110b.prg
   IF tdepend > 0 then
   begin
     if (Fieldbyname('GOZO_INI').asDateTime >= strtodate('04/01/2009') ) then
     BEGIN
        if (FormatDateTime('yyyymm',FieldbyName('GOZO_INI').AsDateTime) > '201905') then
        BEGIN
            if (FormatDateTime('yyyymm',FieldbyName('GOZO_INI').AsDateTime) > '201909') then
            BEGIN
               FieldbyName('Salfam').Value := 0;
            END
            ELSE
               FieldbyName('Salfam').Value :=  oAtualfolha.Calc_SalFam(Fieldbyname('GOZO_FIM').asDateTime,FieldbyName('VLR').Value,tdepend)
        END
        ELSE
            FieldbyName('Salfam').Value :=  oAtualfolha.Calc_SalFam(Fieldbyname('GOZO_FIM').asDateTime,FieldbyName('SalCont').Value+tvlrabonosimples,tdepend)
     END
     else
       FieldbyName('Salfam').Value :=  oAtualfolha.Calc_SalFam(Fieldbyname('GOZO_FIM').asDateTime,FieldbyName('SalCont').Value,tdepend);
   end
   else
     FieldbyName('Salfam').Value := 0;

   FieldbyName('INSS').Value :=  oAtualfolha.CalcINSS(Fieldbyname('GOZO_FIM').asDateTime,FieldbyName('SalCont').Value);
   tinss := FieldbyName('INSS').Value;

   FieldbyName('IRF').Value :=  oAtualfolha.CalcIRF(Fieldbyname('COD').asString,Fieldbyname('GOZO_FIM').asDateTime,FieldbyName('SalCont').Value,tinss);

   if  (FormatDateTime('yyyymm',FieldbyName('GOZO_INI').AsDateTime) > '201905') THEN
   BEGIN
       IF (FieldbyName('IRF').Value < 10) then
           FieldbyName('IRF').Value := 0;
   END;

   FieldbyName('VlrLiq').Value := FieldbyName('SalCont').Value + FieldbyName('VlrAbono').Value +
             FieldbyName('Salfam').Value - FieldbyName('INSS').Value - FieldbyName('IRF').Value;


  if  not ((FieldbyName('SalCont').isnull ) or  (FieldbyName('DATA').isnull )) then
     FieldbyName('FGTS').Value :=  oAtualFolha.Valor_FGts(FieldbyName('SalCont').Value,FieldByName('DATA').value);

   FieldbyName('EDUC').value :=  ptRound(0.025 * (FieldbyName('VLR').value + FieldbyName('TERCVLR').value ),2);
   FieldbyName('TERC').value :=  ptRound(0.002 * (FieldbyName('VLR').value + FieldbyName('TERCVLR').value ),2);


    GraveRegistro(DataSet,dmadoFinan.PATH_TRABALHO,'FERIAS',CamposExcluidos);
   post;
  end;
  DataSet.Beforepost := tbeforepost;
end;



procedure TfrmFerias.btnAdicionaClick(Sender: TObject);
//var
//BMark, BMark2 : TBookMark;
//tguarde : NovoObj;

//tsalmin : double;
var
fatorDiasFerias:integer;
begin
// tsalmin := CalcSalMin(DataMes);
 frmFeriasVenc.DataMes := DataMes;

 frmFeriasVenc.oAtualFolha := self.oAtualFolha;

 with frmFeriasVenc do begin

  if ShowModal = mrOk then
    if sgFerias.Objects[1,sgFerias.Row] <> nil then
    begin //
      AdoFeriasAquisicao.GotoBookmark(TObjBookMark(sgFerias.Objects[1,sgFerias.Row]).bmark);
      //tguarde := NovoObj(sgFerias.Objects[1,sgFerias.Row]);
  With DsFerias do
     with Dataset do
     begin
      insert;
      // Append;
      FieldByName('COD').AsString :=
              AdoFeriasAquisicao.FieldByName('COD').AsString;//tguarde.cod;

      FieldByName('AQUIS_FIM').AsDateTime :=
             AdoFeriasAquisicao.FieldByName('AQUIS_FIM').AsDateTime;
      FieldByName('AQUIS_INI').AsDateTime :=
         (UmAnoaMenos(AdoFeriasAquisicao.FieldByName('AQUIS_FIM').AsDateTime) + 1);
      FieldByName('SALBASE').asFloat :=oAtualfolha.CalcSalbase(FieldByName('COD').AsString,

       AdoFeriasAquisicao.FieldByName('SALBASE').asFloat,AdoFeriasAquisicao.FieldByName('ADMI').AsDateTime,Datames);

      FieldByName('MEDIA').asFloat :=
        oAtualFolha.CalcSalMedio(FieldByName('COD').AsString,FieldByName('AQUIS_INI').AsDateTime,
          FieldByName('AQUIS_FIM').AsDateTime,
            FieldByName('SALBASE').asFloat) +  FieldByName('SALBASE').asFloat;



      FieldByName('FALTAS').asInteger := AdoFeriasAquisicao.FieldByName('FALTAS').asInteger;
      FieldBYname('DIASFE').AsInteger := DireitoFerias_Faltas(FieldByName('FALTAS').asInteger);
      fieldbyname('TIPO').asstring := 'M';


      FieldByName('NOMECAD').asString := AdoFeriasAquisicao.FieldByName('NOMECAD').asString;
      FieldByName('CODCAD').asString := AdoFeriasAquisicao.FieldByName('COD').asString;
      FieldByName('CCENTRO').asString := AdoFeriasAquisicao.FieldByName('CENTRO').asString;

      FieldByName('CARTTRAB').asString := AdoFeriasAquisicao.FieldByName('CARTTRAB').asString;
     FieldByName('SERIE').asString := AdoFeriasAquisicao.FieldByName('SERIE').asString;
      FieldByName('NUMERO').asString := AdoFeriasAquisicao.FieldByName('NUMERO').asString;

      FieldByName('GOZO_INI').asDateTime := PrimeiroDiaMes(DataMes);
      FieldByName('DATA').Value := FieldByName('GOZO_INI').asDateTime-2;
      try
      FieldByName('GOZO_FIM').asDateTime :=  (FieldByName('GOZO_INI').asDateTime + 30)-1;
      except
        fatorDiasFerias := DireitoFerias_Faltas(FieldByName('FALTAS').asInteger);
        FieldByName('GOZO_FIM').asDateTime :=  (FieldByName('GOZO_INI').asDateTime + fatordiasferias)-1;
      end;
      FieldByName('DIASABONO').asInteger := 0;





    //  Post;
      try
        CalculeCampos(DataSet);
      finally
         AdoFeriasAquisicao.Delete;
      end;

      //oFiltro.ListRecord.Add(pointer(Recno));
    end;
     // fazer os lancamentos definitivos??

     // oFiltro.oTable.Edit;






     // dmTRab.tblCLTCAD.GotoBookmark(BMark);
     // dmTRab.tblCLTCAD.FreeBookmark (BMark);
    end;
 end;
end;



procedure TfrmFerias.DBGrid1EditButtonClick(Sender: TObject);
begin

dsFerias.DataSet.Edit;
end;

procedure TfrmFerias.tblFeriasTipoGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
    if trim((Sender As TstringField).Value) = '' then
       text := 'Salário Base'
    else
       text := 'Média Salários';

end;

procedure TfrmFerias.tblFeriasTipoSetText(Sender: TField; const Text: String);
begin
   if text <> 'Média Salários' then
       (Sender As TstringField).Value := ''
   else
       (Sender As TstringField).Value := 'M';
end;


{function valor_FGts(salario:double;tdata:TDateTime):double;
begin
result := CalcFGTS(tdata);
if result <> 0 then  result := ((result/100)*salario);
end;
 }
procedure TfrmFerias.Button1Click(Sender: TObject);
var
tativo, tativo_DetalheCentro, tativo_Detalhe1 : boolean;
ttipo : integer;
fguarde : TdataSetNotifyEvent;
AdoMovfin : TadoDataSet;
str : string;
begin
  adoMovFin := TAdoDAtaSet.create(SELF);

  str := 'SELECT * FROM MOV_FIN WHERE  (ID = 0)';
  adoMovFin := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adoMovFin);
  adoMovFin.BeforePost := frmrescisaonovo.tblMovFinBeforePost;
  adoMovFin.Name := 'MOV_FIN';

 // ShowMessage('Falta Implementar');
 with adoMovFin do
 begin
       begin

          Insert;
          FieldByName('DATA').value :=  dsFerias.DataSet.FieldByName('DATA').value;
          FieldByName('DATA_EMI').value :=  dsFerias.DataSet.FieldByName('DATA').value;
          FieldByName('VALOR').value :=  dsFerias.DataSet.FieldByName('VLRLIQ').value;
          FieldByName('DEBITO').asString := 'PROV # FERIAS ';
          FieldByName('TP_FIN').asBoolean := true;
          FieldByName('FORN').asString := CltCadNome(dsFerias.DataSet.FieldByName('Cod').asstring);
          FieldByName('HIST').asString := 'PG FERIAS';
          FieldByName('DOC_FISC').asString := 'SIST_FERIAS';
          Post;
       end;

 end;
 adoMovFin.Destroy;
end;



{
procedure TfrmFerias.tblFeriasBeforePost(DataSet: TDataSet);
var
diasferias,diasabono :double;
begin
  if DataSet.State in [dsInsert,dsEdit] then
  with DataSet  do
  begin

     FieldbyName('VLR').value :=  FieldbyName('cVlr').Value;
     FieldbyName('TERCVLR').value :=  FieldbyName('cTercVlr').Value;
     FieldbyName('VlrAbono').Value := FieldbyName('cVlrAbono').Value;
     FieldbyName('FGTS').value :=  FieldbyName('cFGTS').Value;
     FieldbyName('SALFAM').value :=  FieldbyName('cSalfam').Value;
     FieldbyName('INSS').Value := FieldbyName('cINSS').Value;
     FieldbyName('IRF').Value := FieldbyName('cIRF').Value;
    // BeforePostGereMax_Id(DataSet);

  end;
end;
}

procedure TfrmFerias.FormClose(Sender: TObject; var Action: TCloseAction);
begin

 if DsFerias.DataSet.State in [dsInsert,dsEdit] then
    DsFerias.DataSet.Post;
Action := CAFREE;
end;



 {
   [FAZENDA]  - nome do setor
   [NOME_TRABALHADOR]
   [C] - numero carteira de trabalho
   [S] - numero de série da c.t.
   [COD] - codigo do trabalhador no sistema
   [AQUIS] - periodo de aquisicao ...à....
   [GOZO] - periodo de gozo ... à.....
   [RETORNO] - data retorno -> 1 dia util pós gozo
   [BASE] - Salario Base R$
   [MEDIA] - Media Salrio R$
   [D] - dias de ferias
   [VR] - Valor Remuneracao
   [AD] - Adicional 1/3
   [SC] - Salario Contribuiçao
   [AB] - dias de abono
   [AP] - Abono Pecuniario R$
   [DEP] - numero de dependentes p/ Salario Familia - numero
   [SF] - Salrio Familia R$
   [TOT] - Valor Bruto
   [ins] - tx aplicada do inss
   [vins] - valor do INSS - deducao R$
   [ded] - total deduçoes
   [LIQ] - Liquido
   [vlr] - Valor liquido a ser pago
   [EXvlr] - Extensão valor R$
   [data] - data do recebimento das ferias
   [local_dataaviso] - Local(fazenda), e data do aviso -> um mes antes do inicio do gozo
   [local_data] - Local(fazenda) e data do pagamento
}



procedure TfrmFerias.Button2Click(Sender: TObject);
var
pFileName,ConfirmConversions,ReadOnly : OleVAriant;
AddToRecentFiles, PasswordDocument,PasswordTemplate,Revert : OleVAriant;
WritePasswordDocument,WritePasswordTemplate,Format:OleVariant;
        SaveChanges: OleVariant;
What,Which,Name_, type_ : OleVariant;
RePlace : OleVariant;
DiretorioAtual,tdoc:string;
i, col,nLinhas :Integer;
velhoCursor : TCursor;
BMark : TBookMark;
tliteral ,tdesc: string;
modelo2por1 : boolean;
tdepend : integer;
totbruto : double;
tdescfaz,tdescnome,DiretorioNovo : string;
adocltcad : TAdoDataSet;
begin

    WordApplication1 := TWordApplication.Create(self);

    velhoCursor := Screen.Cursor;
    Screen.Cursor := crHourGlass;

    DiretorioNovo := PegDiretorio('InfoFile.txt','FERIAS');

    if diretorioNovo = '' then
         diretorioNovo := dmadofinan.UD_MAPCLIENTE;

    DiretorioAtual := ExtractFilePAth(ParamStr(0));
    tdoc := DiretorioNovo+'Aviso e Recibo de Ferias '+ formatDateTime('mmmm_yyyy',DataMes)+'.DOC';
    if FileExists(tdoc) = true then  DeleteFile(tdoc);


    try
      CopiaArquivos(DiretorioAtual +'PADRAOFERIAS.DOC',tdoc);
    except
       Screen.cursor := VelhoCursor;
       ShowMessage('Feche o Documento no Word Primeiro');
       exit;
    end;

    begin

       with WordApplication1 do
       begin
         connect;
         try


          //visible := false;
          pFileName := tdoc;
          ConfirmConversions := false;
          ReadOnly:=false;
          AddToRecentFiles:=False;
          PasswordDocument:='';
          PasswordTemplate:='';
          Revert:=False;
          WritePasswordDocument:='';
          WritePasswordTemplate:='';
          Format:= wdOpenFormatAuto;

          Documents.OpenOld(pFileName,
             ConfirmConversions,ReadOnly, AddToRecentFiles,
             PasswordDocument, PasswordTemplate,
             Revert,WritePasswordDocument,
             WritePasswordTemplate, Format);

          Selection.WholeStory;
          Selection.Cut;
          What := wdGoToPage;
          Which:=wdGoToNext;
          Name_ :='1';
          Selection.GoTo_(what,which,emptyparam,Name_);
          nLinhas := 0;
//          Selection.Paste;
          col := 1;
          //if modelo2por1 = true then col := 2;
          for i := 1 to (oFiltro.oTable.RecordCount )  do
          begin
            Selection.Paste;
           // Selection.TypeParagraph;
            Type_:=wdPageBreak;
            Selection.InsertBreak(type_);
           // Inc(nLinhas);
          end;
          //Type_:=wdPageBreak;
         // Selection.InsertBreak(type_);

       What := wdGoToPage;
       Which:=wdGoToNext;
       Name_ :='1';
       Selection.GoTo_(what,which,emptyparam,Name_);

       oFiltro.oTable.first;

       while not (oFiltro.oTable.eof) do
       begin
          Replace :=wdReplaceOne;

          Selection.Find.ClearFormatting;
          Selection.Find.Replacement.ClearFormatting;

          tdescfaz :='FAZENDA '+ SetorDesc(SetorAtual(oFiltro.oTable.FieldByName('cCEntro').AsString));


          With Selection.Find do
          begin
             Text := '[FAZENDA]';
             Replacement.Text := tdescfaz;
             Forward := true;
             Wrap := wdFindContinue; //Continue;
             Format := False;
             MatchCase := False;
             MatchWholeWord := False;
             MatchWildcards := False;
             MatchSoundsLike := False;
             MatchAllWordForms := False;


              ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);
         end;

          tdescnome := CLTCADNome(oFiltro.oTable.FieldByName('Cod').asString);
          With Selection.Find do
          begin
             Text := '[NOME_TRABALHADOR]';
             Replacement.Text := tdescnome;//CLTCADNome(oFiltro.oTable.FieldByName('Cod').asString); //oFiltro.oTable.FieldbyName('COD').asString;
             Forward := True;
             Wrap := wdFindContinue; //Continue;
             Format := False;
             MatchCase := False;
             MatchWholeWord := False;
             MatchWildcards := False;
             MatchSoundsLike := False;
             MatchAllWordForms := False;
             ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
         tdesc := oFiltro.oTable.FieldByName('CARTTRAB').asString;

          With Selection.Find do
          begin
             Text := '[C]';
             Replacement.Text := tdesc;//
             Forward := True;
             Wrap := wdFindContinue; //Continue;
             Format := False;
             MatchCase := False;
             MatchWholeWord := False;
             MatchWildcards := False;
             MatchSoundsLike := False;
             MatchAllWordForms := False;
             ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
          tdesc := oFiltro.oTable.FieldByName('SERIE').asString;

          With Selection.Find do
          begin
             Text := '[S]';
             Replacement.Text := tdesc;//
             Forward := True;
             Wrap := wdFindContinue; //Continue;
             Format := False;
             MatchCase := False;
             MatchWholeWord := False;
             MatchWildcards := False;
             MatchSoundsLike := False;
             MatchAllWordForms := False;
             ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
          tdesc := oFiltro.oTable.FieldByName('NUMERO').asString;

          With Selection.Find do
          begin
             Text := '[COD]';
             Replacement.Text := tdesc;//
             Forward := True;
             Wrap := wdFindContinue; //Continue;
             Format := False;
             MatchCase := False;
             MatchWholeWord := False;
             MatchWildcards := False;
             MatchSoundsLike := False;
             MatchAllWordForms := False;
             ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;



          //tfaz :=

          With Selection.Find do
          begin
               Text := '[AQUIS]';
               Replacement.Text := FormatDateTime('dd/mm/yyyy',
                     oFiltro.oTable.FieldbyName('AQUIS_INI').asDatetime) + ' à '+
                       FormatDateTime('dd/mm/yyyy',oFiltro.oTable.FieldbyName('AQUIS_FIM').asDatetime);
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
          With Selection.Find do
          begin
               Text := '[GOZO]';
               Replacement.Text :=FormatDateTime('dd/mm/yyyy',
                     oFiltro.oTable.FieldbyName('GOZO_INI').asDatetime) + ' à '+
                       FormatDateTime('dd/mm/yyyy',oFiltro.oTable.FieldbyName('GOZO_FIM').asDatetime);

               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
          With Selection.Find do
          begin
               Text := '[RETORNO]';
               Replacement.Text := FormatDateTime('dd/mm/yyyy',(DataretornoFerias(oFiltro.oTable.FieldbyName('GOZO_FIM').asdatetime + 1)));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
          With Selection.Find do
          begin
               Text := '[FI]';
               Replacement.Text := trim(inttostr(oFiltro.oTable.FieldbyName('FALTAS').asInteger));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;

          With Selection.Find do
          begin
               Text := '[BASE]';
               Replacement.Text :='R$'+ trim(checkfloattostr(oFiltro.oTable.FieldbyName('SALBASE').asFloat));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
          With Selection.Find do
          begin
               Text := '[MEDIA]';
               Replacement.Text := 'R$'+trim(checkfloattostr(oFiltro.oTable.FieldbyName('MEDIA').asFloat));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
          tdesc:= Convertastrzero(trim(inttostr(trunc(INT(( (oFiltro.oTable.FieldbyName('GOZO_FIM').asDateTime -
                              oFiltro.oTable.FieldbyName('GOZO_INI').asDateTime)+1))))),2);
//          tdesc := DireitoFerias_Faltas(Dataset.FieldByName('FALTAS').asInteger)
          With Selection.Find do
          begin
               Text := '[D]'; // dias de ferias
               Replacement.Text := tdesc;
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;

          With Selection.Find do
          begin
               Text := '[VR]'; //valor remuneracao
               Replacement.Text := trim(checkfloattostr(oFiltro.oTable.FieldbyName('VLR').asFloat));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;

          With Selection.Find do
          begin
               Text := '[AD]'; //adicional
               Replacement.Text := trim(checkfloattostr(oFiltro.oTable.FieldbyName('TERCVLR').asFloat));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;

          With Selection.Find do
          begin
               Text := '[SC]'; //salario contr
               Replacement.Text := trim(checkfloattostr(oFiltro.oTable.FieldbyName('SalCont').asFloat));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;


          tdesc:= Convertastrzero(trim(inttostr(trunc(INT( oFiltro.oTable.FieldbyName('DIASABONO').asFloat)))),2);

          With Selection.Find do
          begin
               Text := '[AB]'; // dias de Abono
               Replacement.Text := tdesc;
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
          With Selection.Find do
          begin
               Text := '[AP]'; // abono Pecunia
               Replacement.Text := trim(checkfloattostr(oFiltro.oTable.FieldbyName('VLRABONO').asFloat));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;

         tdepend := oAtualfolha.Pesquise_Dep(oFiltro.oTable.FieldbyName('COD').asString,oFiltro.oTable.Fieldbyname('GOZO_FIM').asDateTime);  // pg_110b.prg
         tdesc:= Convertastrzero(inttostr(tdepend),2);

          With Selection.Find do
          begin
               Text := '[DEP]'; // numero de dependentes p/ Salario Familia - numero
               Replacement.Text := tdesc;
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
          With Selection.Find do
          begin
               Text := '[SF]';
               Replacement.Text := trim(checkfloattostr(oFiltro.oTable.FieldbyName('SALFAM').asFloat));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
          totbruto := (oFiltro.oTable.FieldbyName('VLR').asFloat+
          oFiltro.oTable.FieldbyName('TERCVLR').asFloat+
          oFiltro.oTable.FieldbyName('VLRABONO').asFloat+
          oFiltro.oTable.FieldbyName('SALFAM').asFloat);
           With Selection.Find do
          begin
               Text := '[TOT]';// - Valor Bruto;
               Replacement.Text := trim(checkfloattostr(totbruto));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;


          With Selection.Find do
          begin
               Text := '[ins]';
               Replacement.Text := trim(checkfloattostr(oAtualfolha.TaxaInss(oFiltro.oTable.FieldbyName('GOZO_FIM').asDateTime,
                     oFiltro.oTable.FieldbyName('SalCont').asFloat)));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
          // [vins]
          With Selection.Find do
          begin
               Text := '[vins]';
               Replacement.Text := trim(checkfloattostr(oFiltro.oTable.FieldbyName('INSS').asFloat));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
          With Selection.Find do
          begin
               Text := '[irfonte]';
               Replacement.Text := trim(checkfloattostr(oFiltro.oTable.FieldbyName('IRF').asFloat));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;


          With Selection.Find do
          begin
               Text := '[ded]';
               Replacement.Text := trim(checkfloattostr(oFiltro.oTable.FieldbyName('INSS').asfloat+oFiltro.oTable.FieldbyName('IRF').asfloat));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
         With Selection.Find do
          begin
               Text := '[LIQ]';
               Replacement.Text := trim(checkfloattostr(oFiltro.oTable.FieldbyName('VLRLIQ').asfloat));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
          With Selection.Find do
          begin
               Text := '[vlr]';
               Replacement.Text := 'R$ '+trim(checkfloattostr(oFiltro.oTable.FieldbyName('VLRLIQ').asFloat));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;

          With Selection.Find do
          begin
               Text := '[EXvlr]';
               Replacement.Text := TireHifen(ValorLiteral(trim(checkfloattostr(oFiltro.oTable.FieldbyName('VLRLIQ').asFloat))));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;

//    [data] - data do recebimento das ferias
  // [local_dataaviso] - Local(fazenda), e data do aviso -> um mes antes do inicio do gozo
   //[local_data] - Local(fazenda) e data do pagamento
          With Selection.Find do
          begin
               Text := '[DATA]';
               Replacement.Text := dataExtendida(oFiltro.oTable.FieldbyName('DATA').asdatetime);
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;


          tdesc := tdescfaz + ','+ dataExtendida((oFiltro.oTable.FieldbyName('GOZO_INI').asdatetime-30));
          With Selection.Find do
          begin
               Text := '[local_dataaviso]';
               Replacement.Text := tdesc;
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;

                With Selection.Find do
          begin
             Text := '[NOME_TRABALHADOR]';
             Replacement.Text := tdescnome;//CLTCADNome(oFiltro.oTable.FieldByName('Cod').asString); //oFiltro.oTable.FieldbyName('COD').asString;
             Forward := True;
             Wrap := wdFindContinue; //Continue;
             Format := False;
             MatchCase := False;
             MatchWholeWord := False;
             MatchWildcards := False;
             MatchSoundsLike := False;
             MatchAllWordForms := False;
             ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
           With Selection.Find do
          begin
               Text := '[vlr]';
               Replacement.Text := 'R$ '+trim(checkfloattostr(oFiltro.oTable.FieldbyName('VLRLIQ').asFloat));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

         end;


          With Selection.Find do
          begin
               Text := '[EXvlr]';
               Replacement.Text := TireHifen(ValorLiteral(trim(checkfloattostr(oFiltro.oTable.FieldbyName('vlrliq').asFloat))));
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;



          tdesc := tdescfaz + ','+ dataExtendida(oFiltro.oTable.FieldbyName('DATA').asdatetime);
          With Selection.Find do
          begin
               Text := '[local_data]';
               Replacement.Text := tdesc;
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;


          oFiltro.oTable.Next
         end;

         oFiltro.oTable.First;
         // PrintOut;
         SaveChanges := true;
         ActiveDocument.Close(SaveChanges,EmptyPAram,EmptyPAram);

         Quit;
       // sbtnWord.Enabled := true;
         finally;
           Disconnect;
           Screen.cursor := VelhoCursor;

         end;
       end;
    end;


end;




procedure TfrmFerias.ValideGozo_Fim(Sender: TField);
var
diasferias : double;
begin
  with Sender as TDateField do
  begin
     if (DataSet.State in [dsInsert,dsEdit])  then
     begin
        diasferias := (Value - Dataset.FieldByName('GOZO_INI').AsDateTime) + 1;
        if diasferias > (DireitoFerias_Faltas(Dataset.FieldByName('FALTAS').asInteger) - Dataset.FieldByName('DIASABONO').asfloat) then
           raise EInvalidOp.CreateFmt('Gozo Maior que Direito',[]);

     end;
  end;

end;


procedure TfrmFerias.ValideAbono(Sender: TField);
var
diasabono,diasferias : double;
begin
  with Sender as TBCDField do
  begin
     if (DataSet.State in [dsInsert,dsEdit])  then
     begin
        diasabono := trunc(DireitoFerias_Faltas(Dataset.FieldByName('FALTAS').asInteger)/3);
        if (Value > diasabono) then
           raise EInvalidOp.CreateFmt('Maior Abono é '+checkfloattostr(diasabono),[])
        else
        begin
           diasferias := (Dataset.FieldByName('GOZO_FIM').AsDateTime - Dataset.FieldByName('GOZO_INI').AsDateTime) + 1;
           if diasferias > (Dataset.FieldByName('DIASFE').asfloat - value) then
              raise EInvalidOp.CreateFmt('Acerte Gozo Antes',[]);
        end;

     end;
  end;
end;

end.


