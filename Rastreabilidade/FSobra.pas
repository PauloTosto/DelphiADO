unit FSobra;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.DBActns, System.Actions,
  Vcl.ActnList, Vcl.ImgList, Vcl.ExtCtrls, Vcl.Grids, Vcl.DBGrids, Vcl.ComCtrls,
  Vcl.ToolWin, ntableado, funcoes_edite, dbedit1, Vcl.DBCTRLs,
  Eventos_setget_text, AdoDb, funcoes_server, Data.DB, eventos_finan,
  funcoes_uti,
  json, DBXJSON, metodoexposto, System.UITypes, System.ImageList;
// funcoefuncoes_edicao;

type
  TfrmSobra = class(TForm)
    Panel1: TPanel;
    ImageList1: TImageList;
    ActionList1: TActionList;
    Sair: TDataSetInsert;
    Consulta: TDataSetInsert;
    Imprime: TDataSetInsert;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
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
    dsSobra: TDataSource;
    panelbase: TPanel;
    dtdata1: TDateTimePicker;
    dtdata2: TDateTimePicker;
    dsdados: TDataSource;
    ToolButton11: TToolButton;
    PnEdite: TPanel;
    DBGSobra: TDBGrid;
    Panel2: TPanel;
    DBGSobraCalc: TDBGrid;
    dsSobraCalc: TDataSource;
    sbSobraCalc: TStatusBar;
    procedure FormCreate(Sender: TObject);
    procedure SobraonNewRecord(DataSet: TDataSet);
    procedure SobraBeforePost(DataSet: TDataSet);
    procedure SobraBeforeDelete(DataSet: TDataSet);
    procedure DataSetInsert1Execute(Sender: TObject);
    procedure DataSetInsert1Update(Sender: TObject);
    procedure DataSetEdit1Execute(Sender: TObject);
    procedure DataSetEdit1Update(Sender: TObject);
    procedure ConsultaExecute(Sender: TObject);
    procedure DataSetDelete1Execute(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure DataSetPost1Execute(Sender: TObject);
    procedure DataSetPost1Update(Sender: TObject);
    procedure DataSetCancel1Execute(Sender: TObject);
    procedure DataSetCancel1Update(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
    procedure SairExecute(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure ConsultaUpdate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);

    procedure tblVendasProdSetText(Sender: TField; const Text: String);

    procedure tblFirmaSetText(Sender: TField; const Text: String);

    procedure TipoProdSetText(Sender: TField; const Text: String);

    procedure CertificadoSetText(Sender: TField; const Text: String);

    procedure ComplementoSetText(Sender: TField; const Text: String);



    procedure SobraComplementoGetText(Sender: TField; var Text: String;
     DisplayText: Boolean);

    procedure SobraComplementoSetText(Sender: TField; const Text: String);

    procedure FiltroSobracalc(DataSet : TDAtaSet);


  private
    { Private declarations }
    EditeSobras, editedados: TArmeEdicao;
    adosobra,adosobracalc: TAdoDataSet;
    dbCbProdutos, dbCbFirmas, dbCbTipoProd, dbCbCertificado, dbCbComplemento
      : TDBComboBox;

    procedure Montegrids;
    procedure MonteEdits;
    procedure FiltroSobras;



  public
    { Public declarations }
    ofiltro, oSobraCalc: TADOFiltroEspecial;
  end;

  TobjTipoProd = Class(TObject)
    cod: integer;
  End;

  TObjDOc = class(TObject)
    tDoc, tnum: string;
  end;

function SobraDesc(tcod: integer): string;
function SobraDESC_N(tcod: String): integer;


var
  frmSobra: TfrmSobra;

const
  DATA_Ven = 0;
  Tipo_Ven = 1;
  SAFRA_Ven = 2;
  PROD_Ven = 3;
  FIRMA_Ven = 4;
  CONT_Ven = 5;
  //UNID_Ven = 5;
  QUANT_Ven = 6;
  // VALOR_Ven = 6;
  // Preco_Ven = 7;
  Prod_Tp = 7;
  Certif = 8;
  // Complem = 10;

implementation

uses U_dmadofinan;
{$R *.dfm}

procedure TfrmSobra.FormCreate(Sender: TObject);
var
  otipo: TobjTipoProd;
  objGuarde: TObjDOc;
begin

  dtdata1.Date := PrimeiroDiaMes(Date); // EncodeDate(Ano,Mes,Dia);
  dtdata2.Date := Date;

  ofiltro := TADOFiltroEspecial.Create(self);
  adosobra := TAdoDataSet.Create(self);
  adosobra := DevolveQuery('Select * from SOBRAS_NOVA SOBRAS where data between ' + 'CTOD('
    + QuotedStr(FormatdateTime('mm/dd/yyyy', dtdata1.Date)) + ')' + ' and CTOD('
    + QuotedStr(FormatdateTime('mm/dd/yyyy', dtdata2.Date)) + ')',
    dmadofinan.PATH_TRABALHO, '', adosobra);
  with ofiltro do
  begin
    oTable := adosobra;
    oTable.Name := 'DSOBRAS';

    // dsVendas.DataSet.Active := false;
    dsSobra.DataSet := oTable;
    // oTable.BeforeCancel := TFinancMethodo.tblMovFinBeforeCancel;
    // oTable.AfterCancel := TFinancMethodo.tblMovFinAfterCancel;
    oTable.BeforePost := SobraBeforePost;
    oTable.BeforeDelete := SobraBeforeDelete;
    oTable.OnNewRecord := SobraonNewRecord;
    dbGrid := DBGSobra;
    DBGSobra.DataSource := dsSobra;
  end;



   oSobracalc := TADOFiltroEspecial.Create(self);
  adosobraCalc := TAdoDataSet.Create(self);
  adosobraCalc := DevolveQuery('Select * from SOBRACALC where id = null',
    dmadofinan.PATH_TRABALHO, '', adosobraCalc);
  with oSobraCalc do
  begin
    oTable := adosobraCalc;
    oTable.Name := 'DSOBRACALC';
    dsSobraCalc.DataSet := oTable;
    dbGrid := DBGSobraCalc;
    DBGSobracalc.DataSource := dsSobraCalc;
    sbTotal := sbSobraCalc;
  end;


   {
     adocalc := DevolveQuery('SELECT * FROM SOBRACALC WHERE ' + '(ID_ORG = ' +
    inttostr(id_venda) + ') AND ' + '(ID_CMP = ' + inttostr(id_cmp) + ') ',
    dmadofinan.PATH_ESCRITOR, '', adocalc);

   }


  dbCbProdutos := TDBComboBox.Create(self);
  with dbCbProdutos do
  begin
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
  end;
  dbCbFirmas := TDBComboBox.Create(self);
  with dbCbFirmas do
  begin
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
  end;

  dmadofinan.AtualQuery('CATPROD');
  with dmadofinan.qrCatProd do
  begin
    // if active = false then active := true;
    filtered := false;
    first;
    dbCbProdutos.Items.Clear;
    while not eof do
    begin
      objGuarde := TObjDOc.Create;
      objGuarde.tDoc := FieldByName('COD').asString;
      dbCbProdutos.Items.AddObject(FieldByName('DESCRI').asString, objGuarde);
      next;
    end;
  end;
  dmadofinan.AtualQuery('FIRMA');
  with dmadofinan.QrFirmas do
  begin
    // if active = false then active := true;
    filtered := false;
    first;
    dbCbFirmas.Items.Clear;
    while not eof do
    begin
      objGuarde := TObjDOc.Create;
      objGuarde.tDoc := FieldByName('CONTABIL').asString;
      dbCbFirmas.Items.AddObject(FieldByName('DESCRI').asString, objGuarde);
      next;
    end;
  end;

  dbCbTipoProd := TDBComboBox.Create(self);
  with dbCbTipoProd do
  begin
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
  end;
  dmadofinan.AtualQuery('TIPOPROD');
  with dmadofinan.QrTipoProd do
  begin
    filtered := false;
    sort := 'cod';
    first;
    while not eof do
    begin
      otipo := TobjTipoProd.Create;
      otipo.cod := FieldByName('COD').asInteger;
      // dbCbTipoProd.Items.AddObject(FieldByName('DESCRICAO').asString, otipo);
      if (FieldByName('COD').asInteger = 0) or
        (FieldByName('COD').asInteger = 11) or
        (FieldByName('COD').asInteger = 1) or (FieldByName('COD').asInteger = 21)
      then
      begin
        dbCbTipoProd.Items.AddObject(FieldByName('DESCRICAO').asString, otipo);

      end;
      next;
    end;
    first;
    // active := false;
  end;

  dbCbCertificado := TDBComboBox.Create(self);
  with dbCbCertificado dO
  begin
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
  end;
  otipo := TobjTipoProd.Create;
  otipo.cod := 0;
  dbCbCertificado.Items.AddObject(CertificadoDesc(otipo.cod), otipo);
  otipo := TobjTipoProd.Create;
  otipo.cod := 1;
  dbCbCertificado.Items.AddObject(CertificadoDesc(otipo.cod), otipo);
  otipo := TobjTipoProd.Create;
  otipo.cod := 2;
  dbCbCertificado.Items.AddObject(CertificadoDesc(otipo.cod), otipo);
  otipo := TobjTipoProd.Create;
  otipo.cod := 3;
  dbCbCertificado.Items.AddObject(CertificadoDesc(otipo.cod), otipo);
  otipo := TobjTipoProd.Create;
  otipo.cod := 99;
  dbCbCertificado.Items.AddObject(CertificadoDesc(otipo.cod), otipo);

  dbCbComplemento := TDBComboBox.Create(self);
  with dbCbComplemento do
  begin
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
  end;
  otipo := TobjTipoProd.Create;
  otipo.cod := 99;
  dbCbComplemento.Items.AddObject(SobraDesc(otipo.cod), otipo);
  otipo := TobjTipoProd.Create;
  otipo.cod := 98;
  dbCbComplemento.Items.AddObject(SobraDesc(otipo.cod), otipo);

  Montegrids;

  ofiltro.ConfigureDBGrid;
  osobracalc.ConfigureDBGrid;

  ofiltro.oTable.first;

  EditeSobras := TArmeEdicao.Create(self, DBGSobra);

  MonteEdits;

  with DBGSobra do
  begin
    if Width > DBGSobra.parent.Width then
      Width := DBGSobra.parent.Width - 12;
    Left := ((DBGSobra.parent.Width - Width) div 2) - 1;
  end;

  with DBGSobraCalc do
  begin
//    if Width > DBGSobraCalc.parent.Width then
 //     Width := DBGSobraCalc.parent.Width - 12;
   // Left := ((DBGSobraCalc.parent.Width - Width) div 2) - 1;
   // oSobraCalc.sbTotal.Left := DBGSobraCalc.Left;
  end;



  with EditeSobras do
  begin
    EPanel.parent := PnEdite.parent;
    Top := PnEdite.Top + 5;
    Left := PnEdite.Left + ((PnEdite.Width - EPanel.Width) div 2) - 1;
  end;

  editedados := EditeSobras;

  dsdados := dsSobra;

  ofiltro.oTable.afterScroll := FiltroSobraCalc;
  ofiltro.oTable.First;



end;

procedure TfrmSobra.FormDestroy(Sender: TObject);
begin
  EditeSobras.Free;
  ofiltro.Destroy;
end;

procedure TfrmSobra.FiltroSobracalc(DataSet: TDAtaSet);
var
i,id_sobra : integer;
begin
  id_sobra := DataSet.FieldByName('ID_CMP').AsInteger;
  with oSobraCalc do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;



  oSobraCalc.oTable.DisableControls;

  oSobraCalc.oTable := DevolveQuery('SELECT * FROM SOBRACALC WHERE '
   + '(ID_CMP = ' + inttostr(id_sobra) + ') ',
    dmadofinan.PATH_TRABALHO, '', oSobraCalc.oTable);
  while not oSobraCalc.oTable.Eof do
  begin
      FuncaoSoma(oSobraCalc.Campos, oSobraCalc.oTable, false);
      oSobraCalc.oTable.Next;

  end;
  oSobraCalc.oTable.First;



  oSobraCalc.oTable.EnableControls;
  oSobraCalc.ColocaTotal;
end;

procedure TfrmSobra.FiltroSobras;
begin
  ofiltro.oTable.DisableControls;
  ofiltro.oTable.afterScroll := nil;
  ofiltro.oTable := DevolveQuery('Select * from SOBRAS_NOVA where data between ' +
    'CTOD(' + QuotedStr(FormatdateTime('mm/dd/yyyy', dtdata1.Date)) + ')' +
    ' and CTOD(' + QuotedStr(FormatdateTime('mm/dd/yyyy', dtdata2.Date)) + ')',
    dmadofinan.PATH_TRABALHO, '', ofiltro.oTable);
  ofiltro.oTable.EnableControls;
  ofiltro.oTable.afterScroll := FiltroSobraCalc;
  ofiltro.oTable.First;

end;

procedure TfrmSobra.MonteEdits;
begin

  with dbCbProdutos do
  begin
    Sorted := true;
    DataSource := dsSobra;
    DataField := 'PROD';
    CharCase := System.UITypes.TEditCharCase.ecUpperCase;
    Field.onSetText := tblVendasProdSetText;
  end;

  with dbCbFirmas do
  begin
    Sorted := true;
    DataSource := dsSobra;
    DataField := 'FIRMA';
    CharCase := System.UITypes.TEditCharCase.ecUpperCase;
    Field.onSetText := tblFirmaSetText;
  end;
  with dbCbTipoProd do
  begin
    Sorted := true;
    DataSource := dsSobra;
    DataField := 'PROD_TP';
    CharCase := System.UITypes.TEditCharCase.ecUpperCase;
    Field.onSetText := TipoProdSetText;

  end;
  with dbCbCertificado do
  begin
    Sorted := true;
    DataSource := dsSobra;

    DataField := 'CERTIF';
    CharCase := System.UITypes.TEditCharCase.ecUpperCase;
    Field.onSetText := CertificadoSetText;

  end;

  with dbCbComplemento do
  begin
    Sorted := true;
    DataSource := dsSobra;

    DataField := 'COMPLEM';
    CharCase := System.UITypes.TEditCharCase.ecUpperCase;
    Field.onSetText := ComplementoSetText; //

  end;



  with EditeSobras do
  begin
    Clear;
    Add('');
    Cabecalho[Count - 1, 0] := DBGSobra.Columns[DATA_Ven].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGSobra.Columns[DATA_Ven]);

    Cabecalho[Count - 1, 1] := DBGSobra.Columns[TIPO_Ven].Title.Caption;
    OEdite[Count - 1, 1] := dbCbComplemento;

    Add('');

    Cabecalho[Count - 1, 0] := DBGSobra.Columns[SAFRA_Ven].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGSobra.Columns[SAFRA_Ven]);
    with OEdite[Count - 1, 0] as TDBEdit do
      Width := Width + (3 * 6);

    Cabecalho[Count - 1, 1] := DBGSobra.Columns[PROD_Ven].Title.Caption;
    OEdite[Count - 1, 1] := dbCbProdutos;

    Add('');
    Cabecalho[Count - 1, 0] := DBGSobra.Columns[FIRMA_Ven].Title.Caption;
    OEdite[Count - 1, 0] := dbCbFirmas;

    Cabecalho[Count - 1, 1] := DBGSobra.Columns[QUANT_Ven].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGSobra.Columns[QUANT_Ven]);

    Add('');
    Cabecalho[Count - 1, 0] := DBGSobra.Columns[Prod_Tp].Title.Caption;
    OEdite[Count - 1, 0] := dbCbTipoProd;
    // CrieDBEDit(DBGSobra.Columns[Prod_Tp]);

    Add('');

    Cabecalho[Count - 1, 0] := DBGSobra.Columns[Certif].Title.Caption;
    OEdite[Count - 1, 0] := dbCbCertificado;

  end;
  EditeSobras.ArmeEdicao;

end;

procedure TfrmSobra.Montegrids;
var
  campo: TField;
begin
  with ofiltro do
  begin
    campo := oTable.FindField('PROD');
    if campo <> nil then
    begin
      campo.OnGetText := TGetSet.ProdutoDescGetText;
     // campo.Size := 25;
    end;
    campo := oTable.FindField('FIRMA');
    if campo <> nil then
    begin
      campo.OnGetText := TGetSet.FirmaDescGetText;
      // campo.Size := 25;
    end;

    oTable.FindField('PROD_TP').OnGetText := TGetSet.TpProdGetText;
    // oTable.FindField('PROD_TP').OnSetText := TGetSet.TpProdSetText;

    oTable.FindField('CERTIF').OnGetText := TGetSet.CertificadoGetText;
    // oTable.FindField('CERTIF').OnSetText := TGetSet.CertificadoSetText;

    oTable.FindField('COMPLEM').OnGetText := SobraComplementoGetText;
   //  oTable.FindField('COMPLEM').OnSetText := SobraComplementoSetText;

    Campos.Clear;

    Campos.Add('DATA');
    Campos.Cabecalho[Campos.Count - 1] := 'Data Lanc.';

     Campos.Add('COMPLEM');
     Campos.Cabecalho[Campos.Count - 1] := 'Tipo Lanc.';
     Campos.tamanho[Campos.Count - 1] := 20;



    Campos.Add('SAFRA');
    Campos.Cabecalho[Campos.Count - 1] := 'Safra';

    Campos.Add('PROD');
    Campos.Cabecalho[Campos.Count - 1] := 'Produto';
    Campos.tamanho[Campos.Count - 1] := 25;

    Campos.Add('FIRMA');
    Campos.Cabecalho[Campos.Count - 1] := 'Firma';
    Campos.tamanho[Campos.Count - 1] := 25;

    Campos.Add('CONT');
    Campos.Cabecalho[Campos.Count - 1] := 'Num';

    {Campos.Add('UnidVenda');
    Campos.Cabecalho[Campos.Count - 1] := 'Unid';
    Campos.tamanho[Campos.Count - 1] := 6;}

    Campos.Add('QUANT');
    Campos.Cabecalho[Campos.Count - 1] := 'Quantidade';

    { Campos.Add('VALOR');
      Campos.Cabecalho[Campos.Count - 1] := 'Valor(R$)';
      Campos.Soma[Campos.Count - 1] := true;

      Campos.Add('Preco');
      Campos.Cabecalho[Campos.Count - 1] := 'Preço';
    }
    Campos.Add('PROD_TP');
    Campos.Cabecalho[Campos.Count - 1] := 'Tipo';
    Campos.tamanho[Campos.Count - 1] := 15;

    Campos.Add('CERTIF');
    Campos.Cabecalho[Campos.Count - 1] := 'Certif.';
    Campos.tamanho[Campos.Count - 1] := 20;


  end;

  {
  setor, lote, safra, prod_tp, prod_tplot, certif
  }


   with oSobraCalc do
  begin
    campo := oTable.FindField('PROD');
    if campo <> nil then
    begin
      campo.OnGetText := TGetSet.ProdutoDescGetText;
    end;

    oTable.FindField('PROD_TP').OnGetText := TGetSet.TpProdGetText;

    oTable.FindField('CERTIF').OnGetText := TGetSet.CertificadoGetText;
    // oTable.FindField('CERTIF').OnSetText := TGetSet.CertificadoSetText;

   // oTable.FindField('COMPLEM').OnGetText := SobraComplementoGetText;
   //  oTable.FindField('COMPLEM').OnSetText := SobraComplementoSetText;


   oTable.FindField('PROD_TPLOT').OnGetText := TGetSet.TpProdGetText;

    Campos.Clear;



      Campos.Add('PROD_TPLOT');
     Campos.Cabecalho[Campos.Count - 1] := 'Colhido';
     Campos.tamanho[Campos.Count - 1] := 10;

     Campos.Add('PROD_TP');
     Campos.Cabecalho[Campos.Count - 1] := 'Vendido';
     Campos.tamanho[Campos.Count - 1] := 10;

    Campos.Add('SAFRA');
    Campos.Cabecalho[Campos.Count - 1] := 'Safra';
    Campos.tamanho[Campos.Count - 1] := 4;

    Campos.Add('SETOR');
    Campos.Cabecalho[Campos.Count - 1] := 'Setor';
    Campos.tamanho[Campos.Count - 1] := 3;

    Campos.Add('LOTE');
    Campos.Cabecalho[Campos.Count - 1] := 'Lote';
    Campos.tamanho[Campos.Count - 1] := 3;

    Campos.Add('KG_RAT');
    Campos.Cabecalho[Campos.Count - 1] := 'Kilos Sobra';
    Campos.Soma[Campos.Count - 1] := true;


    Campos.Add('KG_LOTE');
    Campos.Cabecalho[Campos.Count - 1] := 'Kilos Venda';
    Campos.Soma[Campos.Count - 1] := true;


   { Campos.Add('CERTIF');
    Campos.Cabecalho[Campos.Count - 1] := 'Certif.';
    Campos.tamanho[Campos.Count - 1] := 20; }


  end;




end;

procedure TfrmSobra.SairExecute(Sender: TObject);
begin
  Close;
end;

procedure TfrmSobra.SairUpdate(Sender: TObject);
begin
  if dsdados.DataSet <> nil then
  begin
    if (dsdados.DataSet.State in dsEditModes) then
      (Sender as TAction).enabled := false
    else
      (Sender as TAction).enabled := true;
  end
  else
    (Sender as TAction).enabled := true;

end;

procedure TfrmSobra.SobraBeforeDelete(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Exclusão?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    Abort;
  end;
  DeleteRegistro(DataSet, dmadofinan.PATH_ESCRITOR, 'SOBRAS_NOVA');

end;

procedure TfrmSobra.SobraBeforePost(DataSet: TDataSet);
  function UltimoContrato(tsafra, tprod: string): string;
  var
    serverclass: TServerMethods1Client;

    arrayjson: TJsonArray;
    str: string;
    tcod: string;
  begin
    with dmadofinan do
    begin
      //if (not SQLConnection1.Connected) then
       // SQLConnection1.Connected := true;
     // serverclass := TServerMethods1Client.Create(SQLConnection1.DBXConnection);
      str := 'SELECT MAX(CONT) FROM SOBRAS_NOVA WHERE (SAFRA = ''' + tsafra +
        ''') AND (PROD = ''' + tprod + ''')';
      arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_ESCRITOR);
      tcod := '  1';
      if (arrayjson.Size > 0) then
      begin
        tcod := arrayjson.Get(0).Value;
        if (tcod = 'null') then
        begin
           tcod := '';
        end;
        if (tcod <> '')  then
        begin
          tcod := inttostr(StrtoInt(trim(tcod)) + 1);
          tcod := Complete(trim(tcod), 3);
        end
        else
          tcod := '  1';
      end;
      result := tcod;

    end;

  end;
  function UltimoID_CMP: integer;
  var
    serverclass: TServerMethods1Client;

    arrayjson: TJsonArray;
    str: string;
    tid_CMP: integer;
  begin
    with dmadofinan do
    begin
      if (not SQLConnection1.Connected) then
        SQLConnection1.Connected := true;
      serverclass := TServerMethods1Client.Create(SQLConnection1.DBXConnection);
      str := 'SELECT MAX(ID_CMP) FROM SOBRAS_NOVA';
      arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_ESCRITOR);
      tid_CMP := 0;
      if (arrayjson.Size > 0) then
      begin

        try
            tid_CMP :=  strtoint(arrayjson.Get(0).Value) + 1;
        except

        end;


      end;
      result := tid_CMP;

    end;

  end;

var
  str: string;
begin
  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;
  if DataSet.State in [dsInsert, dsEdit] then
  begin
    with DataSet do
    begin
      if (FieldByName('QUANT').asFloat = 0) then
      begin
        ShowMessage('Quantidade Nao Pode Ser Nulo');
        DataSet.Cancel;
        Abort;
      end;

      if (FieldByName('CONT').asString = '') then
        FieldByName('CONT').asString :=
          UltimoContrato(FieldByName('SAFRA').asString,
          FieldByName('PROD').asString);


      if (FieldByName('CONT').asString = '') then
      begin
        ShowMessage('Ordem não Numerada.Cancelado');
        DataSet.Cancel;
        Abort;
      end;
      if DataSet.State in [dsInsert] then
      begin
         FieldByName('ID_CMP').asInteger := UltimoID_CMP();
         if (FieldByName('ID_CMP').asInteger <= 0) then
         begin
           ShowMessage('Não foi possivel Incluir.SOBRAS_NOVA');
           DataSet.Cancel;
            Abort;
         end;
      END;
     // FieldByName('').asString
      GraveRegistro(DataSet, dmadofinan.PATH_ESCRITOR, 'SOBRAS_NOVA');
    end;
  end;

  //
end;

procedure TfrmSobra.SobraonNewRecord(DataSet: TDataSet);
begin
  DataSet.FieldByName('SAFRA').asString := FormatdateTime('yyyy', Date);

  DataSet.FieldByName('DATA').AsDateTime := Date;
  DataSet.FieldByName('COMPLEM').asInteger := 99;

end;

procedure TfrmSobra.ConsultaExecute(Sender: TObject);
begin
  FiltroSobras;
end;

procedure TfrmSobra.ConsultaUpdate(Sender: TObject);
begin
  if (editedados <> nil) and (editedados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
    (Sender as TAction).enabled := true;

end;

procedure TfrmSobra.DataSetCancel1Execute(Sender: TObject);
begin
  dsdados.DataSet.Cancel;
end;

procedure TfrmSobra.DataSetCancel1Update(Sender: TObject);
begin
  if (editedados <> nil) and (dsdados <> nil) and (dsdados.DataSet <> nil) then
    (Sender as TAction).enabled := dsdados.DataSet.Active and
      dsdados.DataSet.CanModify and (dsdados.DataSet.State in dsEditModes)
  else
    (Sender as TAction).enabled := false;

end;

procedure TfrmSobra.DataSetDelete1Execute(Sender: TObject);
begin
  dsdados.DataSet.delete;
end;

procedure TfrmSobra.DataSetDelete1Update(Sender: TObject);
begin
  if (dsdados <> nil) and (dsdados.DataSet <> nil) and (oSobracalc.oTable.RecordCount = 0) then
    (Sender as TAction).enabled :=
      (dsdados.DataSet.Active and dsdados.DataSet.CanModify and
      not(dsdados.DataSet.Bof and dsdados.DataSet.eof))
  else
    (Sender as TAction).enabled := false;

end;

procedure TfrmSobra.DataSetEdit1Execute(Sender: TObject);
begin
  if (editedados <> nil) and (dsdados <> nil) then // pecando por excesso
  begin
    editedados.Edite;
    dsdados.Edit;
  end;

end;

procedure TfrmSobra.DataSetEdit1Update(Sender: TObject);
begin
  if (editedados <> nil) and (dsdados <> nil) and (dsdados.DataSet <> nil) and (oSobracalc.oTable.RecordCount = 0) then
    (Sender as TAction).enabled := dsdados.DataSet.Active and
      dsdados.DataSet.CanModify and not(dsdados.DataSet.State in [dsEdit])
  else
    (Sender as TAction).enabled := false;

end;

procedure TfrmSobra.DataSetInsert1Execute(Sender: TObject);
begin
  if editedados <> nil then
  begin
    editedados.Inserte;
    dsdados.DataSet.Insert;
  end;

end;

procedure TfrmSobra.DataSetInsert1Update(Sender: TObject);
begin
  if (editedados <> nil) and (dsdados <> nil) and (dsdados.DataSet <> nil) then
    (Sender as TAction).enabled := dsdados.DataSet.Active and
      dsdados.DataSet.CanModify
  else
    (Sender as TAction).enabled := false;

end;

procedure TfrmSobra.DataSetPost1Execute(Sender: TObject);
begin

  if dsdados.DataSet.State in [dsInsert, dsEdit] then
    try
      dsdados.DataSet.Post;
    except
      dsdados.DataSet.Cancel;
    end
  else
    dsdados.DataSet.Cancel;

end;

procedure TfrmSobra.DataSetPost1Update(Sender: TObject);
begin
  if (editedados <> nil) and (dsdados <> nil) and (dsdados.DataSet <> nil) then
    (Sender as TAction).enabled := dsdados.DataSet.Active and
      dsdados.DataSet.CanModify and (dsdados.DataSet.State in dsEditModes)
  else
    (Sender as TAction).enabled := false;

end;

procedure TfrmSobra.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := CaFree;
end;

procedure TfrmSobra.CertificadoSetText(Sender: TField; const Text: String);
var
  i: integer;
begin
  i := dbCbCertificado.Items.IndexOf(Text);
  if i <> -1 then
    (Sender as TField).Value :=
      inttostr(TobjTipoProd(dbCbCertificado.Items.Objects[i]).cod)
  else
  begin
    if Text = '' then
      (Sender as TField).Value := '0'
    else
      try
        StrtoInt(Text);
        (Sender as TField).Value := Text;
      except
        (Sender as TField).Value := '0';
      end;

  end;

end;

procedure TfrmSobra.tblFirmaSetText(Sender: TField; const Text: String);
begin
  if dbCbFirmas.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).Value :=
      TObjDOc(dbCbFirmas.Items.Objects[dbCbFirmas.Items.IndexOf(Text)]).tDoc
  else
    (Sender as TStringField).Value := Text;

end;

procedure TfrmSobra.tblVendasProdSetText(Sender: TField; const Text: String);
begin
  if dbCbProdutos.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).Value :=
      TObjDOc(dbCbProdutos.Items.Objects[dbCbProdutos.Items.IndexOf(Text)]).tDoc
  else
    (Sender as TStringField).Value := Text;

end;

procedure TfrmSobra.TipoProdSetText(Sender: TField; const Text: String);
var
  i: integer;
begin
  i := dbCbTipoProd.Items.IndexOf(Text);
  if i <> -1 then
    (Sender as TField).Value :=
      inttostr(TobjTipoProd(dbCbTipoProd.Items.Objects[i]).cod)
  else
  begin
    if Text = '' then
      (Sender as TField).Value := '0'
    else
      try
        StrtoInt(Text);
        (Sender as TField).Value := Text;
      except
        (Sender as TField).Value := '0';
      end;

  end;

end;

procedure TfrmSobra.ComplementoSetText(Sender: TField; const Text: String);
var
  i: integer;
begin
  i := dbCbComplemento.Items.IndexOf(Text);
  if i <> -1 then
    (Sender as TField).Value :=
      inttostr(TobjTipoProd(dbCbComplemento.Items.Objects[i]).cod)
  else
  begin
    if Text = '' then
      (Sender as TField).Value := '0'
    else
      try
        StrtoInt(Text);
        (Sender as TField).Value := Text;
      except
        (Sender as TField).Value := '0';
      end;

  end;

end;




procedure TfrmSobra.SobraComplementoGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);

begin
   (Sender as TField).Alignment := taLeftJustify;
     if ((Sender as TField).isNull) then text := ''
     else
        text := trim(Uppercase(SobraDesc((Sender as TField).asInteger)));
end;

procedure TfrmSobra.SobraComplementoSetText(Sender: TField; const Text: String);

begin
    (Sender as TFIELD).asInteger := SobraDESC_N(text);
end;


function SobraDesc(tcod: integer): string;
var
  Lista:TStrings;
begin

  result := inttostr(tcod);
  tcod := 99 - tcod;
  Lista :=TStringList.Create;
  Lista.Add('AJUSTE EMBARQUE');
  Lista.Add('AJUSTE DEPOSITO');
  if tcod < 0 then exit;
  result := Lista[tcod];
end;

function SobraDESC_N(tcod: String): integer;
  var
  Lista:TStrings;
begin

  Lista :=TStringList.Create;
  Lista.Add('AJUSTE EMBARQUE');
  Lista.Add('AJUSTE DEPOSITO');
  result := Lista.IndexOf(trim(UPPERCASE(tcod)));

  result := 99 - result;
end;





end.
