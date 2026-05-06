unit FTransfEst;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  uFormPad, Menus, ImgList, DBActns, ActnList, Db, ExtCtrls, ComCtrls,
  Grids, DBGrids, StdCtrls, ToolWin, DBCtrls, funcoes_hist, Funcoes_Edite,
  Mask, NumEdit, funcoes_obj, funcoes_prev, StdActns, Clipbrd,
  funcoes_estoque, funcoes_server, funcoes_conversao, System.Actions,
  System.ImageList;

type
  TFrmTransfEst = class(TFrmPadrao1)
    DataSource1: TDataSource;
    ImageList2: TImageList;
    ToolBar1: TToolBar;
    tbIncluir: TToolButton;
    ToolButton2: TToolButton;
    tbAltera: TToolButton;
    ToolButton4: TToolButton;
    tbDeleta: TToolButton;
    tbCancela: TToolButton;
    ToolButton14: TToolButton;
    tbConsulta: TToolButton;
    ToolButton12: TToolButton;
    tbSair: TToolButton;
    GbSaida: TGroupBox;
    DBGSaidaEntrada: TDBGrid;
    Consulta: TDataSetInsert;
    Sair: TDataSetInsert;
    ToolButton1: TToolButton;
    DBCBItemsMat: TDBComboBox;
    DBCBDeposito: TDBComboBox;
    EditCopy1: TEditCopy;
    EditPaste1: TEditPaste;
    ToolButton7: TToolButton;
    ToolButton8: TToolButton;
    ToolButton3: TToolButton;
    DBCBDepositoEnt: TDBComboBox;
    PopupMenu1: TPopupMenu;

    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    // procedure DBGSaidaEntradaEnter(Sender: TObject);
    // procedure DBGEntradaEnter(Sender: TObject);

    procedure DBCbEnterMexido(Sender: TObject);

    procedure ConsultaExecute(Sender: TObject);
    procedure ConsultaUpdate(Sender: TObject);
    procedure SairExecute(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
    procedure EditCopy1Update(Sender: TObject);
    procedure EditCopy1Execute(Sender: TObject);
    procedure EditPaste1Update(Sender: TObject);
    procedure EditPaste1Execute(Sender: TObject);
    procedure DataSetEdit1Execute(Sender: TObject);
    procedure DataSetEdit1Update(Sender: TObject);

    procedure DBCbEnterMateriais(Sender: TObject);
    procedure PopupMenu1Popup(Sender: TObject);

  private

    procedure tblMovEstCodSetText(Sender: TField; const Text: String);
    procedure tblMovEstDepositoSetText(Sender: TField; const Text: String);
    procedure MonteEdits;
    procedure Valide_mat(Sender: TField);
    procedure Valide_Deposito(Sender: TField);
    procedure Valide_Valor(Sender: TField);

    // procedure SetEdit_AtualTotal(Sender: TField; const Text: String);
    // procedure Change_AtualTotal(Sender: TField);

    // procedure COlocaSaldo;



    // procedure ConsultaUpdate(Sender: TObject);



    // procedure SairUpdate(Sender: TObject);

    { Private declarations }
  public
    EditeSaiEnt: TArmeEdicao;
    Recomece: Boolean;
    { Public declarations }
  end;

const
  Data = 0;

  DepositoSai = 1;
  DepositoEnt = 2;
  Material = 3;
  Quant = 4;

var
  FrmTransfEst: TFrmTransfEst;

implementation

uses U_dmadoFinan, FFiltroEstTransf; // ,  DmTrabalho;

{$R *.DFM}

procedure TFrmTransfEst.FormCreate(Sender: TObject);
var
  OBJguarde: TObjDoc;
  i: integer;
  objdeposito: TDepositoSdo;

begin

  Recomece := true;
  EditeSaiEnt := TArmeEdicao.Create(self, DBGSaidaEntrada);


  // Menu := MeuMenu;

  with frmfiltroEstTransf.oSaidaEntrada do
  begin
    DBGrid := DBGSaidaEntrada;
    // sbTotal := sbSaiEnt;

  end;

  with DBCBItemsMat do
  begin
    // Sorted := true;
    DataSource := frmfiltroEstTransf.DsSaidaEntrada;
    DataField := 'COD';
    CharCase := ecuppercase;
    Field.onSetText := tblMovEstCodSetText;
    onEnter := DBCbEnterMexido;
  end;

  dmadofinan.AtualQuery('CADEST');
  with dmadofinan.qrCadMat do
  begin
    filtered := false; // if active = false then active := true;
    dmadofinan.qrCadMat.Sort := 'DESCR';
    First;
    DBCBItemsMat.Items.Clear;

    while not eof do
    begin
      OBJguarde := TObjDoc.Create;
      OBJguarde.tdoc := fieldbyName('COD').asString;
      DBCBItemsMat.Items.AddObject(fieldbyName('DESCR').asString, OBJguarde);
      // dbCbItemsMatEnt.Items.AddObject(fieldbyName('DESCR').asString,OBJguarde);
      next;
    end;
  end;

  with DBCBDeposito do
  begin
    // Sorted := true;
    DataSource := frmfiltroEstTransf.DsSaidaEntrada;
    DataField := 'DEPOSITOSAI';
    CharCase := ecuppercase;
    Field.onSetText := tblMovEstDepositoSetText;
    onEnter := DBCbEnterMexido;
  end;

  with DBCBDepositoEnt do
  begin
    // Sorted := true;
    DataSource := frmfiltroEstTransf.DsSaidaEntrada;
    DataField := 'DEPOSITOENT';
    CharCase := ecuppercase;
    Field.onSetText := tblMovEstDepositoSetText;
    onEnter := DBCbEnterMexido;
  end;

  dmadofinan.AtualQuery('ARMAZEM');
  with dmadofinan.QrDeposito do
  begin
    First;
    DBCBDeposito.Items.Clear;
    while not eof do
    begin
      OBJguarde := TObjDoc.Create;
      OBJguarde.tdoc := fieldbyName('COD').asString;
      DBCBDeposito.Items.AddObject(fieldbyName('COD').asString, OBJguarde);
      DBCBDepositoEnt.Items.AddObject(fieldbyName('COD').asString, OBJguarde);
      next;
    end;
  end;

end;

procedure TFrmTransfEst.FormDestroy(Sender: TObject);
begin
  EditeSaiEnt.Free;
  inherited;

end;

procedure TFrmTransfEst.MonteEdits;
begin
  DBCBDeposito.Field.onValidate := Valide_Deposito;
  DBCBItemsMat.Field.onValidate := Valide_mat;

  DBCBDepositoEnt.Field.onValidate := Valide_Deposito;
  // dbCBItemsMatEnt.Field.onValidate := Valide_Mat;

  with EditeSaiEnt do
  begin
    Clear;
    Add('');
    Cabecalho[Count - 1, 0] := DBGSaidaEntrada.Columns[Data].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGSaidaEntrada.Columns[Data]);

    Add('');
    Cabecalho[Count - 1, 0] := DBGSaidaEntrada.Columns[DepositoSai]
      .Title.caption;
    OEdite[Count - 1, 0] := DBCBDeposito;

    Cabecalho[Count - 1, 1] := DBGSaidaEntrada.Columns[DepositoEnt]
      .Title.caption;
    OEdite[Count - 1, 1] := DBCBDepositoEnt;

    Add('');

    Cabecalho[Count - 1, 0] := DBGSaidaEntrada.Columns[Material].Title.caption;
    OEdite[Count - 1, 0] := DBCBItemsMat;

    Cabecalho[Count - 1, 1] := DBGSaidaEntrada.Columns[Quant].Title.caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGSaidaEntrada.Columns[Quant]);
    with OEdite[Count - 1, 1] as TDBEdit do
    begin
      // Field.onSetText := SetEdit_AtualTotal;
      // Field.onChange := Change_AtualTotal;
      Field.onValidate := Valide_Valor;
    end;

    ArmeEdicao;
  end;

  { with EditeEnt do
    begin
    Clear;
    Add('');
    Cabecalho[Count-1,0] := DBGEntrada.Columns[DATA_centro].Title.caption;
    OEdite[Count-1,0] := CrieDBEDit(DBGEntrada.Columns[DATA_Centro]);

    Cabecalho[Count-1,1] := DBGEntrada.Columns[Cod_Centro].Title.caption;
    OEdite[Count-1,1] := dbCb2ItemsMat;

    Cabecalho[Count-1,2] := DBGEntrada.Columns[Deposito_Centro].Title.caption;
    OEdite[Count-1,2] := dbCb2Deposito;

    Add('');
    Cabecalho[Count-1,0] := DBGEntrada.Columns[Quant_Centro].Title.caption;
    OEdite[Count-1,0] := CrieDBEDit(DBGEntrada.Columns[Quant_Centro]);
    with OEdite[Count-1,0] as TDBEdit do
    begin
    Field.onSetText := SetEdit_AtualTotal;
    Field.onChange := Change_AtualTotal;

    end;



    ArmeEdicao;
    end;

  }

end;


procedure TFrmTransfEst.PopupMenu1Popup(Sender: TObject);
var
filtro:string;
tcod :string;
tdep : string;
begin
  inherited;
  if (dbcbItemsMat.ItemIndex < 0) then begin

     tcod := DBGSaidaEntrada.DataSource.DataSet.FieldByName('COD').AsString;
  end
  else
    tcod := TobjDoc(dbcbItemsMat.Items.Objects[dbcbItemsMat.ItemIndex]).tdoc;
  if (DBCBDeposito.ItemIndex < 0) then
  begin
    tdep := DBGSaidaEntrada.DataSource.DataSet.FieldByName('DEPOSITOSAI').AsString;
  end
  else
    tdep := TObjDoc(DBCBDeposito.Items.Objects
    [DBCBDeposito.Items.IndexOf(DBCBDeposito.Text)]).tdoc;


    filtro :=  '(DEPOSITO = '+QuotedStr(tdep)+ ') '
    + ' AND ' + '(COD = ' + QuotedStr(tcod) + ') ';
    FrmFiltroEstTRansf.AdoSaldoDeposito.Filter := filtro;
    try
    FrmFiltroEstTRansf.AdoSaldoDeposito.filtered := true;
     if FrmFiltroEstTRansf.AdoSaldoDeposito.RecordCount > 0  then
      ShowMessage('Quant: '+trim(floattostrf(FrmFiltroEstTRansf.AdoSaldoDeposito.fieldByName('TotQuant').asFloat,ffNumber,12,3))
        +' ' + LowerCase(FrmFiltroEstTRansf.AdoSaldoDeposito.fieldByName('Unid').asString));
    finally
       FrmFiltroEstTRansf.AdoSaldoDeposito.filtered := false;
    end;

end;

// Navegação entre browses

procedure TFrmTransfEst.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  if not(dsDados.DataSet.state in [dsBrowse]) then
    abort;
  inherited;
  Action := CAFree;
end;

procedure TFrmTransfEst.FormActivate(Sender: TObject);

var
  i, ind: integer;

begin

  if Recomece = true then
  begin
    with frmfiltroEstTransf do
    begin
      oSaidaEntrada.DBGrid.DataSource := DsSaidaEntrada;

      DBGSaidaEntrada.DataSource := DsSaidaEntrada;

      dsDados := DsSaidaEntrada;

      oSaidaEntrada.ConfigureDBGrid;

    end;
    // configuração do sbSaldo (modelo em configuredbgrid (ntale1))
    { sbSaldo.Panels.clear;
      sbSaldo.Width := 14;
      for i:=0 to DBGSaidaEntrada.Columns.Count - 1 do
      begin
      if DBGSaidaEntrada.Columns[i].Visible then
      begin
      sbSaldo.Panels.Add;
      sbSaldo.Panels.Items[sbSaldo.Panels.Count-1].Width := DBGSaidaEntrada.Columns[i].Width;
      sbSaldo.Width := sbSaldo.Width + DBGSAidaEntrada.Columns[i].Width;
      ind := frmFiltroEstTransf.oSaidaEntrada.Campos.IndexOf(DBGEntrada.Columns[i].FieldName);
      if ind <> -1 then
      if frmFiltroEstTransf.oEntrada.Campos.Soma[ind] then
      begin
      sbSaldo.Panels.Items[sbSaldo.Panels.Count-1].Bevel  := pbLowered;
      sbSaldo.Panels.Items[sbSaldo.Panels.Count-1].Alignment := taRightJustify;
      end
      else
      sbSaldo.Panels.Items[sbSaldo.Panels.Count-1].Bevel := pbNone;
      end;
      end;
    }
    with DBGSaidaEntrada do
    begin
      if DBGSaidaEntrada.parent.width < width then
      begin
        width := DBGSaidaEntrada.parent.width;
        left := 0;
      end
      else
        left := ((DBGSaidaEntrada.parent.width - width) div 2) - 1;
    end;
    { sbSaldo.Parent := self;
      sbSaldo.Top := GBEntrada.Top + GBEntrada.Height + 2;
      sbSaldo.Left := DBGEntrada.Left+14;
    }

    with frmfiltroEstTransf do
    begin
      oSaidaEntrada.Otable.First;
      oSaidaEntrada.DBGrid.Refresh;
      // oSaidaEntrada.ColocaTotal;
      with oSaidaEntrada.Otable do
      begin
        with fieldbyName('QUANT') as TBCDField do
        begin
          EditFormat := '####,##0.00';
          DisplayFormat := '####,##0.00';
        end;
        with fieldbyName('DATA') as TDateField do
        begin
          EditMask := '99/99/9999;1;'
        end;
      end;

    end;
    // ColocaSaldo;

    MonteEdits;

    with EditeSaiEnt do
    begin
      EPanel.parent := GbSaida.parent;
      Top := GbSaida.Top + 5;
      left := GbSaida.left + ((GbSaida.width - EPanel.width) div 2) - 1;
    end;

    Editedados := EditeSaiEnt;

    Recomece := false;
    frmfiltroEstTransf.oSaidaEntrada.DBGrid.SetFocus;
  end;

end;

procedure TFrmTransfEst.tblMovEstCodSetText(Sender: TField; const Text: String);

var
  DBCBComum: TDBComboBox;
begin
  with Sender as TField do
    // if UPPERCASE(DataSet.Name) = 'ADOMOVESTSAIDA' then
    DBCBComum := DBCBItemsMat;
  // else
  { if UPPERCASE(DataSet.Name) = 'ADOMOVESTENTRADA' then
    DBCBComum := DBCB2ItemsMat
    else
    begin
    inherited;
    exit;
    end; }
  if DBCBComum.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBComum.Items.Objects[DBCBComum.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmTransfEst.tblMovEstDepositoSetText(Sender: TField;
  const Text: String);

var
  DBCBComum: TDBComboBox;
begin
  with Sender as TField do
    if UPPERCASE(FieldName) = 'DEPOSITOSAI' then
      DBCBComum := DBCBDeposito
    else if UPPERCASE(FieldName) = 'DEPOSITOENT' then
      DBCBComum := DBCBDepositoEnt
    else
    begin
      inherited;
      exit;
    end;
  if DBCBComum.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBComum.Items.Objects[DBCBComum.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmTransfEst.Valide_Deposito(Sender: TField);
var
  DBCBComum: TDBComboBox;
begin
  with Sender as TField do
  begin
    if UPPERCASE(FieldName) = 'DEPOSITOSAI' then
      DBCBComum := DBCBDeposito
    else if UPPERCASE(FieldName) = 'DEPOSITOENT' then
      DBCBComum := DBCBDepositoEnt
    else
    begin
      inherited;
      exit;
    end;
    if (Text = '') and (DBCBComum.Text = '') then
      exit;
    if DBCBComum.Items.IndexOf(DBCBComum.Text) = -1 then
      raise ERangeError.CreateFmt('Deposito Invalido', []);

  end;
end;

procedure TFrmTransfEst.Valide_mat(Sender: TField);
var
  DBCBComum: TDBComboBox;
begin
  with Sender as TField do
  begin
    DBCBComum := DBCBItemsMat;
    if (Text = '') and (DBCBComum.Text = '') then
    begin
      raise ERangeError.CreateFmt('Item Mat. Obrigatorio Preencher', []);
    end;
    if DBCBComum.Items.IndexOf(DBCBComum.Text) = -1 then
      raise ERangeError.CreateFmt('Item Mat. Invalido', []);

  end;
end;

procedure TFrmTransfEst.Valide_Valor(Sender: TField);
var
  tcod, tdeposito: string;
  objdepsdo: TDepositoSdo;
  i: integer;
  tvalor: Double;
  filtro: string;
begin
  with Sender as TBCDField do
    tvalor := value;
  if (tvalor = 0) then
    exit;
  with Sender as TField do
  begin
    // if UPPERCASE(FieldName) = 'DEPOSITOSAI' then
    // begin
    // DBCBComum := DBCBItemsMat

    if (DBCBItemsMat.Text = '') then
      raise ERangeError.CreateFmt('Ponha material', []);
    if (DBCBDeposito.Text = '') then
      raise ERangeError.CreateFmt('Ponha Deposito', []);

    tdeposito := TObjDoc(DBCBDeposito.Items.Objects
      [DBCBDeposito.Items.IndexOf(DBCBDeposito.Text)]).tdoc;

    tcod := TObjDoc(DBCBItemsMat.Items.Objects
      [DBCBItemsMat.Items.IndexOf(DBCBItemsMat.Text)]).tdoc;
    with Sender as TBCDField do // TFloatField do
      tvalor := value;

    filtro := '(DEPOSITO = ' + QuotedStr(tdeposito) + ') AND ' + '(COD = ' +
      QuotedStr(tcod) + ') ';
    frmfiltroEstTransf.AdoSaldoDeposito.Filter := filtro;
    try
      frmfiltroEstTransf.AdoSaldoDeposito.filtered := true;
      if frmfiltroEstTransf.AdoSaldoDeposito.RecordCount > 0 then
      begin
        if (tvalor > frmfiltroEstTransf.AdoSaldoDeposito.fieldbyName('TOTQUANT')
          .asFloat) then
          raise ERangeError.CreateFmt('Saldo Insuficiente:' +
            floattostr(ptround(frmfiltroEstTransf.AdoSaldoDeposito.fieldbyName
            ('TOTQUANT').asFloat, 3)), []);
      end
      else
        raise ERangeError.CreateFmt('Não Existe Saldo neste Deposito', []);
    finally
      frmfiltroEstTransf.AdoSaldoDeposito.filtered := false;
    end;

    { i := FrmFiltroEstTransf.ListaDepositoSdo.IndexOf(tdeposito+tcod);
      if (i = -1) then
      raise ERangeError.CreateFmt('Não Existe Saldo neste Deposito',[]);
      with Sender as TBCDField do
      tvalor := value;
      objdepsdo := TDepositosdo(FrmFiltroEstTransf.ListaDepositoSdo.Objects[i]);
      if (objdepsdo.Saldo < tvalor) then
      raise ERangeError.CreateFmt('Saldo Insuficiente:'+floattostr(objdepsdo.Saldo),[]);
    }

    if (Text = '') then
    begin
      raise ERangeError.CreateFmt('Valor ', []);
    end;

  end;
end;

{
  procedure TFrmTransfEst.SetEdit_AtualTotal(Sender: TField; const Text: String);
  var
  tvalor : double;
  begin
  try
  tvalor := checkstrtofloat(text);
  except
  raise ERangeError.CreateFmt('Não é um número válido',[]);
  end;
  with Sender as TBCDField do
  begin
  if UPPERCASE(DataSet.Name) = 'ADOMOVESTSAIDA' then
  IndFuncaoSoma(frmfiltroEstTransf.oSaida.Campos,'QUANT',value,false,false)
  else
  if UPPERCASE(DataSet.Name) = 'ADOMOVESTENTRADA' then
  IndFuncaoSoma(frmfiltroEstTransf.oEntrada.Campos,'QUANT',value,false,true);



  if UPPERCASE(DataSet.Name) = 'ADOMOVESTSAIDA' then
  IndFuncaoSoma(frmfiltroEstTransf.oSaida.Campos,'QUANT',tvalor,true,false)
  else
  if UPPERCASE(DataSet.Name) = 'ADOMOVESTENTRADA' then
  IndFuncaoSoma(frmfiltroEstTransf.oEntrada.Campos,'QUANT',tvalor,true,true);

  value := tvalor;


  end;

  end;

  procedure TFrmTransfEst.Change_AtualTotal(Sender: TField);
  begin

  with Sender as TBCDField do
  begin
  if UPPERCASE(DataSet.Name) = 'ADOMOVESTSAIDA' then
  begin
  with frmfiltroEstTransf.oSaida do
  if (Campos.IndexOf(FieldName) <> -1) and
  Campos.Soma[Campos.IndexOf(FieldName)] then
  ColocaTotal;
  end
  else if UPPERCASE(DataSet.Name) = 'ADOMOVESTENTRADA' then
  begin
  with frmfiltroEstTransf.oEntrada do
  if (Campos.IndexOf(FieldName) <> -1) and
  Campos.Soma[Campos.IndexOf(FieldName)] then
  ColocaTotal;
  end;
  ColocaSaldo;
  //  AtualizeTotal;
  end;
  inherited;

  end;






  procedure TFrmTransfEst.COlocaSaldo;
  var
  i : integer;
  tsdo : double;
  begin
  tsdo := 0;
  with frmfiltroEstTransf.oSaida do
  begin
  if (Campos.IndexOf('QUANT') <> -1) then
  tsdo := Campos.Total[Campos.IndexOf('QUANT')];
  end;
  with frmfiltroEstTransf.oEntrada do
  begin
  if (Campos.IndexOf('QUANT') <> -1) then
  tsdo := tsdo - Campos.Total[Campos.IndexOf('QUANT')];

  for i := 0 to Campos.Count - 1 do
  if Campos.Soma[i] then
  begin
  if (i < sbSaldo.Panels.Count) then
  begin
  sbSaldo.Panels[i].text := trim(floattostrf(tsdo,ffnumber,12,2));
  end;
  end;
  end;
  end;

}

{
  procedure TFrmTransfEst.DBGSaidaEntradaEnter(Sender: TObject);
  begin
  EditeDados := EditeSaiEnt;
  dsDados := frmfiltroEstTransf.DsSaidaEntrada;

  (Sender as TDBGrid).color := clwhite;
  // ColocaSaldo;
  //  frmfiltroEstTransf.oSaida.ColocaTotal;
  //  ColocaSaldo;

  inherited;


  end;


  procedure TFrmTransfEst.DBGEntradaEnter(Sender: TObject);
  begin
  EditeDados := EditeEntSai;
  dsDados := frmfiltroEstTransf.DsEntrada;

  (Sender as TDBGrid).color := clwhite;
  // ColocaSaldo;
  frmfiltroEstTransf.oEntrada.ColocaTotal;
  ColocaSaldo;



  end;
}
procedure TFrmTransfEst.ConsultaExecute(Sender: TObject);
begin

  if not(dsDados.DataSet.state in [dsBrowse]) then
    exit;
  if (Editedados <> nil) and Editedados.Focused then
    Editedados.Close;
  frmfiltroEstTransf.Show;

end;

procedure TFrmTransfEst.ConsultaUpdate(Sender: TObject);
begin

  if (Editedados <> nil) and (Editedados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmTransfEst.SairExecute(Sender: TObject);
begin

  Close;
end;

procedure TFrmTransfEst.SairUpdate(Sender: TObject);
begin
  if dsDados.DataSet <> nil then
  begin
    if (dsDados.DataSet.state in dsEditModes) then
      (Sender as TAction).enabled := false
    else
      (Sender as TAction).enabled := true;
  end
  else
    (Sender as TAction).enabled := true;
end;

procedure TFrmTransfEst.EditCopy1Update(Sender: TObject);
begin
  { if (dsDados <> nil) and (UPPERCASE(dsDados.DataSet.Name) = 'ADOMOVESTSAIDA') then
    begin
    (Sender as TAction).enabled := false;
    end
    else
    begin
    if (dsDados <> nil) and (UPPERCASE(DsDados.DataSet.Name) = 'ADOMOVESTENTRADA') and
    (dbgSaida.SelectedRows.Count > 0) then
    (Sender as TAction).enabled := true;
    end; }
end;

procedure TFrmTransfEst.EditCopy1Execute(Sender: TObject);
var
  MeuClip: TClipBoard;
  i, j: integer;
  linha, coluna: integer;
begin
  { meuClip := ClipBoard;
    meuClip.Open;
    meuClip.Clear;
    Memo1.Clear;
    if (dsDados <> nil) and (UPPERCASE(dsDados.DataSet.Name) = 'ADOMOVESTSAIDA') then
    Begin
    with DBGSAIDA.DataSource.DataSet do
    for i:= 0 to DBGSAIDA.SelectedRows.Count - 1 do
    begin
    GotoBookmark(pointer(DBGsaiDA.SelectedRows.Items[i] ) );
    Memo1.Lines.Add('');
    for j := 0 to DBGsaiDA.Columns.Count - 1 do
    begin
    Memo1.Lines.Strings[i] := Memo1.Lines.Strings[i]+DBGSAIDA.Columns[j].Field.AsString+'|';
    end;
    end;
    end;
    meuclip.SetComponent(Memo1);
    meuclip.Close; }
end;

procedure TFrmTransfEst.EditPaste1Update(Sender: TObject);

var
  MeuClip: TClipBoard;
  i: integer;

begin
  { if (dsDados <> nil) and (UPPERCASE(dsDados.DataSet.Name) = 'ADOMOVESTSAIDA') then
    begin
    (Sender as TAction).enabled := false;
    end
    else
    begin
    if (dsDados <> nil) and (UPPERCASE(dsDados.DataSet.Name) = 'ADOMOVESTENTRADA') then
    begin
    meuClip := ClipBoard;
    if MeuClip.HasFormat(CF_COMPONENT) then
    (Sender as TAction).enabled := true;

    end;
    end;
  }
end;

procedure TFrmTransfEst.EditPaste1Execute(Sender: TObject);
  function RetireString(campo: string): TStringList;
  var
    ind, i: integer;
    subcampo: string;
  begin
    result := TStringList.Create;
    subcampo := '';
    for i := 1 to length(campo) do
    begin
      if campo[i] = '|' then
      begin
        result.Add(subcampo);
        subcampo := '';
      end
      else
        subcampo := subcampo + campo[i];
    end;
  end;

var
  MeuClip: TClipBoard;
  i: integer;
  oMemo: TMemo;
  ocampos: TStringList;
begin
  { meuClip := ClipBoard;
    meuclip.Open;
    oMemo := MeuClip.GetComponent(self,memo1.Parent) as TMemo;
    for i := 0 to oMemo.Lines.Count - 1 do
    begin
    oCampos := RetireString(oMemo.Lines.Strings[i]);
    if (dsDados <> nil) and (UPPERCASE(dsDados.DataSet.Name) = 'ADOMOVESTENTRADA') then
    begin
    FrmFiltroEstTransf.oEntrada.oTable.Append;

    with FrmFiltroEstTransf.oEntrada.oTable do
    begin
    FieldbyName('COD').onvalidate := nil;
    FieldbyName('DEPOSITO').onvalidate := nil;

    FieldbyName('DATA').asstring := oCampos.Strings[0];
    FieldbyName('COD').asstring := oCampos.Strings[1];
    FieldbyName('DEPOSITO').asstring := '99';//oCampos.Strings[2];
    FieldbyName('QUANT').asstring := oCampos.Strings[3];
    post;
    FieldbyName('DEPOSITO').onvalidate := Valide_Deposito;
    FieldbyName('COD').onvalidate := Valide_Mat;
    end;
    end;
    end;
    meuclip.Close;
  }

end;

procedure TFrmTransfEst.DataSetEdit1Execute(Sender: TObject);
begin
  inherited;
  //
end;

procedure TFrmTransfEst.DataSetEdit1Update(Sender: TObject);
begin
  inherited;
  //
end;

procedure TFrmTransfEst.DBCbEnterMateriais(Sender: TObject);
var
  tdep: string;
  OBJguarde: TObjDoc;
begin
  if (DBCBDeposito.Text = '') then
    raise ERangeError.CreateFmt('Ponha Deposito Saida', []);
  tdep := TObjDoc(DBCBDeposito.Items.Objects
    [DBCBDeposito.Items.IndexOf(DBCBDeposito.Text)]).tdoc;

  with Sender as TDBComboBox do
  begin
    with frmfiltroEstTransf.AdoSaldoDeposito do
    begin
      filtered := false;
      Filter := '(DEPOSITO = ' + QuotedStr(tdep) + ') ' +
        ' AND (TOTQUANT <> 0) ';
      filtered := true;
      Sort := 'DESCRICAO';
      First;
      Items.Clear;
      while not eof do
      begin
        OBJguarde := TObjDoc.Create;
        OBJguarde.tdoc := fieldbyName('COD').asString;
        OBJguarde.tprod := '[' +
          trim(floattostrf(fieldbyName('TOTQUANT').asFloat, ffNumber, 12, 3)) +
          ']'; // +'('+fieldbyName('UNID').asString+')';
        Items.AddObject(trim(fieldbyName('DESCRICAO').asString), OBJguarde);
        next;
      end;
      filtered := false;
    end;
  end;

end;

{
  procedure TFrmMovEst.Preencha_DBCBMAteriais;
  var
  objguarde : TObjDoc;

  begin
  //
  with frmfiltroestmov.AdoSaldoDeposito do
  begin
  filtered := false;
  filter := '(DEPOSITO = '+QuotedStr(FrmFiltroEstMov.dsCadEst.DataSet.fieldbyName('DEPOSITO').asString)+ ') ' +
  ' AND (TOTQUANT <> 0) ';
  filtered := true;
  Sort := 'DESCRICAO';
  First;
  DBCBItemsMat.Items.Clear;
  while not eof do
  begin
  objguarde := TObjDoc.Create;
  objguarde.tDoc := fieldbyName('COD').asString;
  objguarde.tprod :=  '['+trim(floattostrf(fieldbyName('TOTQUANT').asFloat,ffNumber,12,3))+']';//+'('+fieldbyName('UNID').asString+')';
  DBCBItemsMat.Items.AddObject(trim(fieldbyName('DESCRICAO').asString) , objguarde);
  next;
  end;
  filtered := false;
  end;

  end;



}

procedure TFrmTransfEst.DBCbEnterMexido(Sender: TObject);
var
  i: integer;
begin

{  with Sender as TDBComboBox do
  begin
    i := ItemIndex;
    ItemIndex := -1;
  end;}
end;

end.
