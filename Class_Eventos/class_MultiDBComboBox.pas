unit class_MultiDBComboBox;

interface

uses Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  mask, DB, DBCtrls, STdCtrls,
  funcoes_server, funcoes_conversao, system.UITypes, funcoes_prev,eventos_SetGet_Text;

type




  TMulti_SetGleQua = class(TComponent)
  private
    FDBCBSetor: TDBComboBox;
    FDBCBGleba: TDBComboBox;
    FDBCBQuadra: TDBComboBox;
    FDataSource: TDataSource;
  public
    constructor Create(AOwner: TWinControl;
       oDataSource:TDataSource;setorfieldname,glebafieldname,quadrafieldname:string);
    destructor Destroy; override;
  published
    property DBCBSetor: TDBComboBox read FDBCBSetor write FDBCBSetor;
    property DBCBGleba: TDBComboBox read FDBCBGleba write FDBCBGleba;
    property DBCBQuadra: TDBComboBox read FDBCBQuadra write FDBCBQuadra;
    property DS: TDataSource read FDataSource write FDataSource;
  private
    procedure SetorSetText(Sender: TField; const Text: String);
    procedure GlebaSetText(Sender: TField; const Text: String);
    procedure QuadraSetText(Sender: TField; const Text: String);
    procedure DBCBSetoresChange(Sender: TObject);
    procedure DBCbEnter(Sender: TObject); // padrao para dado vazio..

    procedure DBCBGlebaEnter(Sender: TObject);
    procedure DBCBGlebaChange(Sender: TObject);

    procedure DBCBQuadraEnter(Sender: TObject);

    procedure Valide_Setor(Sender: TField);
    procedure Valide_Gleba(Sender: TField);
   procedure Valide_Quadra(Sender: TField);
  end;

  { TEventos_MultiSetGleQua = class
    public

    end;
  }

  TMulti_ModeloServico = class(TComponent)
  private
    FDBCBModelo: TDBComboBox;
    FDBCBServico: TDBComboBox;
    FDataSource: TDataSource;
  public
    constructor Create(AOwner: TWinControl;
       oDataSource:TDataSource;modelofieldname,servicofieldname:string);
    destructor Destroy; override;
  published
    property DBCBModelo: TDBComboBox read FDBCBModelo write FDBCBModelo;
    property DBCBServico: TDBComboBox read FDBCBServico write FDBCBServico;
    property DS: TDataSource read FDataSource write FDataSource;
  private
    procedure ModeloSetText(Sender: TField; const Text: String);
    procedure ServicoSetText(Sender: TField; const Text: String);
    procedure DBCBModeloChange(Sender: TObject);
    procedure DBCbEnter(Sender: TObject); // padrao para dado vazio..

    procedure DBCBServicoEnter(Sender: TObject);

    procedure Valide_Modelo(Sender: TField);
    procedure Valide_Servico(Sender: TField);
  end;





  TObjDOc = class(TObject)
    tDoc, tnum: string;
  end;

const
  TAM_SETOR = 2;
  TAM_GLEBA = 4;
  TAM_QUADRA = 3;

implementation

uses u_dmadofinan;
{ TMulti_SetGleQua }

constructor TMulti_SetGleQua.Create(AOwner: TWinControl;
       oDataSource:TDataSource;setorfieldname,glebafieldname,quadrafieldname:string);
var
  objGuarde: TObjDOc;
begin

 inherited Create(AOwner);
  FDBCBSetor := TDBComboBox.Create(AOwner);
  FDBCBGleba := TDBComboBox.Create(AOwner);
  FDBCBQuadra := TDBComboBox.Create(AOwner);

   FDBCBSetor.Parent :=  AOwner;
   FDBCBGleba.Parent := AOwner;
   FDBCBQuadra.Parent := AOwner;
  if (oDataSource = nil)  then  exit;
  FDataSource := oDataSource;

  //FDBCBSetor := TDBComboBox.Create(self);
  //FDBCBGleba := TDBComboBox.Create(self);
  //FDBCBQuadra := TDBComboBox.Create(self);
  with FDBCBSetor do
  begin
    Sorted := true;
    Visible := false;
    Width := 250;
    Height := 21;

    CharCase := system.UITypes.TEditCharCase.ecUpperCase;
  end;
  with FDBCBGleba do
  begin
    Visible := false;
    Width := 250;
    Height := 21;
    Sorted := true;
    CharCase := system.UITypes.TEditCharCase.ecUpperCase;
  end;
  with FDBCBQuadra do
  begin
    Visible := false;
    Width := 250;
    Height := 21;
    Sorted := true;
    CharCase := system.UITypes.TEditCharCase.ecUpperCase;
  end;
  dmadofinan.AtualQuery('SETORES');
  with dmadofinan.Qrsetores do
  begin
    filtered := false;
    First;
    while not eof do
    begin
      objGuarde := TObjDOc.Create;
      objGuarde.tDoc := fieldbyName('COD').asString;
      FDBCBSetor.Items.AddObject(fieldbyName('COD').asString + ' ' +
        fieldbyName('DESCRI').asString, objGuarde);
      next;
    end;
  end;
  // SETOR
  with DBCBSetor do
  begin
    DataSource := FDataSource;
    DataField := setorFieldName;
    Field.onSetText := SetorSetText;
    onChange := DBCBSetoresChange;
    onEnter := DBCbEnter; // Padrao
  end;
  /// GLEBA
  with DBCBGleba do
  begin
    DataSource := FDataSource;
    DataField := glebaFieldName;
    Field.onSetText := GlebaSetText;
    onEnter := DBCBGlebaEnter;
    onChange := DBCBGlebaChange;
  end;


  with DBCBQuadra do
    begin
      DataSource := FDataSource;
      DataField := quadraFieldName;
      Field.onSetText := QuadraSetText;
      onEnter := DBCBQuadraEnter;
    end;

  DBCBSetor.Field.OnValidate := Valide_Setor;
  DBCBGleba.Field.OnValidate := Valide_Gleba;
  DBCBQuadra.Field.OnValidate := Valide_Quadra;

end;

destructor TMulti_SetGleQua.Destroy;
begin
{  if (FDBCBSetor <> nil) then
      FDBCBSetor.Destroy;
  if (FDBCBGleba <> nil) then
      FDBCBGleba.Destroy;
  if (FDBCBQuadra <> nil) then
      FDBCBQuadra.Destroy;}
  inherited;

end;

procedure TMulti_SetGleQua.SetorSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_SETOR)
  else
    TStringField(Sender).value := '';
end;

procedure TMulti_SetGleQua.GlebaSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_GLEBA)
  else
    TStringField(Sender).value := '';
end;

procedure TMulti_SetGleQua.QuadraSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_QUADRA)
  else
    TStringField(Sender).value := '';
end;

procedure TMulti_SetGleQua.DBCBSetoresChange(Sender: TObject);
begin
  FDBCBGleba.clear;
  FDBCBGleba.Text := '';
  FDBCBGleba.Field.asString := '';

  FDBCBQuadra.Items.clear;
  FDBCBQuadra.Text := '';
  FDBCBQuadra.Field.asString := '';
end;

procedure TMulti_SetGleQua.DBCbEnter(Sender: TObject);
begin
  with Sender as TDBComboBox do
  begin
    if (trim(Field.asString) = '') then
    begin
      Text := '';
      ItemIndex := -1;
    end;
  end;
end;

procedure TMulti_SetGleQua.DBCBGlebaEnter(Sender: TObject);
begin
  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  if Verifique_Cod(DBCBSetor, // em funcoes prev...
    copy(DBCBSetor.Text, 1, TAM_SETOR)) = -1 then
    exit;
  PreenchaServer_CbCentro(TCustomComboBox(Sender),
    TObjDOc(DBCBSetor.Items.Objects[DBCBSetor.ItemIndex]).tDoc);
end;

procedure TMulti_SetGleQua.DBCBGlebaChange(Sender: TObject);
begin
  DBCBQuadra.Items.clear;
  DBCBQuadra.Text := '';
end;


procedure TMulti_SetGleQua.DBCBQuadraEnter(Sender: TObject);
begin
  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  if Verifique_Cod(DBCBGleba, copy(DBCBGleba.Text, 1, TAM_GLEBA)) = -1 then
    exit;
  PreenchaServer_CbQuadra(TCustomComboBox(Sender),
    TObjDoc(DBCBGleba.Items.Objects[DBCBGleba.ItemIndex]).tdoc);

end;

procedure TMulti_SetGleQua.Valide_Setor(Sender: TField);
begin
  with Sender as TField do
    begin
      if Text = '' then
        exit;
      if (dbcbsetor.ItemIndex <> -1) and
        (Text = TObjDoc(dbcbsetor.Items.Objects
        [dbcbsetor.ItemIndex]).tdoc) then
        exit;
      if Verifique_Cod(TCustomComboBox(dbcbsetor), Text) = -1
      then
        raise ERangeError.CreateFmt('Setor Invalido', []);
    end;
end;

procedure TMulti_SetGleQua.Valide_Gleba(Sender: TField);
begin
  with Sender as TField do
    begin
      if Text = '' then
        exit;
      if (DBCBGleba.ItemIndex <> -1) and
        (Text = TObjDoc(DBCBGleba.Items.Objects[DBCBGleba.ItemIndex]).tdoc)
      then
        exit;
      if Verifique_Cod(TCustomComboBox(DBCBGleba), Text) = -1 then
        raise ERangeError.CreateFmt('Centro Invalido', []);
    end;
end;

procedure TMulti_SetGleQua.Valide_Quadra(Sender: TField);
begin
  with Sender as TField do
    begin
      if Text = '' then
        exit;
      if (DBCBQuadra.ItemIndex <> -1) and
        (Text = TObjDoc(DBCBQuadra.Items.Objects[DBCBQuadra.ItemIndex]).tdoc)
      then
        exit;
      if Verifique_Cod(TCustomComboBox(DBCBQuadra), Text) = -1 then
        raise ERangeError.CreateFmt('Quadra Invalido', []);
    end;
end;


{ TMulti_ModeloServico }

constructor TMulti_ModeloServico.Create(AOwner: TWinControl;
  oDataSource: TDataSource; modelofieldname, servicofieldname: string);
var
 objGuarde : TObjDOc;
begin
   FDBCBModelo := TDBComboBox.Create(AOwner);
  FDBCBServico := TDBComboBox.Create(AOwner);

   FDBCBModelo.Parent :=  AOwner;
   FDBCBServico.Parent := AOwner;
  if (oDataSource = nil)  then  exit;
  FDataSource := oDataSource;

  with FDBCBModelo do
  begin
    Sorted := true;
    Visible := false;
    Width := 250;
    Height := 21;

    CharCase := system.UITypes.TEditCharCase.ecUpperCase;
  end;
  with FDBCBServico do
  begin
    Visible := false;
    Width := 250;
    Height := 21;
    Sorted := true;
    CharCase := system.UITypes.TEditCharCase.ecUpperCase;
  end;

dmadofinan.AtualQuery('MODELO');
with  Dmadofinan.QrModelo do
begin
 // if active = false then active := true;
   filtered := false;
  First;
  DbCBModelo.Items.Clear;
  while not eof do
  begin
     objGuarde := TObjDoc.Create;
     objGuarde.tdoc := fieldbyName('NUM').asString;
     dbCbModelo.Items.AddObject(fieldbyName('Descricao').asString,OBJguarde);
     next;
   end;
   First;
end;


  // MODELO
  with DBCBModelo do
  begin
    DataSource := FDataSource;
    DataField := ModeloFieldName;
    Field.onSetText := ModeloSetText;
    Field.onGetText := TGetSet.ModeloDescGetText;
    onChange := DBCBModeloChange;
    onEnter := DBCbEnter; // Padrao
  end;
  /// Servico
  with DBCBServico do
  begin
    DataSource := FDataSource;
    DataField := ServicoFieldName;
    Field.onSetText := ServicoSetText;
    onEnter := DBCBServicoEnter;
    Field.onGetText := TGetSet.ServicoDescGetText;
  end;



  DBCBModelo.Field.OnValidate := Valide_Modelo;
  DBCBServico.Field.OnValidate := Valide_Servico;

//
end;

procedure TMulti_ModeloServico.DBCbEnter(Sender: TObject);
begin
//
 with Sender as TDBComboBox do
  begin
    if (trim(Field.asString) = '') then
    begin
      Text := '';
      ItemIndex := -1;
    end;
  end;

end;

procedure TMulti_ModeloServico.DBCBModeloChange(Sender: TObject);
var
  i: integer;
begin
  for i := 0 to DBCbServico.Items.Count - 1 do
    begin
      if DBCbServico.Items.Objects[i] <> nil then
        TObjDoc(DBCbServico.Items.Objects[i]).Free;
    end;
  DBCbServico.Items.clear;
  DBCbServico.Text := '';
  DBCbServico.Field.asString := '';
//
end;

procedure TMulti_ModeloServico.DBCBServicoEnter(Sender: TObject);
var
  OBJguarde: TObjDoc;
  tnum: string;

begin
  with Sender as TDBComboBox do
    begin
      if (Items.Count > 0) and (Items.Objects[0] <> nil) and
       (DBCBModelo.Field.asString = TObjDoc(Items.Objects[0]).tnum)
       then
        exit
      else
        Items.clear;
    end;
  tnum := DBCBModelo.Field.asString;
  // tnum := TobjDoc(frmfiltropgrc.dbCbModelo.Items.Objects[frmfiltropgrc.dbCbModelo.ItemIndex]).tDoc;
  with Sender as TDBComboBox do
    begin
      if (Items.Count > 0) and (Items.Objects[0] <> nil) and
        (tnum = TObjDoc(Items.Objects[0]).tnum) then
        exit
      else
        Items.clear;
    end;

  with Sender as TDBComboBox do
    begin
      dmadofinan.AtualQuery('SERVICOMODELO');
      Dmadofinan.QrServicoModelo.Filter := 'NUM = ''' + tnum + '''';
      Dmadofinan.QrServicoModelo.Filtered := true;
      with Dmadofinan.QrServicoModelo do
        begin
          while not eof do
            begin
              OBJguarde := TObjDoc.Create;
              OBJguarde.tnum := tnum;
              OBJguarde.tdoc := FieldbyName('CodServ').asString;
              Items.AddObject(FieldbyName('DescServ').asString, OBJguarde);
              next;
            end;
        end;
      Dmadofinan.QrServicoModelo.Filtered := False;
    end;
end;

destructor TMulti_ModeloServico.Destroy;
begin

  inherited;
end;

procedure TMulti_ModeloServico.ModeloSetText(Sender: TField;
  const Text: String);
begin
//
  if dbcbmodelo.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(dbcbmodelo.Items.Objects
      [dbcbmodelo.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;
end;

procedure TMulti_ModeloServico.ServicoSetText(Sender: TField;
  const Text: String);
begin
  if DBCbServico.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCbServico.Items.Objects[DBCbServico.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TMulti_ModeloServico.Valide_Modelo(Sender: TField);
begin
  with Sender as TField do
    begin
      if (Text = '') and (dbcbmodelo.Text = '') then
        exit;
      if dbcbmodelo.Items.IndexOf
        (dbcbmodelo.Text) = -1 then
        raise ERangeError.CreateFmt('Modelo Invalido', []);
    end;


end;

procedure TMulti_ModeloServico.Valide_Servico(Sender: TField);
begin
  with Sender as TField do
    begin
      if (Text = '') and (DBCbServico.Text = '') then
        exit;
      if DBCbServico.Items.IndexOf(DBCbServico.Text) = -1 then
        raise ERangeError.CreateFmt('Servico Invalido', []);
    end;

end;

end.
