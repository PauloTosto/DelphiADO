unit FrmNovoModelo;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, DBCtrls, Grids, DBGrids, ExtCtrls, Db,//,NTable1,  DbTables,
  Buttons,  uFuncoes,//Funcoes,
    ntableAdo,  // DBFuncoes,
  ADODB,  funcoes_server,DBXJSON,funcoes_uti,funcoes_conversao;


type
  TfrmModelo = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    DBGrid1: TDBGrid;
    Panel3: TPanel;
    ds1Modelo: TDataSource;
    ds2Modelo: TDataSource;
    SpeedButton2: TSpeedButton;
    SpeedButton1: TSpeedButton;
    ListBox1: TListBox;
    sbAdicionaServ: TSpeedButton;
    sbRemoveServ: TSpeedButton;
    Label1: TLabel;
    btnConfirme: TButton;
    btnCancele: TButton;
    MODELO2: TADODataSet;
    MODELO2num: TStringField;
    MODELO2prod: TStringField;
    MODELO2tipo: TStringField;
    MODELO2cod: TStringField;
    MODELO2seq: TStringField;
    MODELO2desc: TStringField;
    MODELO2cult: TStringField;
    adoservico: TADODataSet;
    MODELO2FSERVICE: TStringField;
    MODELO2FUNID: TStringField;
    procedure FormActivate(Sender: TObject);
    procedure SpeedButton2Click(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure tbl1ModeloBeforePost(DataSet: TDataSet);
    procedure tbl1ModeloNewRecord(DataSet: TDataSet);
    procedure DBGrid1Exit(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure sbRemoveServClick(Sender: TObject);
    procedure sbAdicionaServClick(Sender: TObject);
    procedure ListBox1Enter(Sender: TObject);
    procedure ListBox1Exit(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
   // procedure CampoServicoChange(Sender: TField);
  private
    FCultura,FProd : TField; //FUnid,FNUM,FSEQ,FCOD,
    FField : Array[0..6] of TField;
    { Private declarations }
   adoModelo: TAdoDataSet;
   adoCultura,adoCatProd: TAdoDataSet;
   procedure MudeFiltro1;
   procedure Filtro2Mude(DataSet:TDataSet);
     procedure tblModeloTIPOGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
  procedure tblModeloTIPOSetText(Sender: TField; const Text: String);

  public
    // para restriçoes vindas do chamador
    ListaExcluir : TList;
    oFiltro : TAdoFiltroEspecial;
    oFiltro2 : TAdoFiltroEspecial;
    MeuPrimeiro : LongInt;


    { Public declarations }
  end;

  TObjBmark = class(TObject)
    bmark : TBytes;
  end;

 function CreateField(FForm:TComponent;FDataset:TDataset; const FieldName :
                     string ) : TField;
 function CreateCalcField(FForm:TComponent;FDataset:TDataset;  const FieldName: string;
                                          FieldClass: TFieldClass;
                                          Size : Word ) : TField;
 function GenerateNewFieldName( AOwner : TComponent;
                                      const DatasetName : string;
                                      const FieldName : string ) : string;

var
  frmModelo: TfrmModelo;

implementation
Uses u_dmadofinan, FServModal;//dmtrabalho;
{$R *.DFM}

procedure TfrmModelo.FormActivate(Sender: TObject);

begin
inherited;
  sbAdicionaServ.Enabled := false;
  sbRemoveServ.Enabled   := false;
{  with dmTrab.tblServico do
  begin
    if active = false then
       active := true;
    indexName := 'ISERV1';
  end;}
  with oFiltro  do
  begin
     oTable := adomodelo;
//     .Name := 'tbl1Modelo';
//     oTable.Rclone(dmTrab.tblModelo);

  //   oTable.Active := true;
  //   oTable.IndexDefs.Update;
  //   oTable.IndexName := 'IMOD5';

     oTable.Active := false;

     FProd := CreateField(self,oTable,'PROD') as TStringField;
     FProd := CreateField(self,oTable,'CULT') as TStringField;
     FField[0] := CreateField(self,oTable,'DESCRI') as TStringField;
     FField[1] := CreateField(self,oTable,'NUM') as TStringField;
     FField[2] := CreateField(self,oTable,'SEQ') as TStringField;
     FField[3] := CreateField(self,oTable,'TIPO') as TStringField;

     FCultura := CreateCalcField(self,oTable,'Cultura',TStringField,25);
     FCultura.Calculated := False;
     FCultura.FieldKind := fkLookUp;
     FCultura.Size := 100;
     FCultura.KeyFields := 'PROD';
     FCultura.LookupDataSet := adoCultura;
     FCultura.LookupKeyFields    := 'COD';
     FCultura.LookupResultField  := 'DESCRI';

     FCultura := CreateCalcField(self,oTable,'Produto',TStringField,25);
     FCultura.Calculated := False;
     FCultura.FieldKind := fkLookUp;
     FCultura.Size := 100;
     FCultura.KeyFields := 'CULT';
     FCultura.LookupDataSet := adoCatProd;
     FCultura.LookupKeyFields    := 'COD';
     FCultura.LookupResultField  := 'DESCRI';




//     oTable.Active := true;

//     oTable.CursorPosChanged;
     oTable.BeforePost  := tbl1ModeloBeforePost;
     oTable.OnNewRecord := tbl1ModeloNewRecord;
   //  ListRecord.Clear;
  end;
  ds1Modelo.Dataset := oFiltro.oTable;

 // oFiltro2.oTable := TTable1.Create(oFiltro2);

  with oFiltro2  do
  begin
     oTable := MODELO2;     //.Name := 'tb2Modelo';
    // oTable.Rclone(DmTrab.tblModelo);
     {oTable.MasterSource := ds1Modelo;
     oTable.Active := true;
     oTable.IndexDefs.Update;
     oTable.onMestre := Filtro2Mude;

     ListRecord.Clear;}
    // oTable.IndexName := 'IMOD1';
  //   oTable.active := false;
    // FNUm := CreateField(self,oTable,'NUM') as TStringField;
    // FSEQ := CreateField(self,oTable,'SEQ') as TStringField;
    // FCOD := CreateField(self,oTable,'COD') as TStringField;
   {  FServico := CreateCalcField(self,oTable,'FServico',TStringField,30);
     FServico.Calculated := False;
     FServico.FieldKind := fkLookUp;
     FServico.Size := 30;
     FServico.KeyFields := 'MODELO2COD';
     FServico.LookupDataSet := adoservico;//TTable(dmTrab.dsServico.DataSet);
     FServico.LookupKeyFields    := 'COD';
     FServico.LoSC';
     FServico.ReadOnly := true;
     FUnid := CreateCalcField(self,oTable,'FUnid',TStringField,10);
     FUnid.Calculated := False;
     FUnid.FieldKind := fkLookUp;
     FUnid.Size := 30;
     FUnid.KeyFields := 'MODELO2COD';
     FUnid.LookupDataSet := adoservico;//TTable(dmTrab.dsServico.DataSet);
     FUnid.LookupKeyFields    := 'COD';
     FUnid.LookupResultField  := 'UNID';}
     ds2Modelo.DataSet := oTable;
     //oTable.Active := True;
  end;
  DBGrid1.DataSource := ds1Modelo;

  DBGrid1.Columns.Clear;
  DBGrid1.Columns.Add.Field := ds1Modelo.DataSet.FieldByName('DESCRI');
  DBGrid1.Columns.Add.Field  := ds1Modelo.DataSet.FieldByName('TIPO');
  DBGrid1.Columns.Add.Field  := ds1Modelo.DataSet.FieldByName('Cultura');
  DBGrid1.Columns.Add.Field  := ds1Modelo.DataSet.FieldByName('Produto');
  DBGrid1.Columns.Items[0].Title.Caption := 'Identidade do Modelo';
  DBGrid1.Columns.Items[0].Width := 140;
  DBGrid1.Columns.Items[1].Title.Caption := 'Natureza Econômica';
  DBGrid1.Columns.Items[1].Width := 100;
  DBGrid1.Columns.Items[2].Title.Caption := 'Cultura Associada';
  DBGrid1.Columns.Items[2].Width := 150;
  DBGrid1.Columns.Items[3].Title.Caption := 'Produto Associado';
  DBGrid1.Columns.Items[3].Width := 150;

  DBGrid1.Columns.Items[1].PickList.Add('INVESTIMENTO ');
  DBGrid1.Columns.Items[1].PickList.Add('MANUT.INVEST.');
  DBGrid1.Columns.Items[1].PickList.Add('CUSTEIO      ');
  DBGrid1.Columns.Items[1].PickList.Add('RECEITA      ');
  DBGrid1.Columns.Items[1].PickList.Add('CUST.PARCEIRO');
  DBGrid1.Columns.Items[1].PickList.Add('CUST.OUTORGAN');
//  DBGrid1.Columns.Items[1].PickList.Add('TRANSFERENCIA');
  DBGrid1.Columns.Items[1].PickList.Add('             ');


  MudeFiltro1;
  oFiltro.oTable.FieldByName('TIPO').onsetText :=  tblModeloTIPOSetText;
  oFiltro.oTable.FieldByName('TIPO').onGetText := tblModeloTIPOGetText;



  oFiltro.oTable.AfterScroll := Filtro2Mude;
  oFiltro.oTable.First;
end;

procedure TfrmModelo.FormCreate(Sender: TObject);
begin
//adoServico := TAdoDataSet.Create(self);
adoModelo := TAdoDataSet.Create(self);
MODELO2 := TAdoDataSet.Create(self);
adoCultura :=  TAdoDataSet.Create(self);
adoCatProd := TAdoDataSet.Create(self);

adoServico :=
 DevolveQuery('SELECT * FROM SERVIC ORDER BY COD',dmadofinan.PATH_TRABALHO,'', adoServico);
adoModelo :=
 DevolveQuery('SELECT * FROM MODELO WHERE '+
              ' (ALLTRIM(NUM) <> '''' ) AND (ALLTRIM(SEQ) = '''' ) '+
              ' ORDER BY MODELO.DESCRI',dmadofinan.PATH_TRABALHO,'', adoModelo);

MODELO2 :=
 DevolveQuery('SELECT * FROM MODELO WHERE ID = 0 '+
         ' ORDER BY SEQ',dmadofinan.PATH_TRABALHO,'', MODELO2);

adoCultura :=
  DevolveQuery('SELECT * FROM CULTURA ORDER BY COD',dmadofinan.PATH_TRABALHO,'', adoCultura);
adoCatProd :=
  DevolveQuery('SELECT * FROM  CATPROD ORDER BY COD',dmadofinan.PATH_TRABALHO,'', adoCatProd);



oFiltro := TAdoFiltroEspecial.Create(self);
//oFiltro.oTable := TTable1.Create(oFiltro);
oFiltro2 := TAdoFiltroEspecial.Create(self);
//oFiltro2.oTable := TTable1.Create(oFiltro2);
ListaExcluir := TList.Create;
MeuPrimeiro := 0;
end;

procedure TfrmModelo.FormDestroy(Sender: TObject);
begin
  oFiltro.Destroy;
  oFiltro2.Destroy;
  ListaExcluir.Free;
//  adoServico.Destroy;
  adoModelo.Destroy;
  adoCultura.Destroy;
  adoCatProd.Destroy;

end;






procedure TfrmModelo.MudeFiltro1;
var
ret : boolean;
BMark : TBookMark;
begin
// reseta as posicoes dos filtros detalhes
  with oFiltro do
  begin
    oTable.DisableControls;
   oTable :=
   DevolveQuery('SELECT * FROM MODELO WHERE '+
              ' (ALLTRIM(NUM) <> '''' ) AND (ALLTRIM(SEQ) = '''' ) AND (ALLTRIM(DESCRI) <> '''' ) '+
              ' ORDER BY NUM',dmadofinan.PATH_TRABALHO,'', oTable);

 oTable.EnableControls;
  end;
end;



procedure TfrmModelo.Filtro2Mude(DataSet:TDataSet);
var
tcod,tnum : string;
BMark : TObjBmark;
i : integer;
tliteral : string;
begin
  if not (oFiltro.oTable.State in [dsBrowse]) then exit;
  with ofiltro2 do
  begin
   oTable.DisableControls;
   oTable :=
   DevolveQuery('SELECT * FROM MODELO WHERE '+
              ' (NUM = '''+DataSet.FieldByName('NUM').AsString+''' ) '+
              'AND (ALLTRIM(COD) <> '''' ) '+
              ' ORDER BY SEQ',dmadofinan.PATH_TRABALHO,'', oTable);
   ListBox1.Clear;
   while not (oTable.eof = true) do
   begin
      adoservico.Filter := 'COD = '''+otable.FieldByName('COD').asString+'''';
      adoservico.Filtered := true;
      tliteral := adoservico.FieldByName('DESCRI').asString;
      while ListBox1.Canvas.TextWidth(tliteral) < 180 do  tliteral := tliteral + ' ';
      tliteral := tliteral + trim(adoservico.FieldByName('UNID').asString);
      BMark := TObjBmark.Create;
      BMark.bmark :=oTable.GetBookmark;
      ListBox1.Items.AddObject(tliteral,Bmark);
      oTable.Next;
      adoservico.Filtered := false;
   end;
   ListBox1.Refresh;
   oTable.EnableControls;
 end;
end;




procedure TfrmModelo.SpeedButton2Click(Sender: TObject);
var
i : integer;
tseq, tseq2 : string;
begin
if DbGrid1.DataSource.DataSet.State in [dsEdit,dsInsert] then
 begin
    DbGrid1.DataSource.DataSet.Post;
    exit;
 end;
  //rever junho 2013
  if (ListBox1.ItemIndex > 0) then
  begin

     // troca os numeros da sequencia
     oFiltro2.oTable.GotoBookMark(TObjBMark(ListBox1.Items.Objects[ListBox1.ItemIndex]).bmark);
     tseq :=  oFiltro2.oTable.FieldbyName('SEQ').asString;
     i := (ListBox1.ItemIndex - 1);
     oFiltro2.oTable.GotoBookMark(TObjBMark(ListBox1.Items.Objects[i]).bmark);
     tseq2 :=   oFiltro2.oTable.FieldbyName('SEQ').asString;

     oFiltro2.oTable.Edit;
     oFiltro2.oTable.FieldbyName('SEQ').asString := tseq;
     GraveRegistro(oFiltro2.oTable,dmadoFinan.PATH_TRABALHO,'MODELO');
     oFiltro2.oTable.Post;

     oFiltro2.oTable.GotoBookMark(TObjBMark(ListBox1.Items.Objects[ListBox1.ItemIndex]).bmark);
     oFiltro2.oTable.Edit;
     oFiltro2.oTable.FieldbyName('SEQ').asString := tseq2;
     GraveRegistro(oFiltro2.oTable,dmadoFinan.PATH_TRABALHO,'MODELO');
     oFiltro2.oTable.Post;

     // realiza a troca no listbox
     ListBox1.Items.InsertObject(i,ListBox1.Items.Strings[i+1],ListBox1.Items.Objects[i+1]);
     ListBox1.Items.Delete(i+2);
     ListBox1.ItemIndex := i;
  end;

end;

procedure TfrmModelo.SpeedButton1Click(Sender: TObject);
var
i : integer;
tseq, tseq2 : string;
begin
  // rever junho 2013
  if (ListBox1.ItemIndex < (ListBox1.Items.Count-1)) then
  begin
     oFiltro2.oTable.GotoBookmark(TObjBMark(ListBox1.Items.Objects[ListBox1.ItemIndex]).bmark);
     tseq := oFiltro2.oTable.FieldbyName('SEQ').asString;
     i := (ListBox1.ItemIndex + 1);
     oFiltro2.oTable.GotoBookmark(TObjBMark(ListBox1.Items.Objects[i]).bmark);
     tseq2 := oFiltro2.oTable.FieldbyName('SEQ').asString;
     oFiltro2.oTable.Edit;
     oFiltro2.oTable.FieldbyName('SEQ').asString := tseq;
     GraveRegistro(oFiltro2.oTable,dmadoFinan.PATH_TRABALHO,'MODELO');
     oFiltro2.oTable.Post;
     oFiltro2.oTable.GotoBookmark(TObjBMark(ListBox1.Items.Objects[ListBox1.ItemIndex]).bmark);
     oFiltro2.oTable.Edit;
     oFiltro2.oTable.FieldbyName('SEQ').asString := tseq2;
     GraveRegistro(oFiltro2.oTable,dmadoFinan.PATH_TRABALHO,'MODELO');
     oFiltro2.oTable.Post;

     i := (ListBox1.ItemIndex + 2);

     ListBox1.Items.InsertObject(i,ListBox1.Items.Strings[i-2],ListBox1.Items.Objects[i-2]);
     ListBox1.Items.Delete(i-2);
     ListBox1.ItemIndex := (i-1);

  end;


end;

procedure TfrmModelo.tbl1ModeloBeforePost(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;
  GraveRegistro(DataSet,dmadofinan.PATH_TRABALHO,'MODELO');
end;

procedure TfrmModelo.tbl1ModeloNewRecord(DataSet: TDataSet);
//var
//pesqTable : TAdoDataSet;
//
//begin
var
 adopesq :TAdoDataSet;
 tnum : integer;
begin
  adopesq :=TAdoDataSet.Create(self);
  adopesq := DevolveQuery('select distinct num from modelo where alltrim(num) <> '''' order by num',DmAdoFinan.PATH_TRABALHO,'',
         adopesq);
  tnum := 1;
  with adopesq do
     while not eof do
     begin
       if (tnum = fieldbyName('NUM').asInteger) then
       begin
          next;
          inc(tnum,1);
       end
       else
         break;
     end;
  if tnum <> 0 then
     DataSet.FieldByName('NUM').asString := PtInttoStr(tnum,2);
  adopesq.Destroy;
end;



procedure TfrmModelo.DBGrid1Exit(Sender: TObject);
begin
  if DbGrid1.DataSource.DataSet.State in [dsEdit,dsInsert] then
     DbGrid1.DataSource.DataSet.Post;
end;


procedure TfrmModelo.sbRemoveServClick(Sender: TObject);
begin
if ListBox1.ItemIndex <> -1 then
begin
  oFiltro2.oTable.GotoBookMark(TObjBMark(ListBox1.Items.Objects[ListBox1.ItemIndex]).bmark);
  DeleteRegistro(oFiltro2.oTable,dmadofinan.PATH_TRABALHO,'MODELO');
  oFiltro2.oTable.Delete;
  ListBox1.Items.Delete(ListBox1.ItemIndex);
end;

end;

procedure TfrmModelo.sbAdicionaServClick(Sender: TObject);
var
tliteral, tnum,tseq : string;
bmark : TobjBmark;
begin
 // rever junho 2013
 tnum :=  oFiltro.oTable.FieldbyName('NUM').AsString;
 Application.CreateForm(TfrmServModal,frmServModal);
 if FrmServModal.ShowModal = mrok then
 begin
    tliteral := FrmServModal.oFiltro.oTable.FieldbyName('DESCRI').asString;
    while ListBox1.Canvas.TextWidth(tliteral) < 180 do
       tliteral := tliteral + ' ';
    tliteral := tliteral + FrmServModal.oFiltro.oTable.FieldbyName('UNID').asString;

    with oFiltro2 do
    begin
      tseq := ' 1';
      if ListBox1.Items.Count > 0 then
      begin
         tseq := ptInttoStr((oTable.FieldbyName('SEQ').AsInteger + 1),2);
      end;
      oTable.Append;
      oTable.FieldbyName('NUM').AsString := tnum;
      oTable.FieldbyName('SEQ').AsString := tseq;
      oTable.FieldbyName('COD').AsString := FrmServModal.oFiltro.oTable.FieldbyName('COD').asString;
      GraveRegistro(oFiltro2.oTable,dmadofinan.PATH_TRABALHO,'MODELO');
      oTable.Post;
      bmark := TobjBmark.Create;
      bmark.bmark :=oTable.GetBookmark;
      ListBox1.Items.AddObject(tliteral,bmark);
    end;
  end;
 FrmServModal.destroy;
end;

procedure TfrmModelo.ListBox1Enter(Sender: TObject);
begin
 sbAdicionaServ.Enabled := true;
 sbRemoveServ.Enabled := true;
end;

procedure TfrmModelo.ListBox1Exit(Sender: TObject);
begin
 sbAdicionaServ.Enabled := false;
 sbRemoveServ.Enabled := false;
end;

procedure TfrmModelo.FormClose(Sender: TObject; var Action: TCloseAction);
begin
action := CaFree;
end;





procedure TfrmModelo.tblModeloTIPOGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  if trim((Sender As TstringField).Value) = 'I' then
       text := 'INVESTIMENTO '
    else if trim((Sender As TstringField).Value) = 'M' then
       text := 'MANUT.INVEST.'
    else if trim((Sender As TstringField).Value) = 'C' then
       text := 'CUSTEIO      '
    else if trim((Sender As TstringField).Value) = 'R' then
       text := 'RECEITA      '
    else if trim((Sender As TstringField).Value) = 'T' then
       text := 'TRANSFERENCIA'
    else if trim((Sender As TstringField).Value) = 'P' then
      text :=  'CUST.PARCEIRO'
    else if trim((Sender As TstringField).Value) = 'O' then
      text :=  'CUST.OUTORGAN'

    else if trim((Sender As TstringField).Value) = ' ' then
       text := '             ';
end;

procedure TfrmModelo.tblModeloTIPOSetText(Sender: TField; const Text: String);
begin

     if text = 'INVESTIMENTO ' then
       (Sender As TstringField).Value := 'I'
    else if text = 'MANUT.INVEST.' then
       (Sender As TstringField).Value := 'M'
    else if text = 'CUSTEIO      ' then
       (Sender As TstringField).Value := 'C'
    else if text = 'RECEITA      ' then
       (Sender As TstringField).Value := 'R'
    else if text = 'TRANSFERENCIA' then
       (Sender As TstringField).Value := 'T'
    else if text = 'CUST.PARCEIRO' then
       (Sender As TstringField).Value := 'P'
    else if text = 'CUST.OUTORGAN' then
       (Sender As TstringField).Value := 'O'

    else
       (Sender As TstringField).Value := ' ';

end;





function CreateField(FForm:TComponent;FDataset:TDataset; const FieldName :
                                           string ) : TField;
begin
  { First, try to find an existing field object. FindField is the same   }
  { as FieldByName, but does not raise an exception if the field object  }
  { cannot be found.  }

  Result := FDataset.FindField( FieldName );

  if Result = nil then
  begin
    { If an existing field object cannot be found... }
    { Instruct the FieldDefs object to create a new field object }

    Result := FDataset.FieldDefs.Find( FieldName ).CreateField( FDataset.Owner );

    { The new field object must be given a name so that it may appear in }
    { the Object Inspector. The Delphi default naming convention is used.}

    Result.Name := GenerateNewFieldName(FForm.Owner, FDataset.Name, FieldName);
  end;
end; {= TRzBusinessComponent.CreateField =}

function CreateCalcField(FForm:TComponent;FDataSet:TDataSet; const FieldName: string;
                                               FieldClass: TFieldClass;
                                               Size : Word ) : TField;
begin
  Result := FDataset.FindField( FieldName );

  if Result = nil then
  begin
    if FieldClass = nil then
       ShowMessage('Classe Desconhecida');
 //     DBErrorFmt( 'Classe Campo Desconhecida', [ FieldName ] );

    { Create desired field object using a class reference variable }
    Result := FieldClass.Create( FDataSet.Owner );
    try
      Result.FieldName := FieldName;

      { Size is only necessary for the following types }
      if ( Result is TStringField ) or
         ( Result is TBytesField ) or
         ( Result is TVarBytesField ) then
      begin
        Result.Size := Size;
      end;
      Result.Calculated := True;
      if FDataSet <> nil then
         Result.Dataset := FDataset;

      Result.Name := GenerateNewFieldName(FForm.Owner, FDataset.Name,FieldName);
    except
      Result.Free;       { If an error occurs, be sure to release memory }
      raise;
    end;
  end;
end; {= TRzBusinessComponent.CreateCalcField =}



function GenerateNewFieldName( AOwner : TComponent;
                                      const DatasetName : string;
                                      const FieldName : string ) : string;
var
  I : Integer;
  NewName : string;
  Done : Boolean;

  function ComponentExists( AOwner : TComponent;
                            const CompName : string ) : Boolean;
  var
    I : Integer;
  begin
    Result := False;
    for I := 0 To AOwner.ComponentCount - 1 do
    begin
      if AnsiCompareText( CompName, AOwner.Components[ I ].Name ) = 0 then
      begin
        Result := True;
        Break;
      end;
    end;
  end; {= ComponentExists =}


begin {= GenerateNewFieldName =}
  NewName := DatasetName;
  for I := 1 to Length( FieldName ) do
  begin
    if FieldName[ I ] in [ '0'..'9', '_', 'A'..'Z', 'a'..'z' ] then
      NewName := NewName + FieldName[ I ];
  end;

  if ComponentExists( AOwner, NewName ) then
  begin
    I := 1;
    Done := False;
    repeat
      Inc( I );
      if not ComponentExists( AOwner, NewName + IntToStr( I ) ) then
      begin
        Result := NewName + IntToStr( I );
        Done := True;
      end;
    until Done;
  end
  else
    Result := NewName;
end; {= TRzBusinessComponent.GenerateNewFieldName =}
{procedure AdicionaAlias(NomeAlias,Caminho,Driver:string);
begin
 DBIInit(nil);
 DBIAddAlias(nil,PAnsiChar(NomeAlias),PAnsiChar(driver),PAnsiChar('PATH:'+Caminho),true);
 DBIExit;
end;
 }





end.
