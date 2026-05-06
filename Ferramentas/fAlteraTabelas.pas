unit fAlteraTabelas;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.ExtCtrls, Vcl.ComCtrls,
  Vcl.StdCtrls, Vcl.DBCtrls, Vcl.Grids, Vcl.DBGrids, funcoes_prev, ADODB,
  funcoes_server,ntableado, Vcl.Buttons, Data.DB;

type
  TfrmAlteraTabela = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    Panel3: TPanel;
    DBGrid1: TDBGrid;
    CBSetores: TComboBox;
    CBCentros: TComboBox;
    CBQuadras: TComboBox;
    CBModelo: TComboBox;
    CBServico: TComboBox;
    CBSetores2: TComboBox;
    CBQuadras2: TComboBox;
    CBCentros2: TComboBox;
    CBModelo2: TComboBox;
    CBServico2: TComboBox;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    SpeedButton1: TSpeedButton;
    dsTabela: TDataSource;
    procedure FormCreate(Sender: TObject);
    procedure CBCentrosEnter(Sender: TObject);
    procedure CBSetoresChange(Sender: TObject);
    procedure CBCentrosChange(Sender: TObject);
    procedure CBQuadrasEnter(Sender: TObject);
    procedure CBServicoEnter(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure CBModeloChange(Sender: TObject);
  private
    { Private declarations }
    adomodeloServ: TadoDataSet;
    adoTabela : TadoDataSet;
    oFiltro : TAdoFiltroEspecial;

  public
    { Public declarations }
  end;

  TObjDoc = class(TObject)
    tDoc: string;
    tunid: string;
    ttp: string;
    ttipo: string;
    tprod: string;
    tnum: string;
  end;

var
  frmAlteraTabela: TfrmAlteraTabela;

implementation

uses U_dmadofinan;

{$R *.dfm}

procedure TfrmAlteraTabela.CBCentrosChange(Sender: TObject);
begin
  CBQuadras.Text := '';
  CBQuadras.Items.Clear;
end;

procedure TfrmAlteraTabela.CBCentrosEnter(Sender: TObject);
var
  tsetor: string;
begin

  with (Sender as TComboBox) do
  begin
    if Items.Count > 0 then
      exit;

    tsetor := CBSetores.Text;
    if (CBSetores.ItemIndex > -1) then
      tsetor := TObjDoc(CBSetores.Items.Objects[CBSetores.ItemIndex]).tDoc;
    Preencha_CbCentro(TCustomComboBox(Sender), tsetor);
  end;

end;

procedure TfrmAlteraTabela.CBModeloChange(Sender: TObject);
begin
  CBServico.Text := '';
  CBServico.Items.Clear;

end;

procedure TfrmAlteraTabela.CBQuadrasEnter(Sender: TObject);
var
  tcentro: string;
begin

  with (Sender as TComboBox) do
  begin
    if Items.Count > 0 then
      exit;

    tcentro := CBCentros.Text;
    if (CBCentros.ItemIndex > -1) then
      tcentro := TObjDoc(CBCentros.Items.Objects[CBSetores.ItemIndex]).tDoc;
    Preencha_CbQuadra(TCustomComboBox(Sender), tcentro);
  end;

end;

procedure TfrmAlteraTabela.CBServicoEnter(Sender: TObject);
var
  tnum: string;
  guarde: TObjDoc;
begin
  with (Sender as TComboBox) do
  begin
    if Items.Count > 0 then
      exit;

    tnum := CBModelo.Text;
    if (CBModelo.ItemIndex > -1) then
      tnum := TObjDoc(CBModelo.Items.Objects[CBModelo.ItemIndex]).tDoc;
    Items.Clear;
    adomodeloServ.Filter := '(NUM = ''' + tnum + ''') ';
    adomodeloServ.Filtered := true;
    while not adomodeloServ.Eof do
    begin
      guarde := TObjDoc.Create;
      guarde.tDoc := adomodeloServ.fieldbyName('COD').AsString;
      Items.AddObject(adomodeloServ.fieldbyName('COD').AsString + ' ' +
        adomodeloServ.fieldbyName('DesCricao').AsString,guarde);
      adomodeloServ.next;

    end;

  end;

end;

procedure TfrmAlteraTabela.CBSetoresChange(Sender: TObject);
begin
  CBCentros.Text := '';
  CBCentros.Items.Clear;
end;

procedure TfrmAlteraTabela.FormCreate(Sender: TObject);
var
  str: string;
begin
  //
  Dmadofinan.AtualQuery('SERVICOMODELO');
  Preencha_CbSetores(TCustomComboBox(CBSetores));
  Preencha_CbSetores(TCustomComboBox(CBSetores2));
  Preencha_CbModelo(TCustomComboBox(CBModelo));
  Preencha_CbModelo(TCustomComboBox(CBModelo2));

  adomodeloServ := TadoDataSet.Create(self);

  str := 'SELECT modelo.NUM,modelo.COD,SERVIC.DESC as descricao ' +
    ' FROM MODELO,SERVIC ' +
    '  WHERE (MODELO.cod  <>'''') and( modelo.cod = servic.cod) ' +
    'and (servic.apagado = ''S'') ORDER BY num,Descricao  ';

  adomodeloServ := DevolveQuery(str, Dmadofinan.PATH_TRABALHO, '',
    adomodeloServ);
  AdoTabela := TadoDataSet.Create(self);
  AdoTabela := DevolveQuery('SELECT * FROM CLTPONTO where id = null',dmadofinan.PATH_TRABALHO,'',adotabela);

  oFiltro := TADOFiltroEspecial.create(self);
   with oFiltro do
    begin
      oTable := adotabela;
      oTable.Name := 'MCLTPONTO';
      // dsMestre.DataSet.Active := False;
      dsTabela.DataSet := oTable;
     // oTable.BeforePost := tblMovFinBeforePost;
     // oTable.BeforeDelete := tblMovFinBeforeDelete;
      //oTable.BeforeCancel := tblMovFinBeforeCancel;
      //oTable.AfterCancel := tblMovFinAfterCancel;
      //oTable.OnNewRecord := tblMestreMovFinOnNewRecord;
    end;


end;

procedure TfrmAlteraTabela.SpeedButton1Click(Sender: TObject);
var
str : string;
tsetor,tcentro,tquadra,tnum,tcodser:string;
begin

tsetor := '';
if CbSetores.ItemIndex <> -1 then
   tsetor := TobjDoc(CbSetores.Items.Objects[CbSetores.ItemIndex]).tDoc
else if (trim(CbSetores.Text) <> '') then
      tsetor := copy(CbSetores.Text,1,2);


tcentro := '';
if CbCentros.ItemIndex <> -1 then
   tcentro := TobjDoc(CbCentros.Items.Objects[CbCentros.ItemIndex]).tDoc
else if (trim(CbCentros.Text) <> '') then
      tcentro := copy(CbCentros.Text,1,4);

tquadra := '';
if CbQuadras.ItemIndex <> -1 then
   tquadra := TobjDoc(CbQuadras.Items.Objects[CbQuadras.ItemIndex]).tDoc
else if (trim(CbQuadras.Text) <> '') then
      tquadra := copy(CbQuadras.Text,1,3);

tnum := '';
if CbModelo.ItemIndex <> -1 then
   tnum := TobjDoc(CbModelo.Items.Objects[CbModelo.ItemIndex]).tDoc
else if (trim(CbModelo.Text) <> '') then
      tnum := copy(CbModelo.Text,1,3);

tcodser := '';
if CbServico.ItemIndex <> -1 then
   tcodser := TobjDoc(CbServico.Items.Objects[CbServico.ItemIndex]).tDoc
else if (trim(CbServico.Text) <> '') then
      tcodser := copy(CbServico.Text,1,3);



str := 'SELECT DATA,SETOR,FAZMOV,BL,NUM_MOD,CODSER,TRAB FROM CLTPONTO '+
      ' WHERE '+
      ' DATA BETWEEN CTOD('''+FormatDateTime('mm/dd/yyyy',dtData1.Date)+''') AND '+
            ' CTOD('''+FormatDateTime('mm/dd/yyyy',dtData2.Date)+''') ';
      if (tsetor <> '') then
        str := Str + ' AND (SETOR = '''+tsetor+ ''' ) ';
      if (tcentro <> '') then
        str := Str + ' AND (FAZMOV = '''+tcentro+ ''' ) ';
      if (tquadra <> '') then
          str := Str + ' AND (BL = '''+tquadra+ ''' ) ';
      if (tnum <> '') then
          str := Str + ' AND (NUM_MOD = '''+tnum+ ''' ) ';
      if (tcodser <> '') then
          str := Str + ' AND (CODSER = '''+tcodser+ ''' ) ';

          adotabela := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',adoTabela);
dsTabela.DataSet := adoTabela;
DBGrid1.DataSource := dsTabela;


end;

end.
