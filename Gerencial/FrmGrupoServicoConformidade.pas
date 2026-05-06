unit FrmGrupoServicoConformidade;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.Buttons,
  StdCtrls, DBCtrls, Grids, DBGrids, ExtCtrls, Db,
  uFuncoes, // Funcoes,
  ntableAdo, // DBFuncoes,
  ADODB, funcoes_server, DBXJSON, funcoes_uti, funcoes_conversao;

type
  TFrmGrupoServico = class(TForm)
    Panel1: TPanel;
    DBGrid1: TDBGrid;
    Panel2: TPanel;
    Label1: TLabel;
    Panel3: TPanel;
    btnConfirme: TButton;
    btnCancele: TButton;
    dsMestre: TDataSource;
    dsDetalhe: TDataSource;
    DBGrid2: TDBGrid;
    procedure FormCreate(Sender: TObject);
    procedure FormActivate(Sender: TObject);
  private
    { Private declarations }
    FCultura, FProd: TField; // FUnid,FNUM,FSEQ,FCOD,
    FField: Array [0 .. 6] of TField;
    { Private declarations }
    adoMestre: TADODataSet;
    adoDetalhe: TADODataSet;
    procedure MudeFiltro1;
    procedure FiltroDetalhe(DataSet: TDataSet);
     procedure MonteGrids;
    // procedure tblModeloTIPOGetText(Sender: TField; var Text: String;
    // DisplayText: Boolean);

  public
    { Public declarations }
    ListaExcluir: TList;
    oFiltro: TAdoFiltroEspecial;
    oFiltro2: TAdoFiltroEspecial;
    MeuPrimeiro: LongInt;

  end;



var
  FrmGrupoServico: TFrmGrupoServico;

implementation

{$R *.dfm}

procedure TFrmGrupoServico.FiltroDetalhe(DataSet: TDataSet);
begin
  //
  if not(oFiltro.oTable.State in [dsBrowse]) then
    exit;
  with oFiltro2 do
  begin
    oTable.DisableControls;
    otable.Filtered := false;
    otable.Filter := 'TIPO = '+ dataset.FieldByName('TIPO').AsString;
    otable.Filtered := true;
    oTable.EnableControls;
  end;
end;

procedure TFrmGrupoServico.MonteGrids;
begin
//
 with oFiltro do
  begin

    Campos.Clear;
    Campos.AddValores('TIPO', 'Grupo', 3, false, 0);
    Campos.AddValores('TIPODESC', 'DESCRIÇão', 30, false, 0);
  end;
  with oFiltro2 do
  begin

    Campos.Clear;
    Campos.AddValores('CODSER', 'Codigo', 8, false, 0);
    Campos.AddValores('DESCRI', 'SERVIÇO', 30, false, 0);
    Campos.AddValores('UNID', 'UNID', 10, false, 0);

  end;
end;

procedure TFrmGrupoServico.MudeFiltro1;
begin
  //
 { with oFiltro do
  begin
    oTable.DisableControls;
    oTable := DevolveQuery('SELECT * FROM MODELO WHERE ' +
      ' (ALLTRIM(NUM) <> '''' ) AND (ALLTRIM(SEQ) = '''' ) AND (ALLTRIM(DESCRI) <> '''' ) '
      + ' ORDER BY NUM', '', '', oTable);

    oTable.EnableControls;

  end;}
END;

procedure TFrmGrupoServico.FormActivate(Sender: TObject);
begin
  inherited;
  //sbAdicionaServ.Enabled := false;
  //sbRemoveServ.Enabled := false;
  with oFiltro do
  begin
    oTable := adoMestre;

    DBGrid := DBGrid1;
   // oTable.Active := false;

 {   FProd := CreateField(self, oTable, '') as TStringField;
    FProd := CreateField(self, oTable, 'CULT') as TStringField;
    FField[0] := CreateField(self, oTable, 'DESCRI') as TStringField;
    FField[1] := CreateField(self, oTable, 'NUM') as TStringField;
    FField[2] := CreateField(self, oTable, 'SEQ') as TStringField;
    FField[3] := CreateField(self, oTable, 'TIPO') as TStringField;

    FCultura := CreateCalcField(self, oTable, 'Cultura', TStringField, 25);
    FCultura.Calculated := false;
    FCultura.FieldKind := fkLookUp;
    FCultura.Size := 100;
    FCultura.KeyFields := 'PROD';
    FCultura.LookupDataSet := adoCultura;
    FCultura.LookupKeyFields := 'COD';
    FCultura.LookupResultField := 'DESCRI';

    FCultura := CreateCalcField(self, oTable, 'Produto', TStringField, 25);
    FCultura.Calculated := false;
    FCultura.FieldKind := fkLookUp;
    FCultura.Size := 100;
    FCultura.KeyFields := 'CULT';
    FCultura.LookupDataSet := adoCatProd;
    FCultura.LookupKeyFields := 'COD';
    FCultura.LookupResultField := 'DESCRI';
  }


  end;
  dsMestre.DataSet := oFiltro.oTable;

  // oFiltro2.oTable := TTable1.Create(oFiltro2);

  with oFiltro2 do
  begin
    oTable := adoDetalhe; // .Name := 'tb2Modelo';
    dsDetalhe.DataSet := oTable;
     DBGrid2.DataSource := dsDetalhe;
     DBGrid := DBGrid2;
  end;
  DBGrid1.DataSource := dsMestre;

//  DBGrid1.Columns.Clear;
//  DBGrid1.Columns.Add.Field := ds1Modelo.DataSet.FieldByName('TIPODESC');
//  DBGrid1.Columns.Add.Field := ds1Modelo.DataSet.FieldByName('TIPO');
  { DBGrid1.Columns.Add.Field  := ds1Modelo.DataSet.FieldByName('Cultura');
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

    DBGrid1.Columns.Items[1].PickList.Add('             ');
  }

 // MudeFiltro1;
 // oFiltro.oTable.FieldByName('TIPO').onsetText := tblModeloTIPOSetText;
 // oFiltro.oTable.FieldByName('TIPO').onGetText := tblModeloTIPOGetText;

   MonteGrids;
  oFiltro.ConfigureDBGrid;
  oFiltro2.ConfigureDBGrid;

  oFiltro.oTable.AfterScroll := FiltroDetalhe;
  oFiltro.oTable.First;

end;

procedure TFrmGrupoServico.FormCreate(Sender: TObject);
begin
  adoMestre := TADODataSet.Create(self);
  adoDetalhe := TADODataSet.Create(self);
  adoMestre := DevolveQuery(' SELECT DISTINCT TIPO, TIPODESC from SERVPAD ORDER BY TIPO '
     , '', '', adoMestre);

  AdoDetalhe := DevolveQuery('SELECT SERVPAD.TIPO, SERVPAD.CODSER, serv.DESCRI , serv.UNID FROM SERVPAD '+
  ' INNER JOIN SERVIC as serv ON (serv.COD = SERVPAD.CODSER) order by tipo, DESCRI'
     , '', '', adoDetalhe);


  oFiltro := TAdoFiltroEspecial.Create(self);

  oFiltro2 := TAdoFiltroEspecial.Create(self);

  ListaExcluir := TList.Create;
  MeuPrimeiro := 0;

end;

end.
