unit fNFePesq_Incluir;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.ExtCtrls;

type
  TfrmNFePesq_Incluir = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    Panel3: TPanel;
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  frmNFePesq_Incluir: TfrmNFePesq_Incluir;

implementation

{$R *.dfm}

{

var
  Bmark: TBookMark;
  oFiltro: TADOFiltroEspecial;
  i: integer;
  tret: Boolean;
  onovoDados: TListaNovos;
  datastring, str: string;
  ADOdsCltCad_Prov: TADODataSet;
begin
  // result := TAdoDataSet.Create(self);
  result := nil;
  with DataSet as TADODataSet do
  begin
    DisableControls;
    Bmark := GetBookMark;
  end;
  oFiltro := TADOFiltroEspecial.Create(self);
  ADOdsCltCad_Prov := TADODataSet.Create(self);
  with oFiltro do
  begin
    oTable := ADOdsCltCad_Prov;
    oTable.Name := 'TABTRABCADPROV';
  end;

  datastring := oPesquisa.Criterio['CADASTRO'].dump;
  if (datastring <> '') then
    datastring := datastring + ' AND ';
  str := '  (alltrim(dtos(admi)) <> '''') AND  ' +
  // admitidos depois do dia 1 do mes..
    ' ( ADMI <= CTOD(''' + formatDateTime('mm/dd/yyyy', dtData1.date + 6) +
    ''') ) ' +

    ' AND (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
    + '  (substr(dtos(cltcad.demi), 1, 8) >= ''' + formatDateTime('yyyymmdd',
    dtData1.date) + ''')) ';

  datastring := datastring + str + ' AND Not EXISTS ' +
    ' (SELECT data, trab FROM cltponto ' +
    ' WHERE        (trab = cltcad.codcad) ' + 'AND (data = ctod(''' +
    formatDateTime('mm/dd/yyyy', dtData1.date) + '''))) ';

  ADOdsCltCad_Prov := DevolveQuery('SElect *  from cltcad where ' + datastring +
    ' order by NOMECAD ', DmAdoFinan.PATH_TRABALHO, '', ADOdsCltCad_Prov);

  if not ADOdsCltCad_Prov.eof then
  begin
    onovoDados := TListaNovos.Create(self);
    onovoDados.cabecalhos.Add('Lista de Trabalhadores');
    onovoDados.cabecalhos.Add('Codigo');
    onovoDados.cabecalhos.Add('Nome');
    onovoDados.cabecalhos.Add('Setor');
    onovoDados.Campos.Add('CODCAD');
    onovoDados.Campos.Add('NomeCAD');
    onovoDados.Campos.Add('SETOR');
    result := onovoDados.AdoPegDadoFiltro(oFiltro);
    onovoDados.Destroy;
  end
  else
    ShowMessage('Inexistem novos Trabalhadores para inclusao');

  oFiltro.Destroy;
  ADOdsCltCad_Prov.Destroy;
  with DataSet as TADODataSet do
  begin
    EnableControls;
    GotoBookMark(Bmark);
  end;

}





end.
