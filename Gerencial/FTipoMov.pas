unit FTipoMov;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, ExtCtrls, Db, DBCtrls, Buttons, ComCtrls, Grids,System.JSON,
  DBGrids,  Mask,funcoes_edite,AdoDb,funcoes_server,DBXJSON,funcoes_uti,funcoes_conversao;
                                                            //dbfuncoes,
type
  TfrmTipoMov = class(TForm)
    PnEditar: TPanel;
    dsPVendas: TDataSource;
    DBGridPVenda: TDBGrid;
    DBNavigator1: TDBNavigator;
    QrPVendas: TADODataSet;
    QrPVendasid: TIntegerField;
    QrPVendastpmov: TBCDField;
    QrPVendasdescricao: TStringField;
    QrPVendasgrupo: TBCDField;
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure qrPVendasNewRecord(DataSet: TDataSet);
    procedure BeforePost(DataSet: TDataSet);
    procedure BeforeDelete(DataSet: TDataSet);
  private
    { Private declarations }
  public
    { Public declarations }
    EditeMestre : TArmeEdicao;
  end;

 NovoObj = class(TObject)
  cod : string;
 end;


var
  frmTipoMov: TfrmTipoMov;

implementation
uses  u_dmadofinan;     //dmTrabalho, FOrdemParc, Reindexar;
{$R *.DFM}

procedure TfrmTipoMov.FormCreate(Sender: TObject);
begin
 QrpVendas := DevolveQuery('SELECT * FROM TIPOMOV order by tpmov',dmadofinan.PATH_TRABALHO,'',QrpVendas);
 QrpVendas.BeforePost := BeforePost;
 QrpVendas.BeforeDelete := BeforeDelete;
 QrpVendas.OnNewRecord := qrPVendasNewRecord;

 with QrpVendas.FieldbyName('TPMOV') as TBCDField do
 begin
    EditFormat := '###0';
    DisplayFormat := '###0';
 end;

 DsPVendas.DataSet := QrPVendas;

 QrpVendas.First;




end;


procedure TfrmTipoMov.BeforeDelete(DataSet: TDataSet);
begin
DeleteRegistro(DataSet,dmadofinan.PATH_TRABALHO,'TIPOMOV');
end;

procedure TfrmTipoMov.BeforePost(DataSet: TDataSet);
begin
  GraveRegistro(DataSet,dmadofinan.PATH_TRABALHO,'TIPOMOV');
end;

procedure TfrmTipoMov.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
Action := CAFREE;
end;

procedure TfrmTipoMov.qrPVendasNewRecord(DataSet: TDataSet);
var
 nreg : integer;
 arrayjson:TJSONARRAY;
 str:string;
begin
  nreg  :=   1;
  str := 'Select MAX(TPMOV) from TIPOMOV';
  arrayjson :=   GenericoPesquisaCampo(str,DmAdoFinan.PATH_TRABALHO);
  if (arrayjson.Size > 0) then
  begin
    nreg := strtoint(trim(arrayjson.Get(0).Value))+1;
  end;
  with  DataSet as TAdoDAtaSet do
  begin
    FieldbyName('TPMOV').asInteger := nreg;
  end;

end;

end.
