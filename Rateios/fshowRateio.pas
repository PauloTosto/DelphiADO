unit fshowRateio;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, DBGrids, Db,  ExtCtrls, StdCtrls, Mask, DBCtrls, adodb;

type
  TfrmVerRateio = class(TForm)
    Panel1: TPanel;
    qrRateio: TAdoDataSet;
    dsRateio: TDataSource;
    DBGrid1: TDBGrid;
    DBGrid2: TDBGrid;
    Label1: TLabel;
    QrTotRateio: TAdoDataSet;
    dsTotRateio: TDataSource;
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  frmVerRateio: TfrmVerRateio;

implementation

{$R *.DFM}

end.
