unit DMClient;

interface

uses
  SysUtils,
  Classes,
  ImgList,
  Controls,
  WideStrings,
  DbxDatasnap,
  DB,
  SqlExpr,
  DBClient,
  DSConnect,
  FMTBcd;

type
  TDMClientContainer = class(TDataModule)
    ImageList1: TImageList;
    ILLarte: TImageList;
    MyBalloonHint: TBalloonHint;
    CDSEmployee: TClientDataSet;
    CDSCountry: TClientDataSet;
    DSPCEmployeeRDM: TDSProviderConnection;
    DSCMainServerModule: TDSProviderConnection;
    CDSJobs: TClientDataSet;
    CDSJobsJOBID: TIntegerField;
    DSPLookupRDM: TDSProviderConnection;
    CDSDepartament: TClientDataSet;
    MyDSServer: TSQLConnection;
    CDSCopy: TClientDataSet;
    CDSJobsJOBNAME: TStringField;
    CDSJobsDESCRIPTION: TStringField;
    CDSJobsJOBCMD: TStringField;
    procedure CDSJobsReconcileError(DataSet: TCustomClientDataSet;
      E: EReconcileError; UpdateKind: TUpdateKind;
      var Action: TReconcileAction);

  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  DMClientContainer: TDMClientContainer;

implementation

uses
  RecError,
  MainForm;
{$R *.dfm}

procedure TDMClientContainer.CDSJobsReconcileError
  (DataSet: TCustomClientDataSet; E: EReconcileError; UpdateKind: TUpdateKind;
  var Action: TReconcileAction);
begin
  Action := HandleReconcileError(DataSet, UpdateKind, E);
end;

end.
