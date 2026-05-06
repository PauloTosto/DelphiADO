unit ServerMethodsUnit1;

interface

uses System.SysUtils, System.Classes, Datasnap.DSServer, Datasnap.DSAuth,
  Data.DBXMySQL, Data.DB, Data.SqlExpr, Data.DBXDataSnap, IndyPeerImpl,
  Data.DBXCommon, Data.Win.ADODB,Winapi.ADOInt, DBXJSON;

type
  TServerMethods1 = class(TDSServerModule)
    ADODataSet1: TADODataSet;
    ADOConnection1: TADOConnection;
  private
    { Private declarations }
  public
    { Public declarations }
    function AdoQuery(diretorio:String;strselect : string;indexname:String = ''):TJSONArray;

  end;

implementation

{$R *.dfm}

uses System.StrUtils,AdoParsePt;


function TServerMethods1.AdoQuery(diretorio:String;strselect: string;indexname:string = ''):TJSONArray;
var
  ConnStr: WideString;
  ojson : ClassAdoParse;
begin
    ConnStr := 'Provider=VFPOLEDB.1;Data Source ='+diretorio+';';
    AdoConnection1.ConnectionString := ConnStr;
    AdoConnection1.Connected := true;
    ADoDataSet1 := TAdoDataSet.Create(self);        //CoRecordSet.Create;
    AdoDataSet1.Connection := AdoConnection1;
    AdoDataSet1.CommandType := CmdText;
    AdoDataSet1.CommandText := strselect;
    AdoDataSet1.CursorLocation := clUseClient;
    if (indexname <> '') then
       AdoDataSet1.IndexName := '';
    AdoDataSet1.Active := true;
    ojson := ClassAdoParse.Create;
    result := ojson.AdoDataSettoJson(AdoDataset1);
  ojson.Free;
end;



end.

