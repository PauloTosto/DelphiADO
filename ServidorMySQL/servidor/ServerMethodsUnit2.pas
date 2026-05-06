unit ServerMethodsUnit2;

interface
uses System.SysUtils, System.Classes, Datasnap.DSServer, Datasnap.DSAuth,
  Data.DBXMySQL, Data.DB, Data.SqlExpr, Data.DBXDataSnap, IndyPeerImpl,
  Data.DBXCommon,Data.Win.AdoDB;
Type
  {$METHODINFO ON}

  TClsTeste = class(TDSServerModule)
  private
    { private declarations }
  protected
    { protected declarations }
  public
    { public declarations }
    function Somar(const A, B: Double): Double;

    function AdoQuery(strselect : string):string;

  published
    { published declarations }
  end;

  {$METHODINFO OFF}

implementation
uses UdataModule;
{ TClsTeste }

function TClsTeste.AdoQuery(strselect: string): string;
begin
  with  UdataModule.DMServidorAdo do
  begin

      // AdoDataSet1.ConnectionString := strselect;
      // AdoDataSet1.Open();
       result := 'So retorna string..' ;

  end;
end;

function TClsTeste.Somar(const A, B: Double): Double;
begin
   result := 5;
end;

end.
