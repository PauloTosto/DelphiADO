unit Class_Thread;

interface

uses  ActiveX,  StrUtils, Clipbrd,
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, DB, ADODB, StdCtrls,MetodoExposto,AdoParsePt,  criteriaclass,OleDB, funcoes_uti, Datasnap.Provider, Datasnap.DBClient,
  Data.DBXDataSnap //, IndyPeerImpl
  , Data.DBXCommon, Data.SqlExpr, DBXJSON,FrmServidor,estoque_atualiza,
  Datasnap.DSHTTPLayer,System.JSON;

type
  TFinanThread = class(TThread)
  private
    //procedure RefreshCount;
    procedure reportarFimThread(Sender: TObject);
  protected
    procedure Execute; override;
  public
    Fim : Boolean;
    SQLConnection1: TSQLConnection;
    //AdoDataSet1 : TAdoDataSet;
    SQLString : TStrings;
    ListaAdoDataSet : TList;
    ud_diretorio : TStrings;
    Sql_Params : TStrings;
    Priority: TThreadPriority;
  end;

  TCltPOntoThread = class(TThread)
  private
    procedure reportarFimThread(Sender: TObject);
    //procedure RefreshCount;
  protected
    procedure Execute; override;
  public
    Fim : Boolean;
    SQLConnection1: TSQLConnection;
    //AdoDataSet1 : TAdoDataSet;
    SQLString : TStrings;
    ListaAdoDataSet : TList;
    ud_diretorio : TStrings;
    Sql_Params : TStrings;
    Priority: TThreadPriority;
  end;




  function DevolveQueryThread(sqlstring:string;ud_diretorio:string;index:string;adodataset:TAdoDataSet;SqlConnection1:TSqlConnection):TAdoDataSet;



implementation

{ TADOThreadedForm }
{

}

{ TFinanThread }

procedure TFinanThread.Execute;
  var
  i : integer;
  AdoDataSet1 : TAdoDataSet;
begin
  inherited;
  onTerminate :=  reportarFimThread;
   Fim := false;
 // ticks := GetTickCount();
  CoInitialize(nil); //CoInitialize was not called
  SqlConnection1 := TSqlConnection.Create(nil);
  try
      SqlConnection1.DriverName := 'Datasnap';
      SqlConnection1.LoginPrompt := False;
      SqlConnection1.Params := Sql_Params;
      for i := 0  to ListaAdoDataSet.Count - 1 do
     begin
         if terminated then
             break;

        AdoDataSet1 := TAdoDataSet(ListaAdoDataSet[i]);
        AdoDataSet1 :=  DevolveQueryThread(sqlstring[i],ud_diretorio[i],'',AdoDataSet1,SqlConnection1);
     end;
  finally
     SqlConnection1.Free;
     Fim := true;
  end;
  Terminate;
  CoUninitialize();
//  ListaAdoDataSet.Free;

end;


{ TCLTPONTOThread }

{procedure TCLTPONTOThread.Execute;
var
  i : integer;
  AdoDataSet1 : TAdoDataSet;

begin
  inherited;
   CoInitialize(nil); //CoInitialize was not called
  SqlConnection1 := TSqlConnection.Create(nil);
  try
      SqlConnection1.DriverName := 'Datasnap';
      SqlConnection1.LoginPrompt := False;
      SqlConnection1.Params := Sql_Params;
      AdoDataSet1 :=  DevolveQueryThread(sqlstring[i],ud_diretorio[i],'',AdoDataSet1,SqlConnection1);
       for i := 0  to ListaAdoDataSet.Count - 1 do
      begin
         if terminated then
             break;

        AdoDataSet1 := TAdoDataSet(ListaAdoDataSet[i]);
        AdoDataSet1 :=  DevolveQueryThread(sqlstring[i],ud_diretorio[i],'',AdoDataSet1,SqlConnection1)
     end;

  finally
     SqlConnection1.Free;
  end;
  CoUninitialize();







end;
}







function DevolveQueryThread(sqlstring:string;ud_diretorio:string;index:string;adodataset:TAdoDataSet;SqlConnection1:TSqlConnection):TAdoDataSet;
var
ClassTeste : TServerMethods1Client;
jsonclass : ClassAdoParse;//.Create;
arrayjson : TJSonArray;
begin
try
  if (not SqlConnection1.Connected) then
     SqlConnection1.Connected := true;
  ClassTeste := TServerMethods1Client.Create(SqlConnection1.DBXConnection);
  jsonclass := ClassAdoParse.Create;
  arrayjson := ClassTeste.AdoQuery(ud_diretorio,sqlstring,index);
  result := jsonclass.JSontoAdoDataSet(adodataset,arrayjson);
except
 // ShowMessage()
  raise;
end;
end;



procedure TFinanThread.reportarFimThread(Sender: TObject);
begin
    ReturnValue := 2;

end;

{ TCltPOntoThread }

procedure TCltPOntoThread.Execute;
  var
  i : integer;
  AdoDataSet1 : TAdoDataSet;
begin
  inherited;
   onTerminate :=  reportarFimThread;
 // ticks := GetTickCount();
  CoInitialize(nil); //CoInitialize was not called
  SqlConnection1 := TSqlConnection.Create(nil);
  try
      SqlConnection1.DriverName := 'Datasnap';
      SqlConnection1.LoginPrompt := False;
      SqlConnection1.Params := Sql_Params;
      for i := 0  to ListaAdoDataSet.Count - 1 do
     begin
         if terminated then
             break;

        AdoDataSet1 := TAdoDataSet(ListaAdoDataSet[i]);
        AdoDataSet1 :=  DevolveQueryThread(sqlstring[i],ud_diretorio[i],'',AdoDataSet1,SqlConnection1);
     end;
  finally

     Fim := true;
     SqlConnection1.Free;
  end;
  Fim := true;
  //terminate;
  CoUninitialize();


end;

procedure TCltPOntoThread.reportarFimThread(Sender: TObject);
begin
    ReturnValue := 2;

{begin
  //O Sender é sempre a thread que está sendo finalizada
  gravarLog(format('[%s] Fim da Thread de ID: %d',[TimeToStr(now),TThread(Sender).ThreadID]));
end;}

end;

end.
