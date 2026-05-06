unit Class_AcessoAPI;

interface

uses  ADODB, ADOINT,DB, funcoes_server,adoparsept, DBXJSON, variants,System.JSON,Math,SysUtils,Classes;

Type
AcessoAPiLista = Class(TObject)
 private
  ListaTabela : TList;
  ListaString :Tstrings;
 public
//  AdoDataSets : Tlist;
 max_select : integer;

 constructor create();
 destructor Destroy; override;
 procedure Add(sqlstr:string;adoDataSet:TAdoDataset);
 procedure Execute();
 function Count():Integer;
 function Clear():Integer;

end;



implementation

{ AcessoAPiLista }

procedure AcessoAPiLista.Add(sqlstr: string; adoDataSet: TAdoDataset);
begin
  ListaTabela.Add(adodataset);
  ListaString.Add(sqlstr);
end;

function AcessoAPiLista.Clear: Integer;
begin
    ListaTabela.Clear();
    ListaString.Clear();
end;

function AcessoAPiLista.Count: Integer;
begin

  result := ListaTabela.Count;
end;

constructor AcessoAPiLista.create;
begin
  ListaTabela := TList.Create;
  ListaString := TstringList.Create;
max_select  := 30;
end;

destructor AcessoAPiLista.Destroy;
begin
  //ListaTabela.Clear();
  //ListaString.Clear();

  inherited;
end;

procedure AcessoAPiLista.Execute;
var
AdoDataSets : Tlist;
i : integer;
begin
try
 AdoDataSets := Devolve_QUERY_MULTI(ListaString, ListaTabela);
 for i  := 0 to AdoDataSets.Count - 1 do
 begin
      ListaTabela[i] :=  TAdoDataSet(AdoDataSets[i]);

 end;
except

end;

end;

end.
