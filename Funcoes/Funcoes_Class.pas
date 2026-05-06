unit Funcoes_Class;

interface

uses
  Windows, Messages, SysUtils, Classes, Controls,stdctrls,
   DBGrids,  comctrls, Db,  Grids, DBCtrls;
type

  // Espaço da Lista StringCampos (auxiliar para o oFiltro) montar as DBGrids
  TCampo = class(TObject)
   cabecalho      : string;
   tamanho        : integer;
   Soma           : boolean;
   Total          : double;
   TotalGeral     : double;
  end;
  TStringCampos = class(TStringList)
  protected
    function GetCabecalho(index:Integer):string;
    procedure PutCabecalho(index:Integer;S : string);
    function GetTamanho(index:Integer):integer;
    procedure PutTamanho(index:Integer;I : integer);
    function GetSoma(index:Integer):boolean;
    procedure PutSoma(index:Integer;B : Boolean);
    function  GetTotal(index:Integer): double;
    procedure PutTotal(index:Integer;Vlr : Double);
    function  GetTotalGeral(index:Integer): double;
    procedure PutTotalGeral(index:Integer;Vlr : Double);

  public
    function Add(const S: string):integer;override;
    procedure AddValores(const S: string; cabecalho:string;
       tamanho:integer; soma: boolean; Total:double);

    property Cabecalho[Index: Integer]: string read GetCabecalho write PutCabecalho;
    property Tamanho[Index: Integer]: integer read GetTamanho write PutTamanho;
    property Soma[Index: Integer]: boolean read GetSoma write PutSoma;
    property Total[Index: Integer]: double read GetTotal write PutTotal;
    property TotalGeral[Index: Integer]: double read GetTotalGeral write PutTotalGeral;

  end;


// Linhas para Edicao do Filtro
  TLinha  = class(TObject)
   cabecalho  : TStrings;
   oFuncoes : TList;
   oEdite : TList;
   Dado : TStrings;
   VDado : TStrings; // valores default
   oParent : TList;
  
  end;
  TStringLinhas1 = class(TStringList)
  protected

    function GetCabecalho(index,index2:Integer):string;
    procedure PutCabecalho(index,index2:Integer;S : string);

    function GetFuncoes(index,index2:Integer):pointer;
    procedure PutFuncoes(index,index2:Integer;S : pointer);


    function GetoEdite(index,index2:Integer):TWinCOntrol;
    procedure PutoEdite(index,index2:Integer;W : TWinCOntrol);
    function GetDado(index,index2:Integer):string;
    procedure PutDado(index,index2:Integer; S : string);
    function GetVDado(index,index2:Integer):string;
    procedure PutVDado(index,index2:Integer; S : string);
    function GetoParent(index,index2:Integer):TWinCOntrol;
    procedure PutoParent(index,index2:Integer;W : TWinCOntrol);
    function GetMaxIndex :integer;

  private
    Fmaxindex : integer;
  public
    function Add(const S: string):integer;override;
    procedure clear;override;
   { procedure AddValores(const S: string; cabecalho:string;
       tamanho:integer; soma: boolean; Total:double);}
 //   property Cabecalho[Index: Integer]: string read GetCabecalho write PutCabecalho;
    property Cabecalho[Index,index2: Integer]: string read GetCabecalho write PutCabecalho;
    property Funcao[Index,index2: Integer]: pointer read GetFuncoes write PutFuncoes;
    property OEdite[Index,index2: Integer]: TwinControl read GetoEdite write PutoEdite;
    property Dado[Index,index2: Integer]: string read GetDado write PutDado;
    property VDado[Index,index2: Integer]: string read GetVDado write PutVDado;
    property OParent[Index,index2: Integer]: TwinControl read GetoParent write PutoParent;
 
    property maxindex: integer read GetMaxIndex;
 //   constructor Create; override;
    destructor Destroy; override;
  end;

implementation

function TStringCampos.Add(const S: string):integer;
var
 ocampo : TCampo;
begin
  result := inherited add(S);
  ocampo := TCampo.Create;
  ocampo.cabecalho := '';
  ocampo.tamanho   := 0;
  ocampo.soma := false;
  ocampo.total := 0.00;
  ocampo.totalgeral := 0.00;
  Objects[result] := ocampo;
end;

procedure TStringCampos.AddValores(const S: string; cabecalho:string;
       tamanho:integer; soma: boolean; Total:double);
var
 ocampo : TCampo;
begin
  ocampo := TCampo.Create;
  ocampo.cabecalho := cabecalho;
  ocampo.tamanho   := tamanho;
  ocampo.soma := soma;
  ocampo.total := total;
  ocampo.totalGeral := 0.00;
  inherited addObject(S,ocampo);
end;

function TStringCampos.GetCabecalho(index:Integer):string;
begin
 result := TCampo(Objects[Index]).cabecalho;
end;


procedure TStringCampos.PutCabecalho(index:Integer;S : string);
begin
  TCampo(Objects[Index]).cabecalho := S;
end;

function TStringCampos.GetTamanho(index:Integer):integer;
begin
 result := TCampo(Objects[Index]).tamanho;
end;


procedure TStringCampos.PutTamanho(index:Integer;I : integer);
begin
  TCampo(Objects[Index]).tamanho := I;
end;

function TStringCampos.GetSoma(index:Integer):Boolean;
begin
 result := TCampo(Objects[Index]).Soma;
end;


procedure TStringCampos.PutSoma(index:Integer;B : Boolean);
begin
  TCampo(Objects[Index]).Soma := B;
end;

function TStringCampos.GetTotal(index:Integer):double;
begin
 result := TCampo(Objects[Index]).Total;
end;


procedure TStringCampos.PutTotal(index:Integer;Vlr : Double);
begin
  TCampo(Objects[Index]).Total := Vlr;
end;

function TStringCampos.GetTotalGeral(index:Integer):double;
begin
 result := TCampo(Objects[Index]).TotalGeral;
end;


procedure TStringCampos.PutTotalGeral(index:Integer;Vlr : Double);
begin
  TCampo(Objects[Index]).TotalGeral := Vlr;
end;

destructor TStringLinhas1.Destroy;
var
 i : integer;
begin
 for i := 0 to (Count - 1) do
     TLinha(Objects[i]).OEdite.Free;
 for i := 0 to (Count - 1) do
     TLinha(Objects[i]).oParent.Free;
  for i := 0 to (Count - 1) do
     TLinha(Objects[i]).oFuncoes.Free;
 for i := 0 to (Count - 1) do
     TLinha(Objects[i]).Dado.Free;
 for i := 0 to (Count - 1) do
     TLinha(Objects[i]).Cabecalho.Free;
 for i := 0 to (Count - 1) do
     TLinha(Objects[i]).VDado.Free;

 inherited Destroy;
end;

function TStringLinhas1.Add(const S: string):integer;
var
 olinha : TLinha;
 i : integer;
begin

  FMaxIndex := 8;
  result := inherited add(S);
  olinha := TLinha.Create;
//  olinha.cabecalho := '';
  olinha.OEdite   := TList.Create;
  for i := 0 to  Fmaxindex do
      oLinha.oEdite.Add(nil);

  olinha.OParent   := TList.Create;
  for i := 0 to  Fmaxindex do
      oLinha.oParent.Add(nil);

  olinha.OFuncoes   := TList.Create;
  for i := 0 to  Fmaxindex do
      oLinha.oFuncoes.Add(nil);


  olinha.Cabecalho := TStringList.Create;
  for i := 0 to  Fmaxindex do
     oLinha.Cabecalho.Add('');


  olinha.Dado := TStringList.Create;
  for i := 0 to  Fmaxindex do
     oLinha.Dado.Add('');

  olinha.vDado := TStringList.Create;
  for i := 0 to  Fmaxindex do
     oLinha.vDado.Add('');
  Objects[result] := oLinha;
end;

procedure TStringLinhas1.Clear;
var
 olinha : TLinha;
 i,j : integer;
begin
  for i := 0 to (Count - 1) do
     TLinha(Objects[i]).OEdite.Clear;
  for i := 0 to (Count - 1) do
     TLinha(Objects[i]).OFuncoes.Clear;

 for i := 0 to (Count - 1) do
     TLinha(Objects[i]).oParent.Clear;
 for i := 0 to (Count - 1) do
     TLinha(Objects[i]).Dado.Clear;
 for i := 0 to (Count - 1) do
     TLinha(Objects[i]).Cabecalho.Clear;
 for i := 0 to (Count - 1) do
     TLinha(Objects[i]).VDado.Clear;



 inherited;

end;



{function TStringLinhas1.GetCabecalho(index:Integer):string;
begin
 result := TLinha(Objects[Index]).cabecalho[0];
end;


procedure TStringLinhas1.PutCabecalho(index:Integer;S : string);
begin
  TLinha(Objects[Index]).cabecalho[0] := S;
end; }

function TStringLinhas1.GetCabecalho(index,index2:Integer):string;
begin
  if (index2 > Fmaxindex) or (index > (Count-1)) then
 begin
    ElistError.CreateFmt('Index Fora Padroes',[ Index]);
    result := '';
 end
 else
   result := TLinha(Objects[Index]).cabecalho[index2];
end;


procedure TStringLinhas1.PutCabecalho(index,Index2:Integer;S : string);
begin
  if (index2 > Fmaxindex) or (index > (Count-1)) then exit;
  TLinha(Objects[Index]).cabecalho[index2] := S;
end;


function TStringLinhas1.GetFuncoes(index,index2:Integer):pointer;
begin
  if (index2 > Fmaxindex) or (index > (Count-1)) then
 begin
    ElistError.CreateFmt('Index Fora Padroes',[ Index]);
    result := nil;
 end
 else
   result := TLinha(Objects[Index]).oFuncoes[index2];
end;


procedure TStringLinhas1.PutFuncoes(index,Index2:Integer;S : pointer);
begin
  if (index2 > Fmaxindex) or (index > (Count-1)) then exit;
  TLinha(Objects[Index]).oFuncoes[index2] := S;
end;



function TStringLinhas1.GetoEdite(index,index2:Integer):TwinControl;
begin
 if (index2 > Fmaxindex) or (index > (Count-1)) then
 begin
    ElistError.CreateFmt('Index Fora Padroes',[ Index]);
    result := nil;
 end
 else
    result := TLinha(Objects[Index]).oEdite[index2];
end;

procedure TStringLinhas1.PutoEdite(index,index2:Integer; W : TWinControl);
begin
  if (index2 > Fmaxindex) or (index > (Count-1)) then exit;
  TLinha(Objects[Index]).oEdite[index2] := W;
end;

function TStringLinhas1.GetoParent(index,index2:Integer):TwinControl;
begin
 if (index2 > Fmaxindex) or (index > (Count-1)) then
 begin
    ElistError.CreateFmt('Index Fora Padroes',[ Index]);
    result := nil;
 end
 else
    result := TLinha(Objects[Index]).oParent[index2];
end;

procedure TStringLinhas1.PutoParent(index,index2:Integer; W : TWinControl);
begin
  if (index2 > Fmaxindex) or (index > (Count-1)) then exit;
  TLinha(Objects[Index]).oParent[index2] := W;
end;


function TStringLinhas1.GetMaxIndex:integer;
begin
  result := Fmaxindex;
end;

function TStringLinhas1.GetDado(index,index2:Integer):string;
begin
 if (index2 > Fmaxindex) or (index > (Count-1)) then
    result := ''
 else
    result := TLinha(Objects[Index]).Dado[index2];
end;


procedure TStringLinhas1.PutDado(index,index2:Integer; S : string);
begin
  if (index2 > Fmaxindex) or (index > (Count-1)) then exit;
  TLinha(Objects[Index]).Dado[index2] := S;
end;

function TStringLinhas1.GetVDado(index,index2:Integer):string;
begin
 if (index2 > Fmaxindex) or (index > (Count-1)) then
    result := ''
 else
    result := TLinha(Objects[Index]).VDado[index2];
end;


procedure TStringLinhas1.PutVDado(index,index2:Integer; S : string);
begin
  if (index2 > Fmaxindex) or (index > (Count-1)) then exit;
  TLinha(Objects[Index]).VDado[index2] := S;
end;








end.
