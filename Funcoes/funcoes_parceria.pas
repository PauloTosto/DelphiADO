unit funcoes_parceria;

interface

uses DBXJSON, MetodoExposto, System.SysUtils, AdoParsePt, ADODB, DB, stdctrls,
  ADOint, Dialogs,
  funcoes_uti, variants, Classes, funcoes_server, funcoes_conversao;

type
  TDadosParceiro = class(TObject)

    public
      tblPrgArea: TAdoDataSet;
      codParc: string;
      nContra: string;
      Gleba: string;
      inicio: tdate;
      fim: tdate;
      NomeParceiro:String;
      Produto : string;
      EParceiro: boolean;
      constructor create();
      function VerifiqueParceria(tqua, tgleba, tprod: string; tdata: tdate):Boolean;

  end;

  // estavam na funcoes.pas
function ProximoContrato(oTable: TDataSet; quantos: cardinal): string;
function ProximoSubCod(oTable: TDataSet; quantos: cardinal): string;
function GlebacomContrato(tgleba: string; inicio, fim: TDateTime): string;
function Plantacoes(tcod: string): TStringList;
function Incra(tcod:string):string;
function DadosParceiro(tcod, tprod: string; tdata: tdate): TStringList;
function ParceiroPelaGleba(tgleba:string;tdata:TDate):string;

implementation

uses u_dmadofinan;

function DadosParceiro(tcod, tprod: string; tdata: tdate): TStringList;
VAR
  // bMark : TBytes;
  tblPrgArea: TAdoDataSet;
begin
  { codParc      :='';
    nContra      :='';
    Gleba        :='';
    inicio       := 0;
    fim          := 0;
    EParceiro :=  false; }
  result := TStringList.create;
  tblPrgArea := TAdoDataSet.create(nil);
  if (tprod <> '') then

    tblPrgArea := DevolveQuery
      ('SELECT prgarea.inicio,prgarea.FIM,prgarea.QUA,PARCEIRO.nome FROM prgarea,parceiro where '
      + ' (parceiro.cod = prgarea.cod) AND ' + '(prgarea.GLEBA = ''' + tcod +
      ''') AND ' + '(PROD = ''' + tprod + ''') AND ' + '(DTOS(INICIO) <= ''' +
      formatdatetime('yyyymmdd', tdata) + ''') AND ' + '(DTOS(FIM) >= ''' +
      formatdatetime('yyyymmdd', tdata) + ''') ORDER BY prgarea.GLEBA,PROD',
      dmadofinan.PATH_TRABALHO, '', tblPrgArea)
  else
    tblPrgArea := DevolveQuery
      ('SELECT prgarea.inicio,prgarea.FIM,prgarea.QUA,PARCEIRO.nome FROM prgarea,parceiro where '
      + ' (parceiro.cod = prgarea.cod) AND ' + '(prgarea.GLEBA = ''' + tcod +
      ''') AND ' + '(DTOS(INICIO) <= ''' + formatdatetime('yyyymmdd', tdata) +
      ''') AND ' + '(DTOS(FIM) >= ''' + formatdatetime('yyyymmdd', tdata) +
      ''') ORDER BY prgarea.GLEBA,PROD', dmadofinan.PATH_TRABALHO, '',
      tblPrgArea);

  try
    with tblPrgArea do
      begin
        first;
        while (not eof) do
          begin
            if (tdata >= FieldbyName('INICIO').asDateTime) and
              (tdata <= FieldbyName('FIM').asDateTime) then
              begin
                if result.Count < 1 then
                  begin
                    result.Add(FieldbyName('NOME').AsString);
                    result.Add(formatdatetime('dd/mm/yyyy',
                      FieldbyName('INICIO').asDateTime));
                    result.Add(formatdatetime('dd/mm/yyyy',
                      FieldbyName('FIM').asDateTime));
                  end;
                result.Add(FieldbyName('QUA').AsString);
                // break;
              end;
            next;

          end;
      end;
  except
    ShowMessage('Erro de acesso Tabela:tlbPrgArea');
    raise;
  end;
  tblPrgArea.Destroy;

end;

{ TDadosParceiro }

constructor TDadosParceiro.create();
var
  //
  bMark: TBytes;

 // adoCOntrato: TAdoDataSet;
begin
  codParc := '';
  nContra := '';
  Gleba := '';
  inicio := 0;
  fim := 0;
  NomeParceiro := 'Sem Parceiro';
  EParceiro := false;
  tblPrgArea := TAdoDataSet.create(nil);

 try
  // dmadofinan.AtualQuery('PESQUISAPARCEIRO');
   tblPrgArea := //dmadofinan.QrPesquisaParceiro;
   DevolveQuery('SELECT prgarea.*,parceiro.NOME FROM prgarea,PARCEIRO ' +
   ' WHERE prgarea.cod = parceiro.cod  ',dmadofinan.PATH_TRABALHO,'',tblPrgArea);

  except
    ShowMessage('Erro de acesso Tabela:tlbPrgArea');
    raise;
  end;
end;


function TDadosParceiro.VerifiqueParceria(tqua, tgleba, tprod: string; tdata: tdate):Boolean;
var
str : string;
begin
  codParc := '';
  nContra := '';
  Gleba := '';
  inicio := 0;
  fim := 0;
  NomeParceiro := 'Sem Parceiro';
  EParceiro := false;

  if  tprod <> '' then

     str  :=  '(GLEBA = ''' +  tgleba + ''') AND ' + '(PROD = ''' + tprod + ''') '
  else
     str  :=  '(GLEBA = ''' +  tgleba + ''') ';
   str := str + ' AND (INICIO <= #' +
    FormatDateTime('dd/mm/yyyy', PrimeiroDiaMes(tdata)) + '#)' +
    ' AND (FIM >= #' + FormatDateTime('dd/mm/yyyy',
     tdata) + '#)';


  try
    with tblPrgArea do
      begin
        Filter := str;
        Filtered := true;
        if RecordCount > 0  then
         while (not eof) do
          begin
            if (trim(FieldbyName('QUA').asString) = '') or
              (FieldbyName('QUA').AsString = tqua) then
              begin
                if (trunc(tdata) >= trunc(FieldbyName('INICIO').asDateTime)) and
                  (trunc(tdata) <= trunc(FieldbyName('FIM').asDateTime)) then
                  begin
                    EParceiro := true;
                    produto := FieldbyName('PROD').AsString;
                    codParc := FieldbyName('COD').AsString;
                    nContra := FieldbyName('NCONTRA').AsString;
                    inicio := FieldbyName('INICIO').asDateTime;
                    fim := FieldbyName('FIM').asDateTime;
                    NomeParceiro :=  FieldByName('NOME').AsString;
                    Gleba := FieldbyName('GLEBA').AsString;
                    if (trim(codParc) = '') or (trim(nContra) = '') then
                        EParceiro := false;

                    break;
                  end;
              end;
            next;
          end;
      end;
  except
    ShowMessage('Erro de acesso Tabela:tlbPrgArea');
    raise;
  end;
  if not EParceiro then
     NomeParceiro := 'Sem Parceiro';

  result := EParceiro;
end;



{
function Ver_Parceria(tqua,tgleba,tprod:string;tdata:TDate):Boolean;
var
tactive : boolean;
tindex : string;
bMark : TBookMark;
begin
 result := false;
 try

    with dmTrab.tblPrgArea do
    begin
       tactive := active;
       tindex := IndexName;
       if active = false then active := true;
       bMArk := GetBookMark;
       IndexName := 'IPRG2';
       IndexDefs.Update;
       SetKey;
       FieldbyName('GLEBA').AsString := tgleba;
       FieldbyName('PROD').AsString := tprod;
       GoToNearest;
       while (not eof) and (FieldbyName('GLEBA').AsString = tgleba)
         and (FieldbyName('PROD').AsString = tprod)   do
       begin
          if (fieldbyName('QUA').isNull) or
              (fieldbyName('QUA').asString = tqua) then
          begin
            if (trunc(tdata) >= trunc(FieldbyName('INICIO').asDateTime)) and
                (trunc(tdata) <= trunc(FieldbyName('FIM').asDateTime)) then
             begin
               result := true;
               break;
             end;
          end;
         next;
       end;
       if tindex <> 'IPRG2' then
       begin
          IndexName := tindex;
          IndexDefs.Update;
       end;
       GotoBookMark(bMark);
       FreeBookMark(bMark);
       active := tactive;
    end;

 except
    ShowMessage('Erro de acesso Tabela:tlbPrgArea');
    raise;

 end;

end;
}











function Plantacoes(tcod: string): TStringList;
var
  oplantio, oquadra: TAdoDataSet;
  tqua: string;
  ind1, ind2: Integer;
  oList: TList;
  tsoma: Integer;
begin
  oplantio := TAdoDataSet.create(nil);

  oquadra := TAdoDataSet.create(nil);

  oquadra := DevolveQuery('SELECT * FROM QUADRAS WHERE GLEBA = ''' + tcod +
    ''' ' + ' AND ALLTRIM(DTOS(FIM)) = '''' ', dmadofinan.PATH_TRABALHO,
    '', oquadra);
  oplantio := DevolveQuery
    ('SELECT Plantio.*,cultura.DESCRI,CULTURA.INICIO_PRO  FROM PLANTIO,CULTURA '
    + ' WHERE (PLANTIO.CULTURA = CULTURA.COD)   ', dmadofinan.PATH_TRABALHO, '',
    oplantio);

  with oquadra do
    begin
      while (not eof) do
        begin
          tqua := FieldbyName('QUA').AsString;
          oplantio.Filter := 'QUA = ''' + tqua + '''';
          oplantio.Filtered := true;
          while (not eof) and (FieldbyName('QUA').AsString = tqua) do
            begin
              ind1 := result.Indexof(oplantio.FieldbyName('DESCRI').AsString);
              if (ind1 = -1) then
                begin
                  oList := TList.create;
                  oList.Add(pointer(0));
                  oList.Add(pointer(0));
                  ind1 := result.AddObject(oplantio.FieldbyName('DESCRI')
                    .AsString, TObject(oList));
                end;
              if Idade(FieldbyName('DATA_PLANT').asDateTime, Date) >=
                oplantio.FieldbyName('INICIO_PRO').AsFloat then
                ind2 := 0
              else
                ind2 := 1;
              tsoma := Integer(TList(result.Objects[ind1]).Items[ind2]);
              if FieldbyName('TIPOMOV').AsString = 'E' then
                tsoma := tsoma + FieldbyName('QUANT').AsInteger
              else
                tsoma := tsoma - FieldbyName('QUANT').AsInteger;
              TList(result.Objects[ind1]).Items[ind2] := pointer(tsoma);
              next;
            end;
          next;
        end;
    end;
  oplantio.Free;
  oquadra.Free;
end;

function ProximoContrato(oTable: TDataSet; quantos: cardinal): string;
var
  tcod: string;
  tcontra: string;
  opesquisa: TAdoDataSet;
  tnum: Integer;
begin
  tcod := oTable.FieldbyName('COD').AsString;
  opesquisa := TAdoDataSet.create(nil);

  opesquisa := DevolveQuery
    ('SELECT MAX(NCONTRA) as maxcontra FROM CONTRATO WHERE' + ' COD = ''' + tcod
    + '''', dmadofinan.PATH_TRABALHO, '', opesquisa);
  tcontra := '0';

  if opesquisa.RecordCount > 0 then
    tcontra := opesquisa.FieldbyName('maxcontra').AsString;
  if (tcontra = '') then
      tcontra := '0';

  if strlen(pchar(tcontra)) > (quantos - 1) then
    delete(tcontra, quantos, 1);
  tnum := NumeroValido(tcontra, quantos);
  result := inttostr(tnum + 1);
  while strlen(pchar(result)) < (quantos - 1) do
    result := ' ' + result;
  result := result + ' ';
  opesquisa.Free;
end;

function ProximoSubCod(oTable: TDataSet; quantos: cardinal): string;
var
  tcod: string;
  tcontra: string;
  opesquisa: TAdoDataSet;
  tnum: Integer;
begin
  tcod := oTable.FieldbyName('COD').AsString;
  opesquisa := TAdoDataSet.create(nil);

  opesquisa := DevolveQuery('SELECT MAX(SUBCOD) as maxsubcod FROM FAMILIA WHERE'
    + ' COD = ''' + tcod + '''', dmadofinan.PATH_TRABALHO, '', opesquisa);
  tcontra := '0';

  if opesquisa.RecordCount > 0 then
    tcontra := opesquisa.FieldbyName('maxsubcod').AsString;
  if (tcontra = '') then
      tcontra := '0';
  if strlen(pchar(tcontra)) > (quantos - 1) then
    delete(tcontra, quantos, 1);
  tnum := NumeroValido(tcontra, quantos);
  result := inttostr(tnum + 1);
  while strlen(pchar(result)) < (quantos - 1) do
    result := ' ' + result;

  opesquisa.Free;

end;

function GlebacomContrato(tgleba: string; inicio, fim: TDateTime): string;
var
  opesquisa: TAdoDataSet;
begin
  result := ''; // devolve o código do Parceiro que tem aquele contrato
  opesquisa := TAdoDataSet.create(nil);
  opesquisa := DevolveQuery('Select inicio,fim,gleba,cod from COntrato where' +
    ' GLEBA = ''' + tgleba + '''', dmadofinan.PATH_TRABALHO, '', opesquisa);

  try
    while not opesquisa.eof do
      begin
        if (not opesquisa.FieldbyName('INICIO').isNull) and
          (not opesquisa.FieldbyName('FIM').isNull) then
          begin
            if ((inicio >= opesquisa.FieldbyName('INICIO').asDateTime) and
              (inicio <= opesquisa.FieldbyName('FIM').asDateTime)) or
              ((fim >= opesquisa.FieldbyName('INICIO').asDateTime) and
              (fim <= opesquisa.FieldbyName('FIM').asDateTime)) then
              result := opesquisa.FieldbyName('COD').AsString;
          end;
        opesquisa.next;
      end;
  finally
    opesquisa.Free;
  end;

end;

function Incra(tcod:string):string;
var
oPesq : TAdoDataSet;
begin
result := '';
oPesq := TAdoDataSet.Create(nil);
oPesq := DevolveQuery('SELECT * FROM LIVRO WHERE COD = '''+tcod+'''',dmadofinan.PATH_ESCRITOR,'',oPesq);
with oPesq do
begin
  if RecordCOunt > 0  then
      result := FieldbyName('INCRA').AsString ;
end;

end;

function ParceiroPelaGleba(tgleba:string;tdata:TDate):string;
var
otable : TAdoDataSet;
str : string;
begin
 result := '';
 oTable := TAdoDataSet.Create(nil);
 try
    str := 'SELECT CONTRATO.COD,PARCEIRO.NOME as NOME FROM CONTRATO,PARCEIRO WHERE (CONTRATO.COD = PARCEIRO.COD) AND '+
       '(CONTRATO.GLEBA = '''+tgleba+ ''')  AND '+
         ' (CONTRATO.INICIO <= CTOD('''+FormatDateTime('mm/dd/yyyy',tdata)+''') ) AND '+
         ' (CONTRATO.FIM >= CTOD('''+FormatDateTime('mm/dd/yyyy',tdata)+''') ) ';
    oTable := DEvolveQuery(str,dmadofinan.PATH_TRABALHO,'',oTable);
    if (oTable.RecordCount > 0) then
       result := oTable.FieldByName('NOME').AsString;
 finally

 end;
 if result = '' then begin
    result := 'Sem Parceiro ';
    exit;
 end;


end;






end.
