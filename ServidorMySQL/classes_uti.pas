unit classes_uti;

interface

uses AdoInt,AdoDb,DB,Classes,SysUtils,DBXJSON, funcoes_uti_servidor
{$IFDEF MLSA}
  ,funcoes_server;
 {$ELSE}
   ;
  {$ENDIF}

type
TClassModelo = class(TComponent)

 private
   diretoriobase:string;

   FAdoModelo : TAdoDataSet;
 public
 cliente : string;
 constructor Create(AOwner: TComponent);override;
 destructor Destroy; override;
 function Execute(odir:string):boolean;
 function ModeloProduto(tcod:string):string;
 function ModeloNatureza(tcod:string):string;
 function ModeloCultura(tcod: string): string;
 property Modelo:TAdoDataSet read FAdoModelo;
end;

TClassServico = class(TComponent)

 private
   diretoriobase:string;

   FAdoServico : TAdoDataSet;
 public
 cliente : string;
 constructor Create(AOwner: TComponent);override;
 destructor Destroy; override;
 function Execute(odir:string):boolean;
 function ServicoUnid(tcodser:string):string;
 function ServicoDesc(tcodser:string): string;
 property Servico:TAdoDataSet read FAdoServico;
end;

TClassPlantas = class(TComponent)

 private

   FAdoPlantas : TAdoDataSet;
 public
 diretoriobase:string;
 cliente : string;
 constructor Create(AOwner: TComponent);override;
 destructor Destroy; override;
 //function Execute(odir:string):boolean;
 function PegPlantas(tquadra,tcult:string):double;
 property Plantas:TAdoDataSet read FAdoPlantas;
end;
TClassAreas = class(TComponent)

 private

   FAdoAreas : TAdoDataSet;
 public
 diretoriobase:string;
 cliente : string;
 constructor Create(AOwner: TComponent);override;
 destructor Destroy; override;
 //function Execute(odir:string):boolean;
 function PegHectares(tquadra:string):double;
 property Areas:TAdoDataSet read FAdoAreas;

end;
TClassCaixas = class(TComponent)
 private
   FAdoCaixas : TAdoDataSet;
 public
 diretoriobase:string;
 cliente : string;
 constructor Create(AOwner: TComponent);override;
 destructor Destroy; override;
// function Execute(odir:string):boolean;
 function PegCaixas(tquadra:string;dtaponto,dtafim:tdate):double;

end;
TClassSetores = class(TComponent)
 private

   FAdoSetores : TAdoDataSet;
 public
 diretoriobase:string;
 cliente : string;
 constructor Create(AOwner: TComponent);override;
 destructor Destroy; override;
// function Execute(odir:string):boolean;
 function SetorAtualData(tgleba:string;tdata:TDateTime):string;

end;


{
function SetorAtualData(diretorio,tgleba:string;tdata:TDateTime):string;
var

str : string;
semana1,semana2:double;
begin
 str := 'SELECT cod,fim,inicio FRom GLEBAS '+
        'WHERE (COD = '''+tgleba+''') AND '+
              '(INICIO <= CTOD('''+Formatdatetime('mm/dd/yyyy',tdata) + ''') ) ORDER BY INICIO';


 Adosetores := AdoQuery(diretorio,str,'');
 with Adosetores do
 begin
    if active = false then active :=true;
    First;
    while not eof do
    begin
     if (not (FieldbyName('FIM').isNull)) then
      begin
        if (tdata >= FieldbyName('INICIO').asDateTime) and
            (tdata <= FieldbyName('FIM').asDateTime) then
        begin
            result := FieldbyName('SETOR').AsString;
             break;
        end;
      end
      else
      if (not (FieldbyName('INICIO').isNull)) and (FieldbyName('INICIO').asDateTime < tdata) then
      begin
          result := FieldbyName('SETOR').AsString;
           break;
      end;
      next;
    end;
 end;
// Adosetores.Destroy;
end;
}



implementation

{ TClassModelo }

constructor TClassModelo.Create(AOwner: TComponent);
begin
  inherited;
  FAdoModelo := TAdoDataSet.Create(self);
{$IFDEF MLSA}
    cliente:='C';
{$ELSE}
   cliente:='';
{$ENDIF}
end;

destructor TClassModelo.Destroy;
begin
  FAdoModelo.Destroy;
  inherited;
end;

function TClassModelo.Execute(odir: string): boolean;
var
str : string;
begin


{$IFDEF NCOMPACT}

  str :='SELECT  num, prod, tipo, cod, seq, modelo.DESC as descricao, cult '+
                ' FROM        modelo '+
                ' where (alltrim(modelo.DESC) <> '') AND ( ALLTRIM(NUM) <> '') ';
 {$ELSE}
  str :='SELECT  num, prod, tipo, cod, seq, modelo.DESCRI as descricao, cult '+
                ' FROM        modelo '+
                ' where (alltrim(modelo.DESCRI) <> '') AND ( ALLTRIM(NUM) <> '') ';
 {$ENDIF}

{$IFDEF MLSA}


  if (trim(cliente) <> '') then
  begin
      FAdoModelo := DevolveQuery(str,
          odir,'',FAdoModelo);
  end
  else
  begin
      FAdoModelo.ConnectionString := 'Provider=VFPOLEDB.1;Data Source ='+odir+';';
      FAdoModelo := AdoQueryLocal(FadoModelo,odir,str,'');
      FAdoModelo.Active := true;
  end;
{$ELSE}
      FAdoModelo.ConnectionString := 'Provider=VFPOLEDB.1;Data Source ='+odir+';';
      FAdoModelo := AdoQueryLocal(FadoModelo,odir,str,'');
      FAdoModelo.Active := true;
{$ENDIF}
end;

function TClassModelo.ModeloNatureza(tcod: string): string;
var
adodataset :TAdoDataSet;
begin
 // AdoDataSet := TAdoDataSet.Create(self);
//  AdoDataSet.Recordset := RetornaFiltroAdo( ' (NUM = ''' + tcod +''') ' +
   //        ' AND (COD ='''') ',FAdoModelo);
  FAdoModelo.Filter :=  ' (NUM = ''' + tcod +''') ' +
                               ' AND (COD ='''') ';
  FAdoModelo.Filtered := true;
  result := 'Sem Definição';
  with FAdoModelo do begin
      if not eof then
      begin
      if trim(FieldbyName('Tipo').asString) = 'I' then
       result := 'INVESTIMENTO '
    else if trim(FieldbyName('Tipo').asString) = 'M' then
       result := 'MANUT.INVEST.'
    else if trim(FieldbyName('Tipo').asString) = 'C' then
       result := 'CUSTEIO      '
    else if trim(FieldbyName('Tipo').asString) = 'R' then
       result := 'RECEITA      '
    else if trim(FieldbyName('Tipo').asString) = 'T' then
       result := 'TRANSFERENCIA'
    else   if trim(FieldbyName('Tipo').asString) = 'P' then
       result := 'CUST.PARCEIRO'
    else   if trim(FieldbyName('Tipo').asString) = 'O' then
       result := 'CUST.OUTORGAN'

    else if trim(FieldbyName('Tipo').asString) = '' then
       result := 'Sem Definição';
     end;
 end;
 FAdoModelo.Filtered := false;
// AdoDataSet.Destroy;
end;

function TClassModelo.ModeloProduto(tcod: string): string;
//var
//adodataset :TAdoDataSet;
begin
  //AdoDataSet := TAdoDataSet.Create(self);
//  AdoDataSet.Recordset := RetornaFiltroAdo( ' (NUM = ''' + tcod +''') ' +
  //         ' AND (COD ='''') ',FAdoModelo);
  FAdoModelo.Filter :=  ' (NUM = ''' + tcod +''') ' +
           ' AND (COD ='''') ';
 FAdoModelo.Filtered := true;

  result := '';

  with FAdoModelo do begin
      if not eof then
      begin
          result := FieldbyName('CULT').asString;
      end;
 end;
 FAdoModelo.Filtered := false;

end;
function TClassModelo.ModeloCultura(tcod: string): string;
//var
//adodataset :TAdoDataSet;
begin

   FAdoModelo.Filter :=  ' (NUM = ''' + tcod +''') ' +
           ' AND (COD ='''') ';
 FAdoModelo.Filtered := true;

  result := '';

  with FAdoModelo do begin
      if not eof then
      begin
          result := FieldbyName('PROD').asString;
      end;
 end;
 FAdoModelo.Filtered := false;
end;



{ TClassServico }

constructor TClassServico.Create(AOwner: TComponent);
begin
  inherited;
    FAdoServico := TAdoDataSet.Create(self);
{$IFDEF MLSA}
    cliente:='C';
{$ELSE}
   cliente:='';
{$ENDIF}
end;

destructor TClassServico.Destroy;
begin
  FAdoServico.Destroy;
  inherited;
end;

function TClassServico.Execute(odir: string): boolean;
begin
{$IFDEF MLSA}

  if (trim(cliente) <> '') then
  begin
      Fadoservico := DevolveQuery('SELECT  * '+
                ' FROM   SERVIC',
          odir,'',FAdoservico);

  end
  else
  begin
      Fadoservico.ConnectionString := 'Provider=VFPOLEDB.1;Data Source ='+odir+';';
        Fadoservico.CommandText :='SELECT  * '+
                ' FROM   SERVIC';

      FAdoServico := AdoQueryLocal(FadoServico,odir,Fadoservico.CommandText,'');
      //FAdoServico.Active := true;
  end;
{$ELSE}
   Fadoservico.ConnectionString := 'Provider=VFPOLEDB.1;Data Source ='+odir+';';
        Fadoservico.CommandText :='SELECT  * '+
                ' FROM   SERVIC';

      FAdoServico := AdoQueryLocal(FadoServico,odir,Fadoservico.CommandText,'');
     // FAdoServico.Active := true;
{$ENDIF}

end;

function TClassServico.ServicoUnid(tcodser:string): string;
//var
//adodataset :TAdoDataSet;
begin
  //AdoDataSet := TAdoDataSet.Create(self);
 // AdoDataSet.Recordset := RetornaFiltroAdo( ' COD = ''' + tcodser +''' '
   //        ,FAdoServico);
  FAdoServico.Filter :=  ' COD = ''' + tcodser +''' ';
  FAdoServico.Filtered := true;
  result := '';

  with FAdoServico do begin
      if not eof then
      begin
          result := FieldbyName('UNID').asString;
      end;
 end;
 FAdoServico.Filtered := false;

end;

function TClassServico.ServicoDesc(tcodser:string): string;
//var
//adodataset :TAdoDataSet;
begin
  FAdoServico.Filter :=  ' COD = ''' + tcodser +''' ';
  FAdoServico.Filtered := true;

  result := '';

  with FAdoServico do begin
      if not eof then
      begin
          result := FieldbyName('DESCRI').asString;
      end;
 end;
 FAdoServico.Filtered := false;
// AdoDataSet.Destroy;

end;




{ TClassPlantas }

constructor TClassPlantas.Create(AOwner: TComponent);
begin
  inherited;
  FAdoplantas := TAdoDataSet.Create(self);
{$IFDEF MLSA}
    cliente:='C';
{$ELSE}
   cliente:='';
{$ENDIF}

end;

destructor TClassPlantas.Destroy;
begin
  FAdoplantas.Destroy;
  inherited;
end;


function TClassPlantas.PegPlantas(tquadra, tcult: string): double;
var

str : string;
begin
 str := 'SELECT QUA,cultura,tipomov,quant FRom PLANTIO '+
        'WHERE (QUA = '''+tquadra+''') AND (CULTURA = '''+tcult+'''  )';
// Fadoplantas := AdoQuery(Fadoplantas,diretoriobase,str,'');
{$IFDEF MLSA}
  if (trim(cliente) <> '') then
  begin
     Fadoplantas := DevolveQuery(str,
          diretoriobase,'',Fadoplantas);

  end
  else
  begin
      Fadoplantas.ConnectionString := 'Provider=VFPOLEDB.1;Data Source ='+diretoriobase+';';
        Fadoplantas.CommandText := str;

      Fadoplantas := AdoQueryLocal(FadoPlantas,diretoriobase,str,'');
      Fadoplantas.Active := true;
  end;
{$ELSE }
      Fadoplantas.ConnectionString := 'Provider=VFPOLEDB.1;Data Source ='+diretoriobase+';';
        Fadoplantas.CommandText := str;

      Fadoplantas := AdoQueryLocal(FadoPlantas,diretoriobase,str,'');
      Fadoplantas.Active := true;
{$ENDIF}

 result := 0;
 with FAdoplantas do
 begin
    if active = false then active :=true;
    First;
    while not eof
    do
    begin
       if FieldbyName('TIPOMOV').asString = 'S' then
          result := result - fieldbyName('QUANT').asFloat
       else
          result := result + fieldbyName('QUANT').asFloat;
        next;
    end;
 end;

end;






{ TClassAreas }

constructor TClassAreas.Create(AOwner: TComponent);
begin
  inherited;
  FAdoareas := TAdoDataSet.Create(self);
{$IFDEF MLSA}
    cliente:='C';
{$ELSE}
   cliente:='';
{$ENDIF}


end;

destructor TClassAreas.Destroy;
begin
  FAdoareas.Destroy;
  inherited;
end;

{function TClassAreas.Execute(odir: string): boolean;
begin
//
end;
 }
function TClassAreas.PegHectares(tquadra: string): double;
var
str : string;
begin
 str := 'SELECT * FRom AREAS '+
        'WHERE (QUA = '''+tquadra+''')';
// FAdoareas := AdoQuery(FadoAreas,diretoriobase,str,'');
 //FAdoareas := DevolveQuery(str,diretoriobase,'',FadoAreas);
 {$IFDEF MLSA}
  if (trim(cliente) <> '') then
  begin
     Fadoareas := DevolveQuery(str,
          diretoriobase,'',Fadoareas);

  end
  else
  begin
      Fadoareas.ConnectionString := 'Provider=VFPOLEDB.1;Data Source ='+diretoriobase+';';
        Fadoareas.CommandText := str;

      Fadoareas := AdoQueryLocal(Fadoareas,diretoriobase,str,'');
      Fadoareas.Active := true;
  end;
{$ELSE}
     Fadoareas.ConnectionString := 'Provider=VFPOLEDB.1;Data Source ='+diretoriobase+';';
        Fadoareas.CommandText := str;

      Fadoareas := AdoQueryLocal(Fadoareas,diretoriobase,str,'');
      Fadoareas.Active := true;
{$ENDIF}

 result := 0;
 with FAdoareas do
 begin
   // if active = false then active :=true;
    First;
    if not eof then
    begin
        result := ((fieldbyname('HA').asFloat*10000) + (fieldbyname('AIR').asFloat*100)
         +  fieldbyname('CENT').asFloat)/10000;
     end;
 end;

end;

{ TClassCaixas }

constructor TClassCaixas.Create(AOwner: TComponent);
begin
  inherited;
  FAdoCaixas:=TadoDataSet.Create(self);
  {$IFDEF MLSA}
    cliente:='C';
{$ELSE}
   cliente:='';
{$ENDIF}

end;

destructor TClassCaixas.Destroy;
begin
  FAdoCaixas.Destroy;
  inherited;
end;


function TClassCaixas.PegCaixas(tquadra: string; dtaponto,
  dtafim: tdate): double;
var
str : string;
semana1,semana2:double;
begin
 str := 'SELECT QUA,DATAE,NQUANT FRom PRODUTO '+
        'WHERE (QUA = '''+tquadra+''') AND '+
              '(DATA >= CTOD('''+Formatdatetime('mm/dd/yyyy',dtaponto-2) +
                 ''') ) AND (DATA <= CTOD('''+Formatdatetime('mm/dd/yyyy',dtafim+15) +''') ) ';

// FAdocaixas := AdoQuery(FAdocaixas,diretoriobase,str,'');
 //FAdocaixas := DevolveQuery(str,diretoriobase,'',FAdocaixas);
 {$IFDEF MLSA}
   if (trim(cliente) <> '') then
  begin
     Fadocaixas := DevolveQuery(str,
          diretoriobase,'',Fadocaixas);

  end
  else
  begin
      Fadocaixas.ConnectionString := 'Provider=VFPOLEDB.1;Data Source ='+diretoriobase+';';
        Fadocaixas.CommandText := str;

      Fadocaixas := AdoQueryLocal(Fadocaixas,diretoriobase,str,'');
      Fadocaixas.Active := true;
  end;
 {$ELSE}
     Fadocaixas.ConnectionString := 'Provider=VFPOLEDB.1;Data Source ='+diretoriobase+';';
        Fadocaixas.CommandText := str;

      Fadocaixas := AdoQueryLocal(Fadocaixas,diretoriobase,str,'');
      Fadocaixas.Active := true;
 {$ENDIF}
 semana1 := 0;
 semana2 := 0;
 result := 0;
 with FAdocaixas do
 begin
    if active = false then active :=true;
    First;
    while not eof do
    begin
      if (fieldbyname('DATA').AsDateTime > dtafim+7)  then
         semana2 := semana2 + fieldbyname('NQUANT').asfloat
      else
      begin
         semana1  := semana1 + fieldbyname('NQUANT').asfloat;
         semana2  := semana2 + fieldbyname('NQUANT').asfloat;
      end;
      next;
    end;
 end;
 if (semana1 = 0) then
     result := semana2
 else
    result := semana1;
end;



{ TClassSetores }

constructor TClassSetores.Create(AOwner: TComponent);
begin
  inherited;
  FAdosetores := TadoDataSet.Create(self);
{$IFDEF MLSA}
    cliente:='C';
{$ELSE}
   cliente:='';
{$ENDIF}


end;

destructor TClassSetores.Destroy;
begin
  FAdosetores.Destroy;
  inherited;
end;


function TClassSetores.SetorAtualData(tgleba: string;
  tdata: TDateTime): string;
var

str : string;
semana1,semana2:double;
begin
{ str := 'SELECT cod,fim,inicio FRom GLEBAS '+
        'WHERE (COD = '''+tgleba+''') AND '+
              '(INICIO <= CTOD('''+Formatdatetime('mm/dd/yyyy',tdata) + ''') ) ORDER BY INICIO';


 FAdosetores := AdoQuery(FAdosetores,diretoriobase,str,'');
 with FAdosetores do
 begin
    if active = false then active :=true;
    First;
    while not eof do
    begin
     if (not (FieldbyName('FIM').isNull)) then
      begin
        if (tdata >= FieldbyName('INICIO').asDateTime) and
            (tdata <= FieldbyName('FIM').asDateTime) then
        begin
            result := FieldbyName('SETOR').AsString;
             break;
        end;
      end
      else
      if (not (FieldbyName('INICIO').isNull)) and (FieldbyName('INICIO').asDateTime < tdata) then
      begin
          result := FieldbyName('SETOR').AsString;
           break;
      end;
      next;
    end;
 end;
// Adosetores.Destroy;

 }
result := copy(tgleba,1,2);
end;

end.

