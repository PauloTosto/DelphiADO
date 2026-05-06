unit U_DmAdo;

interface

uses
  SysUtils, DBTables,Classes, DB, ADODB, Forms, Data.DBXMySQL, Data.SqlExpr;//

type
  TDMADO = class(TDataModule)
    ConexaoTrabalho: TADOConnection;
    ConexaoCampo: TADOConnection;
    ConexaoEscritorio: TADOConnection;
    ConexaoPastaTemporaria: TADOConnection;
    procedure DataModuleCreate(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;
  Function Reconstrua_ADODataSource(tblDiretori:TTable):Boolean;
var
  DMADO: TDMADO;

implementation

{$R *.dfm}

procedure TDMADO.DataModuleCreate(Sender: TObject);
begin
//if (ConexaoEstoque.Connected = true) then
 //   ConexaoEstoque.Connected := false;

//if (SqlConnection1.Connected = false) then
  //  SqlConnection1.Connected := true;


if (ConexaoEscritorio.Connected = true) then
    ConexaoEscritorio.Connected := false;
if (ConexaoTrabalho.Connected = true) then
    ConexaoTrabalho.Connected := false;


//ConexaoEstoque.ConnectionString := 'Provider=VFPOLEDB.1;Data Source=C:\novo\estoque';
// esta conexão estará sempre neste diretorio para os clientes.. é a pasta local de apoio
//ConexaoPastaTemporaria.ConnectionString := 'Provider=VFPOLEDB.1;Data Source=\novosis';

//ConexaoTrabalho.ConnectionString := 'Provider=VFPOLEDB.1;Data Source=C:\novo\trabalho';

//if (ConexaoEstoque.Connected = true) then
    //ConexaoEstoque.Connected := false;


end;

Function Reconstrua_ADODataSource(tblDiretori:TTable):Boolean;
begin
DMADO.ConexaoEscritorio.Connected := false;
DMADO.ConexaoTrabalho.Connected := false;
DMADO.ConexaoCampo.Connected := false;
//DMADO.ConexaoCampo.

with tblDiretori do begin
active := true;
First;
  while not eof do
  begin
    if (FieldByName('SISTEMA').asString = 'CONTABIL') then
    begin
       next;
       continue;
    end;
    if (FieldByName('SISTEMA').asString = 'FINAN') then
    begin
       DMADO.ConexaoEscritorio.ConnectionString := 'Provider=VFPOLEDB.1;Data Source='+FieldByName('CAMINHO').asString;
    end
    else
  //  if (FieldByName('SISTEMA').asString = 'ESTOQUE') then
  //  begin
   //    DMADO.ConexaoEstoque.ConnectionString := 'Provider=VFPOLEDB.1;Data Source='+FieldByName('CAMINHO').asString;
   // end
    //else
    if (FieldByName('SISTEMA').asString = 'PATRIMONIO') then
    begin
       DMADO.ConexaoCampo.ConnectionString := 'Provider=VFPOLEDB.1;Data Source='+FieldByName('CAMINHO').asString;
    end
    else
    if (FieldByName('SISTEMA').asString = 'TRABALHO') then
    begin
       DMADO.ConexaoTrabalho.ConnectionString := 'Provider=VFPOLEDB.1;Data Source='+FieldByName('CAMINHO').asString;
    end;
    next;
  end;
  First;
end;
end;



end.
