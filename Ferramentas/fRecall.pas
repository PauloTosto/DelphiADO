unit fRecall;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs,
  adodb,  DB, funcoes_server, funcoes_uti,
   oledb,  DBXJSON, Vcl.StdCtrls,ntableado,funcoes_edite, Vcl.Grids,
  Vcl.DBGrids, Vcl.ExtCtrls,class_MultiDBComboBox;

type
  TFrmRecall = class(TForm)
    Button1: TButton;
    Edit1: TEdit;
    Edit2: TEdit;
    Label1: TLabel;
    Label2: TLabel;
    Panel1: TPanel;
    DBGrid1: TDBGrid;
    Button2: TButton;
    DataSource1: TDataSource;
    Button3: TButton;
    procedure Button1Click(Sender: TObject);
    procedure Button2Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure Button3Click(Sender: TObject);
  private
    { Private declarations }
    ofiltro : TAdoFiltroEspecial;
    oedite : TArmeEdicao;
  public
    { Public declarations }
    diretoriomapeado : string;
  end;

var
  FrmRecall: TFrmRecall;

implementation

uses u_dmadofinan;
{$R *.dfm}

procedure TFrmRecall.Button1Click(Sender: TObject);
var
i: integer;
  str,str2, str1, strtabela, caminho: string;
  AdoCommand: TAdoCommand;
  AdoConnection: TadoConnection;
  tabelatemp: string;
  adostruct: TADODataSet;
  nometabelacdx: string;
  str_extendido: string;
  prefixorenomeado: string;
  nometabela : string;
  recordnum:string;
begin



  adostruct := TADODataSet.Create(nil);
 { str:= 'Select produto.Setor ,produto.Gleba ,produto.Qua,  SUM(iif( (datap>=ctod(''4/1/2014'')) and (datap =< ctod(''1/17/2015'') ) , (quant_fr + quant_ri + quant_pa), 0)) AS totProd1 ,';
  str1 := ' SUM(iif( (datap>=ctod(''4/1/2013'')) and (datap =< ctod(''1/17/2014'') ) , (quant_fr + quant_ri + quant_pa), 0)) AS totProd2 ,  SUM(iif( (datap>=ctod(''4/1/2012'')) and (datap =< ctod(''1/17/2013'') ) , ';
  str2 := ' (quant_fr + quant_ri + quant_pa), 0)) AS totProd3   FROM Produto    where (PROD = ''  1'') and ( DATAP BETWEEN ctod(''4/1/2012'') and ctod(''1/17/2015'') )  group by produto.setor,produto.Gleba,produto.Qua order by produto.setor,produto.qua';
  adostruct := DevolveQuery(str+str1+ str2,
   dmadofinan.PATH_ESCRITOR,'',adostruct);
  }

  nometabela := edit1.Text;
  recordnum :=  edit2.Text;
  if copy(diretoriomapeado, length(diretoriomapeado) - 1, 1) <> '\' then
    diretoriomapeado := diretoriomapeado + '\';
  caminho := diretoriomapeado;

  // faça a conexão
  AdoConnection := TadoConnection.Create(nil);
  AdoConnection.LoginPrompt := false;

  AdoConnection.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
    caminho + ';Collating Sequence=machine';
  AdoConnection.Open();

  // use a tabela
  // copie a estrutura
  // modifique a tabelaestrutura
  // feche as tabelas
  AdoCommand := TAdoCommand.Create(nil);
  AdoCommand.Connection := AdoConnection;
  AdoCommand.CommandType := cmdText;
  str_extendido := '';

  // for i := 0 to str_altera_fields.Count -1  do
  // str_extendido := str_extendido + '[' + str_altera_fields[i] + ']+CHR(13)+CHR(10)+';

  str := 'execscript([USE ' + trim(nometabela) + ']+CHR(13)+CHR(10)+' +
    '[RECALL RECORD '+trim(recordnum)+']+CHR(13)+CHR(10)+' +
  // str_extendido+
  // '[' + str_altera_fields + ']+CHR(13)+CHR(10)+ ' +
    '[CLOSE TABLES]+CHR(13)+CHR(10) )';

  AdoCommand.CommandText := str;
  try
    try
      AdoCommand.Execute;

      AdoConnection.Close;
      // delete as tabelas STR+nometabela, BK+nometabela
      // renomei a tabela original para R_+NomeTabela

    except
      ShowMessage('ERRO DE RECURSAO')
    end;

  finally
    AdoCommand.Destroy;

  end;

end;

procedure TFrmRecall.Button2Click(Sender: TObject);
var
adotabela : TadoDAtaSet;
oSetGleQua :TMulti_SetGleQua;
oModServico : TMulti_ModeloServico;
begin
adotabela := TadoDAtaSet.Create(self);
adotabela := DevolveQuery('SELECT * FROM movest where data > CTOD(''01/01/2015'')order by data',
               dmadofinan.PATH_TRABALHO,'',adotabela);
ofiltro := TAdoFiltroEspecial.Create(self);
with oFiltro do
begin
  otable :=adotabela;
  DBGrid := DBGRID1;
  DAtaSource1.DAtaset := otable;
end;

 with ofiltro do
    begin
      Campos.Add('SETOR');
      Campos.Cabecalho[Campos.Count-1] := 'Setor Destinado';

      Campos.Add('GLEBA');
      Campos.Cabecalho[Campos.Count-1] := 'Centro';

      Campos.Add('QUADRA');
      Campos.Cabecalho[Campos.Count-1] := 'Quadra';

      Campos.Add('NUM_MOD');
      Campos.Cabecalho[Campos.Count-1] := 'Modelo';

      Campos.Add('CODSER');
      Campos.Cabecalho[Campos.Count-1] := 'Servico';

    end;

oFiltro.ConfigureDBGrid;
DBGRID1.DataSource := DataSource1;

oSetGleQua :=TMulti_SetGleQua.Create(self,DAtaSource1,'SETOR','GLEBA','QUADRA');
oModServico := TMulti_ModeloServico.Create(self,DAtaSource1,'NUM_MOD','CODSER');

 with oEdite do
    begin
      clear;
      Add('');

      Cabecalho[Count - 1, 0] := DBGrid1.Columns[0].Title.Caption;
      OEdite[Count - 1, 0] := oSetGleQua.dbcbsetor;

      Cabecalho[Count - 1, 1] := DBGrid1.Columns[1].Title.Caption;
      OEdite[Count - 1, 1] := oSetGleQua.dbcbGleba;

      Cabecalho[Count - 1, 2] := DBGrid1.Columns[2]
        .Title.Caption;
      OEdite[Count - 1, 2] := oSetGleQua.dbcbQuadra;

        Add('');

      Cabecalho[Count - 1, 0] := DBGrid1.Columns[3].Title.Caption;
      OEdite[Count - 1, 0] := oMOdServico.dbcbModelo;

      Cabecalho[Count - 1, 1] := DBGrid1.Columns[4].Title.Caption;
      OEdite[Count - 1, 1] := omodServico.DBCBServico;


      ArmeEdicao;
    end;
    with oEdite do
        begin
          EPanel.parent := Panel1.parent;
          Top := Panel1.Top + 5;
          Left := Panel1.Left + ((Panel1.width - EPanel.width) div 2) - 1;
        end;


//oEdite.Edite;
end;

procedure TFrmRecall.Button3Click(Sender: TObject);
begin

oedite.Edite;
DataSource1.Edit;
end;

procedure TFrmRecall.FormCreate(Sender: TObject);
begin
oedite := TArmeEdicao.Create(self,dbgrid1);
end;

procedure TFrmRecall.FormDestroy(Sender: TObject);
begin
oedite.Destroy;
end;

end.
