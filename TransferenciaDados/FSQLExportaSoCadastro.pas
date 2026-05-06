unit FSQLExportaSoCadastro;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls, ExtCtrls, DB, Buttons, FileCtrl, CheckLst, Adodb,
  System.JSON,
  funcoes_server, adoparsept, DBXJSON, funcoes_uti, funcoes_transf_dbf,
  Vcl.ComCtrls, funcoes_exporta_apoio, funcoes_conversao, CriaTabelas_Movimento, funcoes_classApi;
// , DBTables

type

  TFrmSqlExportaSoCadastro = class(TForm)
    GroupBox1: TGroupBox;
    cbTrab: TCheckBox;
    SpeedButton1: TSpeedButton;
    Label5: TLabel;
    DriveComboBox1: TDriveComboBox;
    DirectoryListBox1: TDirectoryListBox;
    Label1: TLabel;
    sbExporta: TSpeedButton;
    CheckSetores: TCheckListBox;
    QrGeral: TADODataSet;
    QrDetalhe: TADODataSet;
    ADODataSet1: TADODataSet;
    CbModelo: TCheckBox;
    cbOrg: TCheckBox;
    cbProducao: TCheckBox;

    GroupBox3: TGroupBox;
    dtData1: TDateTimePicker;
    cbAlmoxarifado: TCheckBox;
    SpeedButton3: TSpeedButton;
    sbPreparar: TSpeedButton;
    dtTime1: TDateTimePicker;
    Label2: TLabel;
    CheckSelecao: TCheckListBox;
    cbTabelasIniciais: TCheckBox;
    procedure FormCreate(Sender: TObject);
    procedure ExportarClick(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure SpeedButton3Click(Sender: TObject);
    procedure sbPrepararClick(Sender: TObject);
  private
    { Private declarations }
    function ExportaTrab: Boolean;
    function ExportaTabelasIniciais: Boolean;

    function ExportaOrg: Boolean;
    // function ExportaParc: Boolean;
    function ExportaModelo: Boolean;
    function ExportaProducao: Boolean;
    function ExportaAlmoxarifado: Boolean;
    function TabelasExporta: Boolean;
//    function CopiaTabelaCondicional(nometabela, condicao: string;
 //     reponhaID: Boolean = false): Boolean;

    function ReportFileTimes(const FileName: string): TDateTime;

  public
    TabelasDBF: TStrings;
    ListaDBF_TRABALHO: TStrings;

    lstSetores : TStrings;
    lstTabelas : TList;

    { Public declarations }
  end;

  NovoObj = class(TObject)
    cod: string;
    tabela: string;
    tipotabela: string;
    datamodifida: TDateTime;
  end;


  TabelaDados = class(TObject)
    condicaoEspecial: string;
    tabela: string;
    join_: string;
    vazia: string;
    campoSetor:string;
    tipo:string;
  end;

{  --	tipo
/*
1 - trabalho
2 - iniciais (movimento sem dados)
3- Organização (glebas,etc)
4- producao
5 - insumos
6 - modelos (servic,cavalo)
*/
 }

const
  _DIADASEMANA = 'Quinta';

const
  _NOVODIR = 'DADOSCADASTRO';

var
  FrmSqlExportaSoCadastro: TFrmSqlExportaSoCadastro;

implementation

uses u_dmAdoFinan;
{$R *.dfm}

procedure TFrmSqlExportaSoCadastro.FormCreate(Sender: TObject);
var
  guarde: NovoObj;
begin

  TabelasDBF := ListaTabelas(dmadofinan.PATH_TRABALHO);

  if (TabelasDBF.Count < 1) then
  begin
    ShowMessage('Faltam Tabelas de Dados// Diretorio Invalido');
    Exit;
  end;

  ListaDBF_TRABALHO := TStringList.Create;

  dtData1.Date := PrimeiroDiaMes(Date);
  dtTime1.Time := 0;

  with CheckSetores do
  begin
    QrGeral := DevolveQuery
      ('Select * FROM SETORES  where (alltrim(dtos(FIM)) = '''') ORDER BY COD ',
      dmadofinan.PATH_TRABALHO, '', QrGeral);
    with QrGeral do
      while not eof do
      begin
        if (fieldbyName('DESCRI').isnull) then
        begin
          next;
          continue;
        end;
        guarde := NovoObj.Create;
        guarde.cod := fieldbyName('COD').AsString;
        Items.AddObject(fieldbyName('COD').AsString + ' ' +
          fieldbyName('DESCRI').AsString, guarde);
        // CheckListBox1.Items.AddObject(fieldbyName('COD').AsString+' ' + fieldbyName('DSC').asString,guarde);
        next;
      end;
  end;

end;

function TFrmSqlExportaSoCadastro.ReportFileTimes(const FileName: string)
  : TDateTime;

  procedure ReportTime(const Name: string; const FileTime: TFileTime);
  var
    SystemTime, LocalTime: TSystemTime;
  begin
    if not FileTimeToSystemTime(FileTime, SystemTime) then
      RaiseLastOSError;
    if not SystemTimeToTzSpecificLocalTime(nil, SystemTime, LocalTime) then
      RaiseLastOSError;
  end;

var
  fad: TWin32FileAttributeData;
  adata: TFileTime;
begin
  result := 0;
  if not GetFileAttributesEx(PChar(FileName), GetFileExInfoStandard, @fad) then
    RaiseLastOSError;

  adata := fad.ftLastWriteTime;

  result := FileTimetoDateTime(fad.ftLastWriteTime);
  // Result.AddObject('Created', fad.ftCreationTime);
  // Result.AddObject('Modified', fad.ftLastWriteTime);
  // Result.AddObject('Accessed', fad.ftLastAccessTime);
end;

procedure TFrmSqlExportaSoCadastro.sbPrepararClick(Sender: TObject);
var
  lista: TStrings;
  velhoCursor: TCursor;
  ListaArq: TStrings;
  datatimecompara, datatimetabela: TDateTime;
  oguarde: NovoObj;
  i: integer;
  literal: string;
begin
  //


{
            // const char quote = '\u0022';

           /*const string quote = "\"";
            var result = "[";
            string virgulaLin = "";
            foreach (DataRow row in otable.Rows)
            {
                result = result + virgulaLin + "{";
                string virgulaCol = "";
                foreach (DataColumn col in otable.Columns)
                {
                    result = result + virgulaCol;
                    result = result + (char)34 + col.ColumnName.Trim()+ (char)34 + " : ";
                    if (col.DataType == Type.GetType("System.String"))
                    {
                        result = result + (char)34 + row[col.ColumnName].ToString() + (char)34;

                   // else
                    { result = result + row[col.ColumnName].ToString();

                   // virgulaCol = " , ";
               //
               // result = result + "";
               // virgulaLin = " , ";

            //
          //  result = result + "]";*/

       //

}





  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  if (not cbOrg.Checked) and (not cbTrab.Checked) and (not CbModelo.Checked) and
    (not cbProducao.Checked) and (not cbAlmoxarifado.Checked) then
  begin
    ShowMessage('Escolha Algum Item');
    Screen.Cursor := velhoCursor;
    Exit;
  end;


  // TabelasDBF := ListaTabelas(dmadofinan.PATH_TRABALHO);

  CheckSelecao.Clear;
  if (TabelasDBF.Count < 1) then
  begin
    ShowMessage('Faltam Tabelas de Dados// Diretorio Invalido');
    Screen.Cursor := velhoCursor;
    Exit;
  end;
  dtData1.Time := dtTime1.Time;

  datatimecompara := dtData1.Date;

  ListaArq := TStringList.Create;
  

  if cbTrab.Checked then
  begin
    try
      ListaArq.Clear;
      ListaArq.Add('CLTCAD');
      ListaArq.Add('CLTFILHO');
      ListaArq.Add('CLTREAJ');
      ListaArq.Add('REAJUSTE');
      ListaArq.Add('FERIAS');
      ListaArq.Add('TABINSS');
      ListaArq.Add('SALFAM');
      ListaArq.Add('TABSAL');
      ListaArq.Add('TABIR');
      ListaArq.Add('IRDEDU');
      ListaArq.Add('IRDEPEND');
      ListaArq.Add('OBSSEFIP');
      ListaArq.Add('TABSEFIP');
      ListaArq.Add('TABASSOC');
      ListaArq.Add('CLTCODIG');
      ListaArq.Add('CATEGORIA');
      ListaArq.Add('INDICES');
      for i := 0 to ListaArq.Count - 1 do
      begin
        try
          // datatimetabela := ReportFileTimes(dmadofinan.UD_MAPCLIENTE
          // + '\' +'DADOS\'+ ListaArq[i] + '.DBF');
          // if datatimetabela >= datatimecompara then
          // begin
          datatimetabela := dtData1.Date;
          oguarde := NovoObj.Create;
          oguarde.tabela := ListaArq[i];
          oguarde.tipotabela := 'Trabalho';
          oguarde.datamodifida := datatimetabela;
          // literal := oguarde.tabela+'    Ultima Alteração:'+
          // formatDateTime('dd/mm/yyyy hh:nn:ss',oguarde.datamodifida) +'   '+oguarde.tipotabela;

          literal := Format('%s  %s  %s',
            [formatDateTime('dd/mm/yyyy ', oguarde.datamodifida),
            oguarde.tipotabela, oguarde.tabela]);
          CheckSelecao.AddItem(literal, oguarde);
          CheckSelecao.Checked[CheckSelecao.Count - 1] := true;
          // end;

        except

        end;
      end;

    except
      ShowMessage('Falha na Exportação de Trabalhadores e Parceiros');
    end;

  end;

  if cbTabelasIniciais.Checked then
  begin
    try
      ListaArq.Clear;
      ListaArq.Add('CLTPONTO');
      ListaArq.Add('MOVEST');
      ListaArq.Add('NOVACLTFOLHA');
      ListaArq.Add('LOTE');
      ListaArq.Add('TRIAG_MOV');
      ListaArq.Add('PRODUTO');
      ListaArq.Add('CTACENTR');
      ListaArq.Add('VENDAS');
      ListaArq.Add('FRUTADLT');
      // desuso
      ListaArq.Add('CONTRATO');
      ListaArq.Add('FAMILIA');
      ListaArq.Add('PARCEIRO');
      ListaArq.Add('PRGAREA');

      ListaArq.Add('CLTADIAN');
      ListaArq.Add('GERPLANO');
      ListaArq.Add('SALGERAL');

      for i := 0 to ListaArq.Count - 1 do
      begin
        try
          // datatimetabela := ReportFileTimes(dmadofinan.UD_MAPCLIENTE
          // + '\' +'DADOS\'+ ListaArq[i] + '.DBF');
          // if datatimetabela >= datatimecompara then
          // begin
          datatimetabela := dtData1.Date;
          oguarde := NovoObj.Create;
          oguarde.tabela := ListaArq[i];
          oguarde.tipotabela := 'Tabelas INICIAIS(vazias)';

          oguarde.datamodifida := datatimetabela;
          // literal := oguarde.tabela+'    Ultima Alteração:'+
          // formatDateTime('dd/mm/yyyy hh:nn:ss',oguarde.datamodifida) +'   '+oguarde.tipotabela;

          literal := Format('%s  %s  %s',
            [formatDateTime('dd/mm/yyyy ', oguarde.datamodifida),
            oguarde.tipotabela, oguarde.tabela]);
          CheckSelecao.AddItem(literal, oguarde);
          CheckSelecao.Checked[CheckSelecao.Count - 1] := true;
          // end;

        except

        end;
      end;

    except
      ShowMessage('Falha na Exportação de Trabalhadores e Parceiros');
    end;

  end;

  if cbOrg.Checked then
  begin
    try
      ListaArq.Clear;
      ListaArq.Add('NEGOCIO');
      ListaArq.Add('SETORES');
      ListaArq.Add('QUADRAS');
      ListaArq.Add('GLEBAS');
      ListaArq.Add('PLANTIO');
      ListaArq.Add('NOVOPLANTIO');
      ListaArq.Add('AREAS');
      for i := 0 to ListaArq.Count - 1 do
      begin
        try
          datatimetabela := dtData1.Date;
          // ReportFileTimes(dmadofinan.UD_MAPCLIENTE + '\' +
          // 'DADOS\' + ListaArq[i] + '.DBF');

          // if datatimetabela >= datatimecompara then
          // begin
          oguarde := NovoObj.Create;
          oguarde.tabela := ListaArq[i];
          oguarde.tipotabela := 'Estrutura';
          oguarde.datamodifida := datatimetabela;
          // literal := oguarde.tabela+'    Ultima Alteração:'+
          // formatDateTime('dd/mm/yyyy hh:nn:ss',oguarde.datamodifida) +'   '+oguarde.tipotabela;

          literal := Format('%s  %s  %s',
            [formatDateTime('dd/mm/yyyy ', oguarde.datamodifida),
            oguarde.tipotabela, oguarde.tabela]);
          CheckSelecao.AddItem(literal, oguarde);
          CheckSelecao.Checked[CheckSelecao.Count - 1] := true;
          // end;

        except

        end;
      end;

    except
      ShowMessage('Falha na Exportação de Trabalhadores e Parceiros');
    end;

  end;

  if cbProducao.Checked then
  begin
    try
      ListaArq.Clear;
      ListaArq.Add('TIPOPROD');
      ListaArq.Add('CATPROD');
      ListaArq.Add('SEGUE');

      // do sistema pareceria (descontinuado)

      for i := 0 to ListaArq.Count - 1 do
      begin
        try
          datatimetabela := dtData1.Date;
          // ReportFileTimes(dmadofinan.UD_MAPCLIENTE + '\' +
          // 'DADOS\' + ListaArq[i] + '.DBF');

          // if datatimetabela >= datatimecompara then
          // begin
          oguarde := NovoObj.Create;
          oguarde.tabela := ListaArq[i];
          oguarde.tipotabela := 'Produto';
          oguarde.datamodifida := datatimetabela;
          // literal := oguarde.tabela+'    Ultima Alteração:'+
          // formatDateTime('dd/mm/yyyy hh:nn:ss',oguarde.datamodifida) +'   '+oguarde.tipotabela;

          literal := Format('%s  %s  %s',
            [formatDateTime('dd/mm/yyyy ', oguarde.datamodifida),
            oguarde.tipotabela, oguarde.tabela]);
          CheckSelecao.AddItem(literal, oguarde);
          CheckSelecao.Checked[CheckSelecao.Count - 1] := true;
          // end;

        except

        end;
      end;

    except
      ShowMessage('Falha na Exportação de Trabalhadores e Parceiros');
    end;

  end;

  if cbAlmoxarifado.Checked then
  begin
    try
      ListaArq.Clear;
      ListaArq.Add('CADEST');
      ListaArq.Add('ARMAZEM');
      ListaArq.Add('CLASSMAT');
      ListaArq.Add('PLACON');

      for i := 0 to ListaArq.Count - 1 do
      begin
        try
          datatimetabela := dtData1.Date;
          // ReportFileTimes(dmadofinan.UD_MAPCLIENTE + '\' +
          // 'DADOS\' + ListaArq[i] + '.DBF');

          // if datatimetabela >= datatimecompara then
          // begin
          oguarde := NovoObj.Create;
          oguarde.tabela := ListaArq[i];
          oguarde.tipotabela := 'Insumos';
          oguarde.datamodifida := datatimetabela;

          literal := Format('%s  %s  %s',
            [formatDateTime('dd/mm/yyyy ', oguarde.datamodifida),
            oguarde.tipotabela, oguarde.tabela]);
          CheckSelecao.AddItem(literal, oguarde);
          CheckSelecao.Checked[CheckSelecao.Count - 1] := true;
          // end;

        except

        end;
      end;

    except
      ShowMessage('Falha na Exportação de Trabalhadores e Parceiros');
    end;

    end;

   if cbModelo.Checked then
  begin
    try
      ListaArq.Clear;

      ListaArq.Add('CULTURA');
      ListaArq.Add('VARIED');
      ListaArq.Add('CAVALO');
      ListaArq.Add('MODELO');
      ListaArq.Add('SERVIC');
      ListaArq.Add('TIPOMOV');
      ListaArq.Add('CATPROD');
       ListaArq.Add('GRATIF');

      for i := 0 to ListaArq.Count - 1 do
      begin
        try
          datatimetabela := dtData1.Date;
          // ReportFileTimes(dmadofinan.UD_MAPCLIENTE + '\' +
          // 'DADOS\' + ListaArq[i] + '.DBF');

          // if datatimetabela >= datatimecompara then
          // begin
          oguarde := NovoObj.Create;
          oguarde.tabela := ListaArq[i];
          oguarde.tipotabela := 'Modelos';
          oguarde.datamodifida := datatimetabela;

          literal := Format('%s  %s  %s',
            [formatDateTime('dd/mm/yyyy ', oguarde.datamodifida),
            oguarde.tipotabela, oguarde.tabela]);
          CheckSelecao.AddItem(literal, oguarde);
          CheckSelecao.Checked[CheckSelecao.Count - 1] := true;
          // end;

        except

        end;
      end;

    except
      ShowMessage('Falha na Exportação de Trabalhadores e Parceiros');
    end;






  end;

  Screen.Cursor := velhoCursor;
end;

procedure TFrmSqlExportaSoCadastro.ExportarClick(Sender: TObject);
var
  tsetor: string;
  i: integer;

  velhoCursor: TCursor;
  novodiretorio: string;
  tabelasJson, virgulaLin,virgulaCol:string;
  setoresJson:string;
   Dados :  TabelaDados;
   arrayjson, arraymensagens: TJSONArray;
   obool: string;
begin

  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  // out/2018
  // if not DirectoryExists(dmadofinan.UD_MAPCLIENTE) then
  // begin
  // ShowMessage('Para esta operação Preciso de um Diretorio Mapeado Válido');
  // Exit;
  // end;

  for i := 0 to CheckSetores.Items.Count - 1 do
    if CheckSetores.Checked[i] then
    begin
      tsetor := NovoObj(CheckSetores.Items.Objects[i]).cod;
      break;
    end;

  if (tsetor = '') then
  begin
    if (cbOrg.Checked or cbTrab.Checked) then
    begin
      ShowMessage('Selecione Setor');
      Screen.Cursor := velhoCursor;
      Exit;
    end;

  end;

  if (not cbOrg.Checked) and (not cbTrab.Checked) and (not CbModelo.Checked) and
    (not cbProducao.Checked) and (not cbAlmoxarifado.Checked) then
  begin
    ShowMessage('Escolha Algum Item');
    Screen.Cursor := velhoCursor;
    Exit;
  end;

  if not DirectoryExists(DirectoryListBox1.Directory) then
  begin
    ShowMessage('Escolha Algum Diretorio Valido');
    Screen.Cursor := velhoCursor;
    Exit;
  end;
{
  if UltimaPalavra(DirectoryListBox1.Directory) <> _NOVODIR then
    if (uppercase(DirectoryListBox1.Directory) <> _NOVODIR) then
    begin
      novodiretorio := DirectoryListBox1.Directory + '\' + _NOVODIR;
      if not DirectoryExists(novodiretorio) then
      begin
        try

          CreateDir(DirectoryListBox1.Directory + '\' + _NOVODIR);
        except

          MessageDlg('Não pude criar nova pasta padrao', mtError, [mbOK], 0);
        end;

        DirectoryListBox1.Directory := novodiretorio;

      end
      else
        DirectoryListBox1.Directory := novodiretorio;
    end;
 }
  try

  lstTabelas := TList.Create;
  lstSetores := TStringList.Create;
  tsetor := '';
  for i := 0 to CheckSetores.Items.Count - 1 do
    begin
      tsetor := '';
      if not CheckSetores.Checked[i] then
        continue;
      tsetor := NovoObj(CheckSetores.Items.Objects[i]).cod;
      lstSetores.Add(tsetor);
    end;



    // Trabalhadores
    if cbTrab.Checked then
    begin
      try
        ExportaTrab;
        // ExportaParc; // Parceiros
      except
        ShowMessage('Falha na Exportação de Trabalhadores e Parceiros');
      end;
    end;

    if cbTabelasIniciais.Checked then
    begin
      try
        ExportaTabelasIniciais;
      except
        ShowMessage('Falha na Exportação de Trabalhadores e Parceiros');
      end;
    end;

    /// Estrutura
    if cbOrg.Checked then
    begin
      try
        ExportaOrg;
      except
        ShowMessage('Falha na Exportação Estrutura da Organização');
      end;
    end;

    /// Modelos
    if CbModelo.Checked then
    begin
      try
        ExportaModelo;
      except
        ShowMessage('Falha na Exportação dos Modelos');
      end;

    end;

    /// Produto
    if cbProducao.Checked then
    begin
      try
        ExportaProducao;
      except
        ShowMessage('Falha na Exportação Estrutura da Organização');
      end;
    end;
    /// Produto
    if cbAlmoxarifado.Checked then
    begin
      try
        ExportaAlmoxarifado;
      except
        ShowMessage('Falha na Exportação Estrutura da Organização');
      end;
    end;

  finally
    Screen.Cursor := velhoCursor;
  end;

  tabelasJson := '[';
  virgulaLin := '';
  virgulaCol := '';
  for i := 0 to lstTabelas.Count - 1 do
  begin
      Dados :=  TabelaDados(lstTabelas[i]);
      tabelasJson := tabelasJson + virgulaLin + '{ ';
      tabelasJson := tabelasJSon + '"tabela" : "' + Dados.tabela + '" ,';
      tabelasJson := tabelasJSon + '"campo" : "' + Dados.campoSetor + '" ,';
      tabelasJson := tabelasJSon + '"join_" : "' + Dados.join_ + '", ';
      tabelasJson := tabelasJSon + '"tipo" : "' + Dados.tipo + '"  ';
      tabelasJson := tabelasJSon + '}';
      virgulaLin := ',';
  end;
   tabelasJSon := tabelasJson + ']';
  setoresJson := '[';
  virgulaLin := '';
  virgulaCol := '';
  for i := 0 to lstSetores.Count - 1 do
  begin

      setoresJson := setoresJson + virgulaLin + '{ ';
      setoresJson := setoresJson + '"setor" : "' + lstSetores[i] + '" }';
      virgulaLin := ',';
  end;
 setoresJson := setoresJson + ']';
   novodiretorio := DirectoryListBox1.Directory;
 {

 450 [dbo].[ExportaDadosCadastro]
	-- Add the parameters for the stored procedure here
 @bancoDados nvarchar(20),
 @tabelasJson nvarchar(max),
 @setoresJson nvarchar(max),
 @diretorio nvarchar(100)
}


  arrayjson := TJSONArray.Create;

    arrayjson.Add('bancoDados=' +'PAINEIRAS');
    arrayjson.Add('tabelasJson=' + tabelasJson);
    arrayjson.Add('setoresJson='+setoresJson);
    arrayjson.Add('diretorio=' + novodiretorio);

    arrayjson.Add('sp_numero=450'); // [dbo].[ExportaDadosCadastro]

    arrayjson := API_SP_SIMPLES(arrayjson);
    if (arrayjson.Size > 1) then
    begin
        arraymensagens := TJsonArray(arrayjson.Get(1));
        if arraymensagens.Size > 0 then
        begin
           obool :=  arraymensagens.Get(0).Value;
           if obool <> '' then
             ShowMessage(obool);
        end;
    end;


  // exporta toda as restantes

end;



procedure TFrmSqlExportaSoCadastro.SpeedButton1Click(Sender: TObject);
begin
  cbOrg.Checked := true;
  // cbParc.Checked := true;
  cbTrab.Checked := true;
  CbModelo.Checked := true;
  cbAlmoxarifado.Checked := true;
  cbProducao.Checked := true;
 // cbTabelasIniciais.Checked := true;

  // cbEstrutura.Checked := true;
end;

procedure TFrmSqlExportaSoCadastro.SpeedButton3Click(Sender: TObject);
begin
  cbOrg.Checked := false;
  // cbParc.Checked := true;
  cbTrab.Checked := false;
  CbModelo.Checked := false;
  cbAlmoxarifado.Checked := false;
  cbProducao.Checked := false;
 // cbTabelasIniciais.Checked := false;

end;

procedure TFrmSqlExportaSoCadastro.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  Action := CaFree;
end;

function TFrmSqlExportaSoCadastro.ExportaTrab: Boolean;
var
  tsetor: string;
  i, icheck, max_id: integer;
  arrayjson: TJSonArray;
  AdoLocal, AdoFolha: TADODataSet;
  str: string;
  strcondicao, strcondicaoperiodo, strcondicaosetor, tor: string;
  nometabelajoin, condicaojoin: string;
  ListaChecked: TStrings;
  Dados :  TabelaDados;
  campoSetor:string;
begin

  result := true;

  try


    campoSetor := 'SETOR';

    ListaChecked := TStringList.Create;
    for i := 0 to CheckSelecao.Count - 1 do
    begin
      if CheckSelecao.Checked[i] then
      begin
        if uppercase(NovoObj(CheckSelecao.Items.Objects[i]).tipotabela) = 'TRABALHO'
        then
        BEGIN
           Dados := TabelaDados.Create;
           Dados.tabela := NovoObj(CheckSelecao.Items.Objects[i]).tabela;
         //  Dados.campoSetor := campoSetor;
           Dados.tipo := '1';
           if not((Dados.tabela <> 'CLTFILHO') and (Dados.tabela <> 'CLTREAJ') and
              (Dados.tabela <> 'REAJUSTE') and (Dados.tabela <> 'FERIAS')) then
           BEGIN
                 Dados.join_ := 'S';
           END;

           lstTabelas.Add(TabelaDados(Dados));
          ListaChecked.Add(NovoObj(CheckSelecao.Items.Objects[i]).tabela);
        END;
      end;

    end;

  except
    result := false;
  end;

end;




    {for i := 0 to ListaChecked.Count - 1 do
    begin

      if (ListaChecked[i] <> 'CLTFILHO') and (ListaChecked[i] <> 'CLTREAJ') and
        (ListaChecked[i] <> 'REAJUSTE') and (ListaChecked[i] <> 'FERIAS') then
      begin
        try
          if (ListaChecked[i] = 'CLTCAD') then
            strcondicao := strcondicaosetor
          else
            strcondicao := '';

         // AdoLocal.Destroy;
        except
          ShowMessage('Erro Gravação ' + ListaChecked[i]);
          Exit;
        end;
      end;

    end;

    if (ListaChecked.IndexOf('CLTFILHO') <> -1) then
    begin
      // mondagem da condicao join
      nometabelajoin := 'CLTCAD';

      strcondicao := '';
      if (strcondicaosetor <> '') then
        strcondicao := ' Exists (Select CODCAD FROM CLTCAD ' + ' AS ' +
          nometabelajoin + ' WHERE (CLTFILHO.CODCAD = CLTCAD.CODCAD) AND ' +
          strcondicaosetor + ' ) ';
      condicaojoin := '';
      strcondicaosetor := '';
      // segue// ctacentr//cltfolha (porque strcondicao é a mesma
      tor := '';
      for icheck := 0 to CheckSetores.Items.Count - 1 do
      begin
        tsetor := '';
        if not CheckSetores.Checked[icheck] then
          continue;
        tsetor := NovoObj(CheckSetores.Items.Objects[icheck]).cod;

        strcondicaosetor := strcondicaosetor + tor + ' (CLTCAD.SETOR = ' +
          QuotedStr(tsetor) + ' ) ';
        if (tor = '') then
          tor := ' OR ';
      end;
      if (CheckSetores.Items.Count > 1) then
        strcondicaosetor := ' ( ' + strcondicaosetor + ' ) ';

      condicaojoin := ' (CLTFILHO.codcad = cltcad.codcad) AND ' +
        ' (ALLTRIM(DTOS(CLTCAD.DEMI)) = '''') ';

      if (strcondicaosetor <> '') then
        condicaojoin := condicaojoin + ' AND ' + strcondicaosetor;

      i := ListaChecked.IndexOf('CLTFILHO');
     // CrieNovoAdoTabela_XP(ListaChecked[i], ListaChecked[i] + '.DBF',
     //   DirectoryListBox1.Directory);

     // SQLGrave_AtualizandoFast(QrGeral, strcondicao, ListaChecked[i],
      //  DirectoryListBox1.Directory, ListaChecked[i], dmadofinan.UD_MAPCLIENTE);



      //Grave_RecompoeId('CLTFILHO', DirectoryListBox1.Directory);

      //AdoLocal.Destroy;

    end;
    if (ListaChecked.IndexOf('CLTREAJ') <> -1) then
    begin

      /// CONDIçAO COM JOIN
     // AdoLocal := TADODataSet.Create(Self);
     // AdoLocal := DevolveQuery('Select * FROM CLTREAJ where id = null ',
       // dmadofinan.PATH_TRABALHO, '', AdoLocal);
      // condicao normal para exclusao eventual
      // codicao para deleção

      // mondagem da condicao join
      nometabelajoin := 'CLTCAD';

      strcondicao := '';
      if (strcondicaosetor <> '') then
        strcondicao := ' Exists (Select CODCAD FROM CLTCAD ' +
          ' WHERE (CLTREAJ.TRAB = CLTCAD.CODCAD) AND ' +
          strcondicaosetor + ' ) ';
      condicaojoin := '';
      strcondicaosetor := '';
      // segue// ctacentr//cltfolha (porque strcondicao é a mesma
      tor := '';
      for icheck := 0 to CheckSetores.Items.Count - 1 do
      begin
        tsetor := '';
        if not CheckSetores.Checked[icheck] then
          continue;
        tsetor := NovoObj(CheckSetores.Items.Objects[icheck]).cod;

        strcondicaosetor := strcondicaosetor + tor + ' (CLTCAD.SETOR = ' +
          QuotedStr(tsetor) + ' ) ';
        if (tor = '') then
          tor := ' OR ';
      end;
      if (CheckSetores.Items.Count > 1) then
        strcondicaosetor := ' ( ' + strcondicaosetor + ' ) ';

      condicaojoin := ' (CLTREAJ.TRAB = cltcad.codcad) '; // AND '+
      // ' (ALLTRIM(DTOS(CLTCAD.DEMI)) = '''') ';

      if (strcondicaosetor <> '') then
        condicaojoin := condicaojoin + ' AND ' + strcondicaosetor;
      i := ListaChecked.IndexOf('CLTREAJ');
     // CrieNovoAdoTabela_XP(ListaChecked[i], ListaChecked[i] + '.DBF',
      //  DirectoryListBox1.Directory);

     // SQLGrave_AtualizandoFast(QrGeral, strcondicao, ListaChecked[i],
      //  DirectoryListBox1.Directory, ListaChecked[i], dmadofinan.UD_MAPCLIENTE);

     // Grave_RecompoeId('CLTREAJ', DirectoryListBox1.Directory);

     // AdoLocal.Destroy;
    end;

    if (ListaChecked.IndexOf('REAJUSTE') <> -1) then
    begin
      /// CONDIçAO COM JOIN
     // AdoLocal := TADODataSet.Create(Self);
     // AdoLocal := DevolveQuery('Select * FROM REAJUSTE where id = null ',
      //  dmadofinan.PATH_TRABALHO, '', AdoLocal);
      // condicao normal para exclusao eventual
      // codicao para deleção

      // mondagem da condicao join
      nometabelajoin := 'CLTCAD';

      strcondicao := '';
      if (strcondicaosetor <> '') then
        strcondicao := ' Exists (Select CODCAD FROM CLTCAD ' +
          ' WHERE (REAJUSTE.TRAB = CLTCAD.CODCAD) AND ' +
          strcondicaosetor + ' ) ';
      condicaojoin := '';
      strcondicaosetor := '';
      // segue// ctacentr//cltfolha (porque strcondicao é a mesma
      tor := '';
      for icheck := 0 to CheckSetores.Items.Count - 1 do
      begin
        tsetor := '';
        if not CheckSetores.Checked[icheck] then
          continue;
        tsetor := NovoObj(CheckSetores.Items.Objects[icheck]).cod;

        strcondicaosetor := strcondicaosetor + tor + ' (CLTCAD.SETOR = ' +
          QuotedStr(tsetor) + ' ) ';
        if (tor = '') then
          tor := ' OR ';
      end;
      if (CheckSetores.Items.Count > 1) then
        strcondicaosetor := ' ( ' + strcondicaosetor + ' ) ';

      condicaojoin := ' (REAJUSTE.TRAB = cltcad.codcad) '; // AND '+
      // ' (ALLTRIM(DTOS(CLTCAD.DEMI)) = '''') ';

      if (strcondicaosetor <> '') then
        condicaojoin := condicaojoin + ' AND ' + strcondicaosetor;

      i := ListaChecked.IndexOf('REAJUSTE');

    end;
    /// CONDIçAO COM JOIN
    if (ListaChecked.IndexOf('FERIAS') <> -1) then
    begin

     // AdoLocal := TADODataSet.Create(Self);
     // AdoLocal := DevolveQuery('Select * FROM FERIAS where id = null ',
      //  dmadofinan.PATH_TRABALHO, '', AdoLocal);
      // condicao normal para exclusao eventual
      // codicao para deleção

      // mondagem da condicao join
      nometabelajoin := 'CLTCAD';

      strcondicao := '';
      if (strcondicaosetor <> '') then
        strcondicao := ' Exists (Select CODCAD FROM ' + nometabelajoin +
          ' WHERE (FERIAS.COD = CLTCAD.CODCAD) AND ' + strcondicaosetor + ' ) ';
      condicaojoin := '';
      strcondicaosetor := '';
      // segue// ctacentr//cltfolha (porque strcondicao é a mesma
      tor := '';
      for icheck := 0 to CheckSetores.Items.Count - 1 do
      begin
        tsetor := '';
        if not CheckSetores.Checked[icheck] then
          continue;
        tsetor := NovoObj(CheckSetores.Items.Objects[icheck]).cod;

        strcondicaosetor := strcondicaosetor + tor + ' (CLTCAD.SETOR = ' +
          QuotedStr(tsetor) + ' ) ';
        if (tor = '') then
          tor := ' OR ';
      end;
      if (CheckSetores.Items.Count > 1) then
        strcondicaosetor := ' ( ' + strcondicaosetor + ' ) ';

      condicaojoin := ' (FERIAS.COD = cltcad.codcad) '; // AND '+
      // ' (ALLTRIM(DTOS(CLTCAD.DEMI)) = '''') ';

      if (strcondicaosetor <> '') then
        condicaojoin := condicaojoin + ' AND ' + strcondicaosetor;


    end;
    // Devo Incluir Todas as Tabelas Auxxiliares :
    // Grave_RecompoeId('CLTCAD', DirectoryListBox1.Directory);
    strcondicaoperiodo := '';
    // Condição setor que é comum a todos
    strcondicaosetor := '';
    // segue// ctacentr//cltfolha (porque strcondicao é a mesma
    tor := '';
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      tsetor := '';
      if not CheckSetores.Checked[icheck] then
        continue;
      tsetor := NovoObj(CheckSetores.Items.Objects[icheck]).cod;

      strcondicaosetor := strcondicaosetor + tor + ' (SETOR = ' +
        QuotedStr(tsetor) + ' ) ';
      if (tor = '') then
        tor := ' OR ';
    end;
    if (CheckSetores.Items.Count > 1) then
      strcondicaosetor := ' ( ' + strcondicaosetor + ' ) ';
                  }


function TFrmSqlExportaSoCadastro.ExportaTabelasIniciais: Boolean;
var
  ListaArq: TStrings;
  i: integer;
  Dados: TabelaDados;
begin
  ListaArq := TStringList.Create;
  ListaArq.Add('CLTPONTO');
  ListaArq.Add('MOVEST');
  ListaArq.Add('NOVACLTFOLHA');
  ListaArq.Add('CUSTOFOLHA');
  ListaArq.Add('LOTE');
  ListaArq.Add('TRIAG_MOV');
  ListaArq.Add('PRODUTO');
  ListaArq.Add('CTACENTR');
  ListaArq.Add('VENDAS');
  ListaArq.Add('FRUTADLT');
  ListaArq.Add('FERDADOS');
  ListaArq.Add('FERGERAL');
  // pareceria (desuso)
{  ListaArq.Add('CONTRATO');
  ListaArq.Add('FAMILIA');
  ListaArq.Add('PARCEIRO');
  ListaArq.Add('PRGAREA');

  ListaArq.Add('CLTADIAN'); }
  ListaArq.Add('GERPLANO');
  ListaArq.Add('SALGERAL');
  for i := 0 to ListaArq.Count - 1 do
  begin

   Dados := TabelaDados.Create;
   Dados.vazia := 'S';
   Dados.tabela := ListaArq[i];
   Dados.tipo := '2';
   lstTabelas.Add(TabelaDados(Dados));
  end;

end;


function TFrmSqlExportaSoCadastro.ExportaProducao: Boolean;

var
  tsetor: string;
  i, icheck: integer;

  str: string;
  strcondicao, strcondicaoperiodo, strcondicaosetor, tor: string;
  nometabela, condicao: string;
  ListaChecked: TStrings;
  Dados: TabelaDados;
begin

  result := true;
  try

    ListaChecked := TStringList.Create;
    for i := 0 to CheckSelecao.Count - 1 do
    begin
      if CheckSelecao.Checked[i] then
      begin
        if uppercase(NovoObj(CheckSelecao.Items.Objects[i]).tipotabela) = 'PRODUTO'
        then
          ListaChecked.Add(NovoObj(CheckSelecao.Items.Objects[i]).tabela);
      end;

    end;

    if (ListaChecked.IndexOf('TIPOPROD') <> -1) then
    begin

      // grava as tabelas
      nometabela := 'TIPOPROD';
      Dados := TabelaDados.Create;
      Dados.tabela := nometabela;
      Dados.tipo := '4';
      lstTabelas.Add(TabelaDados(Dados));

      condicao := '';
    end;
    if (ListaChecked.IndexOf('CATPROD') <> -1) then
    begin

      nometabela := 'CATPROD';
      condicao := '';
      Dados := TabelaDados.Create;
      Dados.tabela := nometabela;
      Dados.tipo := '4';
      lstTabelas.Add(TabelaDados(Dados));

    end;
    if (ListaChecked.IndexOf('SEGUE') <> -1) then
    begin

      nometabela := 'SEGUE';
      condicao := '';
      Dados := TabelaDados.Create;
      Dados.tabela := nometabela;
      Dados.tipo := '4';
      lstTabelas.Add(TabelaDados(Dados));

    {  if (TabelasDBF.IndexOf(nometabela) <> -1) then
      begin
        if not CopiaTabelaCondicional(nometabela, condicao) then
          ShowMessage('Fracasso na Copia da tabela:' + nometabela);
      end
      else
        ShowMessage('falta tabela:' + nometabela);}

    end;

    // condicao de periodo

  except
    result := false;
  end;

end;

function TFrmSqlExportaSoCadastro.ExportaAlmoxarifado: Boolean;
var
  i: integer;
  AdoLocal: TADODataSet;
  str, strcondicao: string;
  ListaChecked: TStrings;
    Dados: TabelaDados;
begin

  // datareferencia dos saldos depositos...

  result := true;
  try

    ListaChecked := TStringList.Create;
    for i := 0 to CheckSelecao.Count - 1 do
    begin
      if CheckSelecao.Checked[i] then
      begin
        if uppercase(NovoObj(CheckSelecao.Items.Objects[i]).tipotabela) = 'INSUMOS'
        then
          ListaChecked.Add(NovoObj(CheckSelecao.Items.Objects[i]).tabela);
      end;

    end;

    strcondicao := '';
    for i := 0 to ListaChecked.Count - 1 do
    begin
      Dados := TabelaDados.Create;
      Dados.tabela := ListaChecked[i];
      Dados.tipo := '5';
      lstTabelas.Add(TabelaDados(Dados));


      {try
        CrieNovoAdoTabela_XP(ListaChecked[i], ListaChecked[i] + '.DBF',
          DirectoryListBox1.Directory);

        SQLGrave_AtualizandoFast(QrGeral, strcondicao, ListaChecked[i],
          DirectoryListBox1.Directory, ListaChecked[i],
          dmadofinan.UD_MAPCLIENTE);

      except
        ShowMessage('Erro Gravação ' + ListaChecked[i]);
        Exit;
      end;}

    end;

  except
    result := false;
  end;

end;

function TFrmSqlExportaSoCadastro.ExportaOrg: Boolean;
var
  tsetor: string;
  i, icheck, max_id: integer;
  arrayjson: TJSonArray;
  AdoLocal, AdoSetores: TADODataSet;
  strcondicao, strcondicaosetor, tor: string;
  ListaChecked: TStrings;
    Dados: TabelaDados;
begin

  result := true;
  try
    strcondicaosetor := '';
    // segue// ctacentr//cltfolha (porque strcondicao é a mesma
    tor := '';
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      tsetor := '';
      if not CheckSetores.Checked[icheck] then
        continue;
      tsetor := NovoObj(CheckSetores.Items.Objects[icheck]).cod;

      strcondicaosetor := strcondicaosetor + tor + ' (SETOR = ' +
        QuotedStr(tsetor) + ' ) ';
      if (tor = '') then
        tor := ' OR ';
    end;
    if (CheckSetores.Items.Count > 1) then
      strcondicaosetor := ' ( ' + strcondicaosetor + ' ) ';

    strcondicao := strcondicaosetor;

    ListaChecked := TStringList.Create;
    for i := 0 to CheckSelecao.Count - 1 do
    begin
      if CheckSelecao.Checked[i] then
      begin
        if uppercase(NovoObj(CheckSelecao.Items.Objects[i]).tipotabela) = 'ESTRUTURA'
        then
          ListaChecked.Add(NovoObj(CheckSelecao.Items.Objects[i]).tabela);
      end;

    end;

    for i := 0 to ListaChecked.Count - 1 do
    begin

      if (ListaChecked[i] <> 'SETORES') and (ListaChecked[i] <> 'NEGOCIO') then
      begin
        try
          if (ListaChecked[i] = 'AREAS') then
            strcondicao := ''
          else
            strcondicao := 'SETOR';

           Dados := TabelaDados.Create;
           Dados.tabela := ListaChecked[i];
         //  Dados.campoSetor := strcondicao;
           Dados.tipo := '3';
           lstTabelas.Add(TabelaDados(Dados));


         { CrieNovoAdoTabela_XP(ListaChecked[i], ListaChecked[i] + '.DBF',
            DirectoryListBox1.Directory);

          SQLGrave_AtualizandoFast(QrGeral, strcondicao, ListaChecked[i],
            DirectoryListBox1.Directory, ListaChecked[i],
            dmadofinan.UD_MAPCLIENTE);
          }

        except
          ShowMessage('Erro Gravação ' + ListaChecked[i]);
          Exit;
        end;
      end;

    end;

    if (ListaChecked.IndexOf('NEGOCIO') <> -1) then
    begin

      strcondicao := '';
      i := ListaChecked.IndexOf('NEGOCIO');
      Dados := TabelaDados.Create;
      Dados.tabela := ListaChecked[i];
           Dados.tipo := '3';
      lstTabelas.Add(TabelaDados(Dados));


    end;
    if (ListaChecked.IndexOf('SETORES') <> -1) then
    begin
      i := ListaChecked.IndexOf('SETORES');
      Dados := TabelaDados.Create;
      Dados.tabela := ListaChecked[i];
    //  Dados.campoSetor := 'COD';
                 Dados.tipo := '3';
      lstTabelas.Add(TabelaDados(Dados));
 end;

  except
    result := false;
  end;

end;

function TFrmSqlExportaSoCadastro.ExportaModelo: Boolean;
var
  tsetor: string;
  i, icheck, max_id: integer;
  arrayjson: TJSonArray;
  AdoLocal: TADODataSet;
  strcondicao, nometabela: string;
  Dados : TabelaDados;
  ListaChecked : TStrings;
begin

  result := true;
  try


  ListaChecked := TStringList.Create;
    for i := 0 to CheckSelecao.Count - 1 do
    begin
      if CheckSelecao.Checked[i] then
      begin
        if uppercase(NovoObj(CheckSelecao.Items.Objects[i]).tipotabela) = 'PRODUTO'
        then
          ListaChecked.Add(NovoObj(CheckSelecao.Items.Objects[i]).tabela);
      end;

    end;

    for I := 0 to ListaChecked.Count -1 do
    begin
        strcondicao := '';
        nometabela := ListaChecked[i];
        Dados := TabelaDados.Create;
        Dados.tabela := nometabela;
        Dados.tipo := '6';
        lstTabelas.Add(TabelaDados(Dados));

    end;
    {



    nometabela := 'VARIED';
    Dados := TabelaDados.Create;
    Dados.tabela := nometabela;
    lstTabelas.Add(TabelaDados(Dados));


    nometabela := 'CAVALO';
    Dados := TabelaDados.Create;
    Dados.tabela := nometabela;
    lstTabelas.Add(TabelaDados(Dados));


    nometabela := 'MODELO';
    Dados := TabelaDados.Create;
    Dados.tabela := nometabela;
    lstTabelas.Add(TabelaDados(Dados));



    nometabela := 'SERVIC';
    Dados := TabelaDados.Create;
    Dados.tabela := nometabela;
    lstTabelas.Add(TabelaDados(Dados));


    nometabela := 'TIPOMOV';
    Dados := TabelaDados.Create;
    Dados.tabela := nometabela;
    lstTabelas.Add(TabelaDados(Dados));


    nometabela := 'CATPROD';
    Dados := TabelaDados.Create;
    Dados.tabela := nometabela;
    lstTabelas.Add(TabelaDados(Dados));

}
  except
    result := false;
  end;

end;

function TFrmSqlExportaSoCadastro.TabelasExporta: Boolean;
var
  teste: Boolean;
  i, j: integer;
  tdir: string;
  velhoCursor: TCursor;

begin

  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  result := false;
  //for i := 0 to ListaDBF_TRABALHO.Count - 1 do
 // begin
   // if FileExists(DirectoryListBox1.Directory + '\' + ListaDBF_TRABALHO[i]) then
    //  continue;

    //CrieAdoTabela(ListaDBF_TRABALHO[i], DirectoryListBox1.Directory);

 // end;

  result := true;
  Screen.Cursor := velhoCursor;
end;

end.
