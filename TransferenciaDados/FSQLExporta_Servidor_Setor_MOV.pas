unit FSQLExporta_Servidor_Setor_MOV;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls, ExtCtrls, DB, Buttons, FileCtrl, CheckLst, Adodb,
  funcoes_server, adoparsept, DBXJSON, funcoes_uti, funcoes_transf_dbf,  System.JSON,
  Vcl.ComCtrls, funcoes_conversao, funcoes_trab_cliente, criaTabelas_movimento
  , funcoes_classApi; // , DBTables

type

  // Exportação dos MOVIMENTOS DO ESCRITORIO para as Fazendas

  TFrmSqlExportaMovServidor = class(TForm)
    Label5: TLabel;
    DataSource1: TDataSource;
    DriveComboBox1: TDriveComboBox;
    DirectoryListBox1: TDirectoryListBox;
    Label1: TLabel;
    sbExporta: TSpeedButton;
    CheckSetores: TCheckListBox;
    GroupBox2: TGroupBox;
    SpeedButton1: TSpeedButton;
    Label2: TLabel;
    cbSetores: TCheckListBox;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    procedure FormCreate(Sender: TObject);
    procedure ExportarClick(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure dtData1Change(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure RadioGroup1Click(Sender: TObject);
    procedure dtData2Change(Sender: TObject);
  private
    { Private declarations }
    oFolha: TAtualizaFolha_Cliente;

    lstSetores : TStrings;
    lstTabelas : TList;



    function ExportaGeral: Boolean;

    function Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela
      : string; CAMPODATA: String = 'DATA'): Boolean;



  public
    { Public declarations }
  end;

  ObjSemana = class(TObject)
    setor: string;
    semanainicio: TDateTime;
    semanafim: TDateTime;
    TipoMov: string;
    nomenovatabela: string;
    literal: string;
    CAMPODATA: string;
  end;

  TabelaDados = class(TObject)
    tabela: string;
    condicao : string;
  end;

  const TABELARECUPERADA = 'CLTPONTO';



//const
//  _NOVODIR = 'DADOSMOVIMENTO';

var
  FrmSqlExportaMovServidor: TFrmSqlExportaMovServidor;

implementation

uses u_dmadofinan, funcoes_exporta_apoio;
{$R *.dfm}

procedure TFrmSqlExportaMovServidor.FormCreate(Sender: TObject);
var
  guarde: ObjSemana;
  // Ano, Mes, Dia: word;

begin

  { with checkSetores do
    begin
    ViewStyle := vsReport;
    Checkboxes := True;
    end;
  }
  with cbSetores do
  begin

    dmadofinan.AtualQuery('SETORES');
    with dmadofinan.qrsetores do
    begin
      First;
      while not eof do
      begin
        if not(FieldbyName('FIM').AsFloat = 0) then
        begin
          Next;
          continue;
        end;
        guarde := ObjSemana.Create;
        guarde.setor := FieldbyName('COD').asString;
        Items.AddObject(FieldbyName('COD').asString + ' ' + FieldbyName('DESCRI')
          .asString, guarde);
        Next;
      end;
    end;
  end;

  sbExporta.Enabled := false;
  oFolha := TAtualizaFolha_Cliente.Create(self);
  dtData1.Date := PrimeiroDiaMes(Date);
  dtData2.Date := ultimoDiaMes(Date);

end;

procedure TFrmSqlExportaMovServidor.ExportarClick(Sender: TObject);
var
  // tsetor: string;
  i: integer;
  verdade: Boolean;
  novodiretorio: string;
begin
  // tsetor := '';
  verdade := false;
  for i := 0 to CheckSetores.Items.Count - 1 do
    if CheckSetores.Checked[i] then
    begin
      verdade := true;
      break;
    end;

  if (verdade = false) then
  begin
    ShowMessage('Check Algum na Lista!!!');
    Exit;
  end;

  if not SysUtils.DirectoryExists(DirectoryListBox1.Directory) then
  begin
    ShowMessage('Escolha Algum Diretorio Valido');
    Exit;
  end;
 { if UltimaPalavra(DirectoryListBox1.Directory) <> _NOVODIR then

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


  // if (uppercase(SysUtils.DirectoryExists(DirectoryListBox1.Directory)) =
  // uppercase(dmadofinan.UD_MAPCLIENTE+ '\' + 'DADOS');
  // then

  try
    ExportaGeral;

  except
    sbExporta.Enabled := false;
    ShowMessage('Falha na Exportação');
    Exit;
  end;

  { try
    ExportaInsumos;
    except
    sbExporta.Enabled := false;
    ShowMessage('Falha na Exportação de INSUMOS');
    end;
  }
  sbExporta.Enabled := false;

end;

function TFrmSqlExportaMovServidor.Carregue_CheckSetoresPadrao(str, nometabela,
  nomenovatabela: string; CAMPODATA: String = 'DATA'): Boolean;
var
  QrGeral: TadoDataSet;
  guarde: ObjSemana;
  tsetor: string;
  icheck: integer;
  setornome: string;
begin
  result := false;
  QrGeral := TadoDataSet.Create(nil);
  try
    if nometabela = 'MOVEST' then
      setornome := 'SETOR2'
    else
      setornome := 'SETOR';

    QrGeral := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrGeral);
    with QrGeral do
    begin
      First;
      while not eof do
      begin
        tsetor := '';
        if (QrGeral.FindField(setornome) <> nil) then
          tsetor := FieldbyName(setornome).asString;
        icheck := CheckSetores.Items.IndexOf(nometabela + ' Setor:' + tsetor);
        if (icheck < 0) then
        begin
          guarde := ObjSemana.Create;
          guarde.setor := tsetor;
          guarde.semanainicio := FieldbyName('INICIO').AsDateTime;
          guarde.semanafim := FieldbyName('FIM').AsDateTime;
          guarde.TipoMov := nometabela;
          guarde.CAMPODATA := CAMPODATA;
          guarde.nomenovatabela := nomenovatabela;
          guarde.literal := FieldbyName('INICIO').asString + ' a ' +
            FieldbyName('FIM').asString;
          if tsetor <> '' then
            guarde.literal := Format('Setor:%s    %s    %s',
              [tsetor, guarde.literal, nometabela])
          else
            guarde.literal := Format('Geral        %s    %s',
              [guarde.literal, nometabela]);

          CheckSetores.Items.AddObject(nometabela + ' Setor:' + tsetor, guarde);
          // CheckSetores.TabWidth := 80;
          CheckSetores.Checked[CheckSetores.Count - 1] := true;
          if not sbExporta.Enabled then
            sbExporta.Enabled := true;
        end;
        Next;
      end;

    end;

  finally
    QrGeral.Destroy;
    result := true;
  end;

end;

procedure TFrmSqlExportaMovServidor.SpeedButton1Click(Sender: TObject);

var
  i, icheck: integer;

  str, tsetor, strcondicaosetor, tor: string;
  TabelasDBF: TStrings;
  nometabela, nomenovatabela: string;
  strdepositosetor: string;
  setor2Agregado : string;
begin
  //

  tsetor := '';
  strcondicaosetor := '';
  // segue// ctacentr//cltfolha (porque strcondicao é a mesma
  tor := '';
  for icheck := 0 to cbSetores.Items.Count - 1 do
  begin
    tsetor := '';
    if not cbSetores.Checked[icheck] then
      continue;
    tsetor := ObjSemana(cbSetores.Items.Objects[icheck]).setor;

    strcondicaosetor := strcondicaosetor + tor + ' (SETOR = ' +
      QuotedStr(tsetor) + ' ) ';
    if (tor = '') then
      tor := ' OR ';
  end;
  if (cbSetores.Items.Count > 1) then
  begin
    if strcondicaosetor <> '' then
        strcondicaosetor := ' AND ( ' + strcondicaosetor + ' ) ';
  end;
  if strcondicaosetor = '' then
  begin
    ShowMessage('Selecione ao menos 1 setor!!!');
    Exit;
  end;

  TabelasDBF := ListaTabelas(dmadofinan.PATH_TRABALHO);

  if (TabelasDBF.Count < 1) then
  begin
    ShowMessage('Faltam Tabelas de Dados// Diretorio Invalido');
    Exit;
  end;

  CheckSetores.Clear;

  if (TabelasDBF.IndexOf(TABELARECUPERADA) <> -1) then
  begin

    oFolha.datadigitada := dtData2.Date;
    oFolha.Tipo := 'W';
    oFolha.Campo_Mov := Peg_Ponto_LongoPeriodo(dtData1.Date, dtData2.Date);
    nometabela := TABELARECUPERADA;
    nomenovatabela := 'IP_PONTO';
    str := 'SELECT SETOR,MIN(DATA) as inicio,MAX(DATA) as fim FROM ' +
      nometabela + ' WHERE ' + ' DATA BETWEEN ' + ' CTOD(''' +
      formatdatetime('mm/dd/yyyy', TobjPonto(oFolha.Campo_Mov[0]).semana) +
      ''') AND  ' + 'CTOD(''' + formatdatetime('mm/dd/yyyy',
      TobjPonto(oFolha.Campo_Mov[oFolha.Campo_Mov.Count - 1]).semana) + ''')  '
      + strcondicaosetor + ' GROUP BY SETOR ORDER BY SETOR';
    Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela);

  end;

  if (TabelasDBF.IndexOf('MOVEST') <> -1) then
  begin
    strdepositosetor := '';
    tor := '';
    for icheck := 0 to cbSetores.Items.Count - 1 do
    begin
      tsetor := '';
      if not cbSetores.Checked[icheck] then
        continue;
      tsetor := ObjSemana(cbSetores.Items.Objects[icheck]).setor;

      strdepositosetor := strdepositosetor + tor +
        ' (iif(SETOR<>'''',val(SETOR),VAL(DEPOSITO) )  = ' + tsetor + ') ';

      if (tor = '') then
        tor := ' OR ';
    end;
    if (cbSetores.Items.Count > 1) then
      strdepositosetor := ' AND ( ' + strdepositosetor + ' ) ';

    nometabela := 'MOVEST';
    nomenovatabela := 'IP_MOVEST'; // maximo 9 digitos
    // int(iif(movest.setor<>'',val(movest.SETOR),VAL(movest.DEPOSITO) ))  as setor2

    setor2Agregado :=  'str(iif(movest.setor<>'''',val(movest.SETOR),VAL(movest.DEPOSITO) ),2)';
    str := 'SELECT '+setor2Agregado+'  as setor2,MIN(DATA) as inicio,MAX(DATA) as fim FROM '
      + nometabela + ' WHERE DATA BETWEEN ' + ' CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.Date) + ''') AND  ' + 'CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData2.Date) + ''')  ' + strdepositosetor +
      ' GROUP BY '+setor2Agregado+' ORDER BY SETOR2';
    Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela);
  end;

  if (TabelasDBF.IndexOf('NOVACLTFOLHA') <> -1) then
  begin
    nometabela := 'NOVACLTFOLHA';
    nomenovatabela := 'IP_FOLHA'; // maximo 9 digitos
    str := 'SELECT SETOR,MIN(DATA) as inicio,MAX(DATA) as fim FROM ' +
      nometabela + ' WHERE DATA BETWEEN ' + ' CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.Date) + ''') AND  ' + 'CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData2.Date) + ''')  ' + strcondicaosetor +
      ' GROUP BY SETOR ORDER BY SETOR';
    Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela);
  end;

  if (TabelasDBF.IndexOf('LOTE') <> -1) then
  begin
    nometabela := 'LOTE';
    nomenovatabela := 'IP_LOTE';
    str := 'SELECT SETOR,MIN(DTA_ENT) as inicio,MAX(DTA_ENT) as fim FROM ' +
      nometabela + ' WHERE DTA_ENT BETWEEN ' + ' CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.Date) + ''') AND  ' + 'CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData2.Date) + ''')  ' + strcondicaosetor +
      ' GROUP BY SETOR ORDER BY SETOR';
    Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela, 'DTA_ENT');

  end;

  if (TabelasDBF.IndexOf('TRIAG_MOV') <> -1) then
  begin
    nometabela := 'TRIAG_MOV';
    nomenovatabela := 'IP_TRIAG';
    str := 'SELECT SETOR,MIN(DTA_ENT) as inicio,MAX(DTA_ENT) as fim FROM ' +
      nometabela + ' WHERE DTA_ENT BETWEEN ' + ' CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.Date) + ''') AND  ' + 'CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData2.Date) + ''')  ' + strcondicaosetor +
      ' GROUP BY SETOR ORDER BY SETOR';
    Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela, 'DTA_ENT');

  end;

  if (TabelasDBF.IndexOf('PRODUTO') <> -1) then
  begin
    nometabela := 'PRODUTO';
    nomenovatabela := 'IP_PRODUTO';
    str := 'SELECT SETOR,MIN(DATAE) as inicio,MAX(DATAE) as fim FROM ' +
      nometabela + ' WHERE DATAE BETWEEN ' + ' CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.Date) + ''') AND  ' + 'CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData2.Date) + ''')  ' + strcondicaosetor +
      ' GROUP BY SETOR ORDER BY SETOR';

    Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela, 'DATAE');
  end;

  if (TabelasDBF.IndexOf('CTACENTR') <> -1) then
  begin
    nometabela := 'CTACENTR';
    nomenovatabela := 'IP_CTACENT';
    str := 'SELECT SETOR,MIN(DATA) as inicio,MAX(DATA) as fim FROM ' +
      nometabela + ' WHERE DATA BETWEEN ' + ' CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.Date) + ''') AND  ' + 'CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData2.Date) + ''')  ' + strcondicaosetor +
      ' GROUP BY SETOR ORDER BY SETOR';

    Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela);
  end;

  if (TabelasDBF.IndexOf('FRUTADLT') <> -1) then
  begin
    nometabela := 'FRUTADLT';
    nomenovatabela := 'IP_FRUTA';
    str := 'SELECT SETOR,MIN(DTACOMPRA) as inicio,MAX(DTACOMPRA) as fim FROM ' +
      nometabela + ' WHERE DTACOMPRA BETWEEN ' + ' CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.Date) + ''') AND  ' + 'CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData2.Date) + ''')  ' + strcondicaosetor +
      ' GROUP BY SETOR ORDER BY SETOR';

    Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela, 'DTACOMPRA');
  end;

  for i := 0 to CheckSetores.Items.Count - 1 do
  begin
    CheckSetores.Items[i] := // CheckSetores.Items[i] + ' ' +
      ObjSemana(CheckSetores.Items.Objects[i]).literal;
  end;

end;

procedure TFrmSqlExportaMovServidor.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  Action := CaFree;
end;

function TFrmSqlExportaMovServidor.ExportaGeral: Boolean;
var
  tsetor: string;
  i, icheck: integer;

  QrGeral: TadoDataSet;
  str, setor: string;
  velhoCursor: TCursor;
  literalstr, nometabela: string;
  obj: ObjSemana;
  strcondicao, nomenovatabela: string;
  Listacondicao: TStrings;
  inicio, fim: string;
    arrayjson, arraymensagens: TJSONArray;
   obool: string;
  tabelasJson : string;
  setoresJson: string;
  virgulaLin : string;
  virgulaCol : string;
  Dados : TabelaDados;
  novodiretorio: string;
  guarde : ObjSemana;
begin
  result := true;
  if CheckSetores.Count < 1 then
  begin
    ShowMessage('Prepare antes');
    Exit;
  end;

  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  { and (iif(setor<>'',val(SETOR),VAL(DEPOSITO) )  = 9)
  }

  try

    Listacondicao := TStringList.Create;
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      if CheckSetores.Checked[icheck] then
      begin
        // tabelanome
        i := Listacondicao.IndexOf(ObjSemana(CheckSetores.Items.Objects[icheck]
          ).TipoMov);
        if (i = -1) then
        begin
          obj := ObjSemana.Create;
          obj.TipoMov := ObjSemana(CheckSetores.Items.Objects[icheck]).TipoMov;

          tsetor := ObjSemana(CheckSetores.Items.Objects[icheck]).setor;
          if tsetor <> '' then
          begin
            if obj.TipoMov <> 'MOVEST' then
              obj.literal := '( (SETOR = ''' + tsetor + ''' )'
            else
              obj.literal := '( (iif(setor<>'''',dbo.val(SETOR),dbo.VAL(DEPOSITO) )  = '
                + tsetor + ') ';
          end;
          obj.nomenovatabela := ObjSemana(CheckSetores.Items.Objects[icheck])
            .nomenovatabela;
          inicio := formatdatetime('yyyy-mm-dd',
            ObjSemana(CheckSetores.Items.Objects[icheck]).semanainicio);
          fim := formatdatetime('yyyy-mm-dd',
            ObjSemana(CheckSetores.Items.Objects[icheck]).semanafim);
          if (obj.literal <> '') then
            obj.literal := obj.literal + ' AND ' + '(' +
              ObjSemana(CheckSetores.Items.Objects[icheck]).CAMPODATA +
              ' BETWEEN ''' + inicio + ''' AND ''' +
              fim + ''' ) ) '
          else
            obj.literal := '( ' + ObjSemana(CheckSetores.Items.Objects[icheck])
              .CAMPODATA + ' BETWEEN ''' + inicio + ''' AND '''
              + fim + ''' )  ';
          Listacondicao.AddObject(ObjSemana(CheckSetores.Items.Objects[icheck])
            .TipoMov, obj);
        end
        else
        begin
          tsetor := ObjSemana(CheckSetores.Items.Objects[icheck]).setor;
          obj := ObjSemana(Listacondicao.Objects[i]);
          // obj.TipoMov := ObjSemana(CheckSetores.Items.Objects[icheck]).TipoMov;

          if tsetor <> '' then
          begin
            if obj.TipoMov <> 'MOVEST' then
              literalstr := '( (SETOR = ''' + tsetor + ''')'
            else
              literalstr := '( (iif(setor<>'''',dbo.val(SETOR),dbo.VAL(DEPOSITO) )  = '
                + tsetor + ') ';
            // literalstr := '( (SETOR = ' + QuotedStr(tsetor) + ')';
          end;
          inicio := formatdatetime('yyyy-mm-dd',
            ObjSemana(CheckSetores.Items.Objects[icheck]).semanainicio);
          fim := formatdatetime('yyyy-mm-dd',
            ObjSemana(CheckSetores.Items.Objects[icheck]).semanafim);
          if (literalstr <> '') then
            literalstr := literalstr + ' AND ' + '(' +
              ObjSemana(CheckSetores.Items.Objects[icheck]).CAMPODATA +
              ' BETWEEN ''' + inicio + ''' AND ''' +
              fim + ''' ) ) '
          else
            literalstr := '(' + ObjSemana(CheckSetores.Items.Objects[icheck])
              .CAMPODATA + ' BETWEEN ''' + inicio + ''' AND '''
              + fim + ''' ) ';

          obj.literal := obj.literal + ' OR ' + literalstr;
          Listacondicao.Objects[i] := obj;
        end;
      end;
    end;

    for i := 0 to Listacondicao.Count - 1 do
    begin
      nometabela := ObjSemana(Listacondicao.Objects[i]).TipoMov;
      nomenovatabela := ObjSemana(Listacondicao.Objects[i]).nomenovatabela;
      strcondicao := ObjSemana(Listacondicao.Objects[i]).literal;

      try
      { QrGeral := TadoDataSet.Create(nil);
        str := 'SELECT * FROM ' + nometabela + ' WHERE id = null';

        QrGeral := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrGeral);

        CrieNovoAdoTabela_XP(nometabela, nomenovatabela + '.DBF',
          DirectoryListBox1.Directory);

        SQLGrave_AtualizandoFast( QrGeral, strcondicao, nomenovatabela,
          DirectoryListBox1.Directory, nometabela, dmadofinan.UD_MAPCLIENTE);

        Grave_RecompoeId(nomenovatabela, DirectoryListBox1.Directory);
        QrGeral.Destroy;}
      except
        sbExporta.Enabled := false;
        ShowMessage('Falha na Exportação ' + nometabela);
      end;

    end;


    tabelasJson := '[';
    virgulaLin := '';
    virgulaCol := '';
   {for i := 0 to Listacondicao.Count - 1 do
    begin
      nometabela := ObjSemana(Listacondicao.Objects[i]).TipoMov;
      strcondicao := ObjSemana(Listacondicao.Objects[i]).literal;
      tabelasJson := tabelasJson + virgulaLin + '{ ';
      tabelasJson := tabelasJSon + '"tabela" : "' + nometabela + '" ,';
      tabelasJson := tabelasJSon + '"condicao" : "' + strcondicao + '" ';
     // tabelasJson := tabelasJSon + ']'
     // virgulaLin := ',';
    //end;}

    for i := 0 to CheckSetores.Count -1 do
    begin
          if (CheckSetores.Checked[i]) then
          BEGIN
              guarde := ObjSemana(CheckSetores.Items.Objects[i]);
              tabelasJson := tabelasJson + virgulaLin + '{ ';
               tabelasJson := tabelasJSon + '"tab" : "' + guarde.TipoMov + '" ,';
               tabelasJson := tabelasJSon + '"st" : "' + guarde.setor + '" ,';
               tabelasJson := tabelasJSon + '"cmp" : "' + guarde.CAMPODATA + '" ,';
               tabelasJson := tabelasJSon + '"ini" : "' + formatDateTime('yyyy-mm-dd',guarde.semanainicio) + '" ,';
               tabelasJson := tabelasJSon + '"fim" : "' + formatDateTime('yyyy-mm-dd',guarde.semanafim) + '" ';
               tabelasJson := tabelasJSon + '}';
               virgulaLin := ',';
          END;
    end;
    tabelasJSon := tabelasJson + ']';

  setoresJson := '[';
  virgulaLin := '';
  virgulaCol := '';
  for i := 0 to CheckSetores.Count -1 do
    begin
          if (CheckSetores.Checked[i]) then
          BEGIN
              guarde := ObjSemana(CheckSetores.Items.Objects[i]);
              setoresJson := setoresJson + virgulaLin + '{ ';
              setoresJson := setoresJson + '"setor" : "' + guarde.setor + '" }';
              virgulaLin := ',';
          END;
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
//    arrayjson.Add('setoresJson='+setoresJson);
    arrayjson.Add('diretorio=' + novodiretorio);

    arrayjson.Add('sp_numero=451'); // [dbo].[ExportaMovimento]

    arrayjson := API_SP_SIMPLES_params(arrayjson);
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




  finally
    Screen.Cursor := velhoCursor;

  end;

end;

procedure TFrmSqlExportaMovServidor.dtData1Change(Sender: TObject);
// var
// Ano, Mes, Dia: word;
// ano2, mes2, dia2: word;
begin

  if dtData1.Date > dtData2.Date then
    dtData2.Date := dtData1.Date;
  sbExporta.Enabled := false;

end;

procedure TFrmSqlExportaMovServidor.FormDestroy(Sender: TObject);
begin
  oFolha.Destroy;
end;

procedure TFrmSqlExportaMovServidor.RadioGroup1Click(Sender: TObject);
begin
  sbExporta.Enabled := false;
end;

procedure TFrmSqlExportaMovServidor.dtData2Change(Sender: TObject);
begin
  if dtData2.Date < dtData1.Date then
    dtData1.Date := dtData2.Date;

  sbExporta.Enabled := false;
end;

end.
