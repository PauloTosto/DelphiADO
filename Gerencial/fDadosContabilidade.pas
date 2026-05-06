unit fDadosContabilidade;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, ComCtrls, NumEdit, StdCtrls, Mask, ExtCtrls, Buttons,
  DBctrls, DBGrids, funcoes_obj, // DB, DBTables,dbfuncoes,
  funcoesfiltro, funcoes_check, ufuncoes, funcoes_hist, fPadraoOk,
  QuickRpt, QRCtrls, QRextra,
  Printers, funcoes_trab_cliente, ActnList,
  funcoes_estoque,
  Data.Win.ADODB, Data.DB, funcoes_conversao, NTableADo, funcoes_server,
  funcoes_uti, System.Actions, funcoes_uti_API, Vcl.FileCtrl,
  AdoParsePt, System.JSON, EditNumber, Vcl.DBActns;


// Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
// Vcl.Controls, Vcl.Forms, Vcl.Dialogs;

type
  TFrmDadosContabilidade = class(TForm)
    Panel1: TPanel;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    Transfere: TSpeedButton;
    Label1: TLabel;
    Label2: TLabel;
    dtData1: TDateTimePicker;
    rbRelatorio: TRadioGroup;
    DriveComboBox1: TDriveComboBox;
    DirectoryListBox1: TDirectoryListBox;
    dtData2: TDateTimePicker;
    Panel2: TPanel;
    DBGrid1: TDBGrid;
    ActionList1: TActionList;
    dsDados: TDataSource;
    actTransfere: TDataSetEdit;
    procedure sbConsultaClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure actTransfereExecute(Sender: TObject);
    procedure actTransfereUpdate(Sender: TObject);
    procedure rbRelatorioClick(Sender: TObject);
    procedure dtData2Change(Sender: TObject);
    procedure dtData1Change(Sender: TObject);
    procedure sbSaidaClick(Sender: TObject);
  private
    adoMovFin: TADODataSet;
    diretorio: string;
    oFiltro: TAdoFiltroEspecial;

    // function GraveMovFin():boolean;

    { Private declarations }
  public
    function MonteGrid(): Boolean;
    { Public declarations }
  end;

var
  FrmDadosContabilidade: TFrmDadosContabilidade;

implementation

uses u_dmadofinan, frelprov;
{$R *.dfm}

procedure TFrmDadosContabilidade.FormCreate(Sender: TObject);
begin
  dtData1.Date := PrimeirodiaMes(Date);
  dtData2.Date := UltimodiaMes(Date); // EncodeDate(Ano,Mes,Dia);
  oFiltro := TAdoFiltroEspecial.Create(self);
end;

procedure TFrmDadosContabilidade.sbConsultaClick(Sender: TObject);
var
  maxid, ind: integer;
  velhoCursor: TCursor;
  totais: array [1 .. 15] of Double;
  str: string;
  adoMov_Fin, adoPAG_REC, adoApro: TADODataSet;
  adoMax: TADODataSet;
  oJson :TJsonArray;

begin
  dsDados.DataSet := nil;

  if not SysUtils.DirectoryExists(DirectoryListBox1.Directory) then
  begin
    ShowMessage('Escolha Algum Diretorio Valido');
    Exit;
  end;
  // if UltimaPalavra(DirectoryListBox1.Directory) <> _NOVODIR then

  if not FileExists(DirectoryListBox1.Directory + '\MOVFIN.DBF') then
  begin
    ShowMessage('Aponte Diretorio onde existe MOVFIN.DBF');
    Exit;
  end;
  //
  diretorio := DirectoryListBox1.Directory;

  adoMovFin := TADODataSet.Create(self);

  velhoCursor := Screen.cursor;
  Screen.cursor := CRHourGlass;



  // diretorio := dmadofinan.PATH_CONTAB;

  if (rbRelatorio.ItemIndex = 0) then
  BEGIN

    {adoMax := TADODataSet.Create(nil);
    try

      adoMax := DevolveQueryLocal('SELECT MAX(MOV_ID) as maxid from MOVFIN',
        diretorio, '', adoMax);
    except
      ShowMessage('MOVFIN = Movimento da Contabilidade não Encontrado');
      Exit;
    end;
    maxid := 0;
    if adoMax.RecordCount > 0 then
      maxid := adoMax.FieldbyName('MAXID').asInteger;
    adoMax.Destroy;     }

     oJson := TJsonArray.Create;
       oJson.Add('dataDe=' + formatDateTime('yyyy-mm-dd', dtData1.Date));
       oJson.Add('dataAte=' + formatDateTime('yyyy-mm-dd', dtData2.Date));
       oJson.Add('sp_numero=601'); //  [dbo].[Finan_Movs]
       adoMovFin := Devolve_SP_Simples(oJson, adoMovFin);


    // adoMovFin := DevolveQueryLocal('SELECT * from MOVFIN where (MOV_ID > ' +
     // inttostr(maxid + 1) + ')', diretorio, '', adoMovFin);

  {  adoMov_Fin := TADODataSet.Create(self);
    adoPAG_REC := TADODataSet.Create(self);
    adoApro := TADODataSet.Create(self);
    str := 'select Data, valor, debito, credito, tipo, tp_fin, doc, hist, tipo_doc, forn, venc, doc_dupl,'
      + 'nhist, doc_fisc, emissor, data_emi, obs, mov_id, outro_id ' +
      'from mov_fin where DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.Date) + ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData2.Date) + ''')';
    adoMov_Fin := DevolveQuery(str, '', '', adoMov_Fin);

    str := 'select Data, valor, debito, credito, tipo, tp_fin, doc, hist, tipo_doc, forn, venc, doc_dupl,'
      + 'nhist, doc_fisc, emissor, data_emi, obs, mov_id, outro_id ' +
      'from mov_apro where DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.Date) + ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData2.Date) + ''')';
    adoApro := DevolveQuery(str, '', '', adoApro);

    str := 'select Data, valor, debito, credito, tipo, tp_fin, doc, hist, tipo_doc, forn, venc, doc_dupl,'
      + 'nhist, doc_fisc, emissor, data_emi, obs, mov_id, outro_id ' +
      'from mov_pgrc where DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.Date) + ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData2.Date) + ''')';
    adoPAG_REC := DevolveQuery(str, '', '', adoPAG_REC);

    adoMov_Fin.First;
    while not adoMov_Fin.eof do
    begin
      with adoMov_Fin do
      begin
        adoMovFin.append;
        adoMovFin.FieldbyName('DATA').AsDateTime := FieldbyName('DATA')
          .AsDateTime;
        adoMovFin.FieldbyName('VALOR').AsFloat := FieldbyName('VALOR').AsFloat;
        adoMovFin.FieldbyName('DEBITO').AsString :=
          FieldbyName('DEBITO').AsString;
        adoMovFin.FieldbyName('CREDITO').AsString :=
          FieldbyName('CREDITO').AsString;
        adoMovFin.FieldbyName('TIPO').AsString := FieldbyName('TIPO').AsString;
        adoMovFin.FieldbyName('TP_FIN').AsBoolean := FieldbyName('TP_FIN')
          .AsBoolean;
        adoMovFin.FieldbyName('DOC').AsString := FieldbyName('DOC').AsString;
        adoMovFin.FieldbyName('HIST').AsString := FieldbyName('HIST').AsString;
        adoMovFin.FieldbyName('TIPO_DOC').AsString :=
          FieldbyName('TIPO_DOC').AsString;
        adoMovFin.FieldbyName('FORN').AsString := FieldbyName('FORN').AsString;
        adoMovFin.FieldbyName('DOC_DUPL').AsString :=
          FieldbyName('DOC_DUPL').AsString;
        adoMovFin.FieldbyName('VENC').AsDateTime := FieldbyName('VENC')
          .AsDateTime;
        adoMovFin.FieldbyName('NHIST').AsString := FieldbyName('NHIST')
          .AsString;
        adoMovFin.FieldbyName('DOC_FISC').AsString :=
          FieldbyName('DOC_FISC').AsString;
        adoMovFin.FieldbyName('EMISSOR').AsString :=
          FieldbyName('EMISSOR').AsString;
        adoMovFin.FieldbyName('DATA_EMI').AsDateTime := FieldbyName('DATA_EMI')
          .AsDateTime;
        adoMovFin.FieldbyName('OBS').AsString := FieldbyName('OBS').AsString;
        adoMovFin.FieldbyName('MOV_ID').asInteger := maxid;
        // FieldByName('OBS').AsString;
        adoMovFin.FieldbyName('OUTRO_ID').asInteger := FieldbyName('OUTRO_ID')
          .asInteger;
        INC(maxid, 1);
        // RetornoAdoEditeLocal(str, diretorio);
        adoMovFin.post;
        Next;
      end;
    end;

    adoPAG_REC.First;
    while not adoPAG_REC.eof do
    begin
      with adoPAG_REC do
      begin
        adoMovFin.append;
        adoMovFin.FieldbyName('DATA').AsDateTime := FieldbyName('DATA')
          .AsDateTime;
        adoMovFin.FieldbyName('VALOR').AsFloat := FieldbyName('VALOR').AsFloat;
        adoMovFin.FieldbyName('DEBITO').AsString :=
          FieldbyName('DEBITO').AsString;
        adoMovFin.FieldbyName('CREDITO').AsString :=
          FieldbyName('CREDITO').AsString;
        adoMovFin.FieldbyName('TIPO').AsString := FieldbyName('TIPO').AsString;
        adoMovFin.FieldbyName('TP_FIN').AsBoolean := FieldbyName('TP_FIN')
          .AsBoolean;
        adoMovFin.FieldbyName('DOC').AsString := FieldbyName('DOC').AsString;
        adoMovFin.FieldbyName('HIST').AsString := FieldbyName('HIST').AsString;
        adoMovFin.FieldbyName('TIPO_DOC').AsString :=
          FieldbyName('TIPO_DOC').AsString;
        adoMovFin.FieldbyName('FORN').AsString := FieldbyName('FORN').AsString;
        adoMovFin.FieldbyName('DOC_DUPL').AsString :=
          FieldbyName('DOC_DUPL').AsString;
        adoMovFin.FieldbyName('VENC').AsDateTime := FieldbyName('VENC')
          .AsDateTime;
        adoMovFin.FieldbyName('NHIST').AsString := FieldbyName('NHIST')
          .AsString;
        adoMovFin.FieldbyName('DOC_FISC').AsString :=
          FieldbyName('DOC_FISC').AsString;
        adoMovFin.FieldbyName('EMISSOR').AsString :=
          FieldbyName('EMISSOR').AsString;
        adoMovFin.FieldbyName('DATA_EMI').AsDateTime := FieldbyName('DATA_EMI')
          .AsDateTime;
        adoMovFin.FieldbyName('OBS').AsString := FieldbyName('OBS').AsString;
        adoMovFin.FieldbyName('MOV_ID').asInteger := maxid;
        // FieldByName('OBS').AsString;
        adoMovFin.FieldbyName('OUTRO_ID').asInteger := FieldbyName('OUTRO_ID')
          .asInteger;
        INC(maxid, 1);
        // RetornoAdoEditeLocal(str, diretorio);
        adoMovFin.post;
        Next;
      end;
    end;

    adoApro.First;
    while not adoApro.eof do
    begin
      with adoApro do
      begin
        adoMovFin.append;
        adoMovFin.FieldbyName('DATA').AsDateTime := FieldbyName('DATA')
          .AsDateTime;
        adoMovFin.FieldbyName('VALOR').AsFloat := FieldbyName('VALOR').AsFloat;
        adoMovFin.FieldbyName('DEBITO').AsString :=
          FieldbyName('DEBITO').AsString;
        adoMovFin.FieldbyName('CREDITO').AsString :=
          FieldbyName('CREDITO').AsString;
        adoMovFin.FieldbyName('TIPO').AsString := FieldbyName('TIPO').AsString;
        adoMovFin.FieldbyName('TP_FIN').AsBoolean := FieldbyName('TP_FIN')
          .AsBoolean;
        adoMovFin.FieldbyName('DOC').AsString := FieldbyName('DOC').AsString;
        adoMovFin.FieldbyName('HIST').AsString := FieldbyName('HIST').AsString;
        adoMovFin.FieldbyName('TIPO_DOC').AsString :=
          FieldbyName('TIPO_DOC').AsString;
        adoMovFin.FieldbyName('FORN').AsString := FieldbyName('FORN').AsString;
        adoMovFin.FieldbyName('DOC_DUPL').AsString :=
          FieldbyName('DOC_DUPL').AsString;
        adoMovFin.FieldbyName('VENC').AsDateTime := FieldbyName('VENC')
          .AsDateTime;
        adoMovFin.FieldbyName('NHIST').AsString := FieldbyName('NHIST')
          .AsString;
        adoMovFin.FieldbyName('DOC_FISC').AsString :=
          FieldbyName('DOC_FISC').AsString;
        adoMovFin.FieldbyName('EMISSOR').AsString :=
          FieldbyName('EMISSOR').AsString;
        adoMovFin.FieldbyName('DATA_EMI').AsDateTime := FieldbyName('DATA_EMI')
          .AsDateTime;
        adoMovFin.FieldbyName('OBS').AsString := FieldbyName('OBS').AsString;
        adoMovFin.FieldbyName('MOV_ID').asInteger := maxid;
        // FieldByName('OBS').AsString;
        adoMovFin.FieldbyName('OUTRO_ID').asInteger := FieldbyName('OUTRO_ID')
          .asInteger;
        INC(maxid, 1);
        // RetornoAdoEditeLocal(str, diretorio);
        adoMovFin.post;
        Next;
      end;
    end; }
    MonteGrid();
    DBGrid1.Font.Color := clMenuHighlight;

  end;
  if (rbRelatorio.ItemIndex = 1) then
  BEGIN

    str := 'select Data, valor, debito, credito, tipo, tp_fin, doc, hist, tipo_doc, forn, venc, doc_dupl,'
      + 'nhist, doc_fisc, emissor, data_emi, obs, mov_id, outro_id ' +
      'from movfin where DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.Date) + ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData2.Date) + ''')';
    adoMovFin := DevolveQueryLocal(str, diretorio, '', adoMovFin);
    MonteGrid();
    DBGrid1.Font.Color := clRed;
  END;

  Screen.cursor := velhoCursor;

end;

procedure TFrmDadosContabilidade.sbSaidaClick(Sender: TObject);
begin
Close;
end;

function TFrmDadosContabilidade.MonteGrid(): Boolean;
var
  i: integer;
begin
  {oFiltro.oTable := nil;
  oFiltro.Campos.Clear();
  oFiltro.Destroy;
  oFiltro := TAdoFiltroEspecial.Create(self);
  with oFiltro do
  begin
    oTable := adoMovFin; // ADOdsCLTCAD;
   // oTable.Name := 'TABMOVFIN';
    dsDados.DataSet := oTable;
    // oTable.OnCalcFields := AdotblAssocCalcFields;
  end;}
  dsDados.DataSet :=  adoMovFin;
  { with oFiltro do
    begin
    with oTable.FieldByName('VALOR') as TBCDField do
    DisplayFormat := '####,##0.00';



    Campos.AddValores('DATA','Data',0,false,0);
    Campos.AddValores('VALOR','Valor',12,true,0);
    Campos.AddValores('CREDITO','Credito',30,false,0);
    Campos.AddValores('DEBITO','Debito',30,false,0);
    Campos.AddValores('TIPO','Tp',2,false,0);

    Campos.AddValores('FORN','Titular',45,false,0);
    Campos.AddValores('HIST','Historico',40,false,0);
    Campos.AddValores('DOC','Doc.Finan.',10,false,0);
    Campos.AddValores('DOC_FISC','N.Fiscal',10,false,0);
    Campos.AddValores('VENC','Dta Emissão',0,false,0);
    Campos.AddValores('OBS','Obs',30,false,0);


    end;
    with oFiltro do
    begin
    oTable.DisableControls;
    for i := 0 to Campos.Count - 1 do
    if Campos.Soma[i] then
    Campos.Total[i] := 0;
    end;

    with oFiltro do
    begin
    DBGrid := DBGrid1;
    //  sbTotal := sbReceber;
    // sbTotalGeral := sbSaldo;
    end;
    oFiltro.ConfigureDBGrid;
    with oFiltro do
    begin
    oTable.EnableControls;

    end;
  }
end;

procedure TFrmDadosContabilidade.rbRelatorioClick(Sender: TObject);
begin
dsDados.DataSet := nil;
if (Sender as TRadioGroup).ItemIndex = 0 then
   actTransfere.Caption := 'Insere';

if (Sender as TRadioGroup).ItemIndex = 1 then
   actTransfere.Caption := 'Deleta';

if (Sender as TRadioGroup).ItemIndex = 2 then
   actTransfere.Caption := 'Visualiza';

end;

procedure TFrmDadosContabilidade.actTransfereExecute(Sender: TObject);

Var
  oArray: TJSONArray;
  diretoriolocal: string;
  velhoCursor: TCursor;
  str: string;
begin

  oArray := TJSONArray.Create;
  if (adoMovFin = nil) then
  begin
    Exit;
  end;

  if (diretorio <> DirectoryListBox1.Directory) then
  begin
    ShowMessage
      ('Caminho do MovFin foi alterado deste a ultima consulta!! Não gravado')
  end;

  velhoCursor := Screen.cursor;
  Screen.cursor := CRHourGlass;

  if (rbRelatorio.ItemIndex = 0) then
  BEGIN

    if (Application.MessageBox('Insere registros  ?',
      'Contabilidade - Confirmação', mb_YesNo + mb_IconQuestion) = mrNo) then
    begin

      Exit;

    END;

    adoMovFin.First;
    // construa grabação em bloco..
    oArray := TJSONArray.Create;
    // oArray.Add('0');  // marca que vai ser tipo execscript

    while not adoMovFin.eof do
    begin
      // str := ConstruaAlteracao(adoProduto, 'PRODUTO', 'ID', oExclua);
      str := ConstruaInclusaoLocal(adoMovFin, 'MOVFIN');

      oArray.Add(str);
      if oArray.Count > 3 then
      begin

        try
          AdoEditeArray(diretorio, oArray);
        except
          ShowMessage('Erro ao Gravar Registros ');
        end;

        oArray.Destroy;
        oArray := TJSONArray.Create;
      end;
      adoMovFin.Next;
    end;
    try
      // ShowMessage('numero'+inttostr(oArray.Count)+ ' ' +oArray.Items[0].Value );
      if oArray.Count > 0 then
        AdoEditeArray(diretorio, oArray);
        //GenericoAdoEditeDiversos(oArray, dmadofinan.PATH_TRABALHO);

    except

      ShowMessage('Erro na Inclusão');
      dsDados.DataSet := nil;

      adoMovFin.Destroy;
      Screen.cursor := velhoCursor;

    end;

    ShowMessage('Transação efetuada com sucesso');

  END;
  if (rbRelatorio.ItemIndex = 1) then
  BEGIN
    if (Application.MessageBox('Deleta registros  ?',
      'Contabilidade - Confirmação', mb_YesNo + mb_IconQuestion) = mrNo) then
    begin

      Exit;

    END;
    str := 'DELETE FROM MOVFIN where DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.Date) + ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData2.Date) + ''')';
    try
    AdoEditeLocal(diretorio,str)
    except
      ShowMessage('Erro na EXCLUSAO');
      dsDados.DataSet := nil;

      adoMovFin.Destroy;
      Screen.cursor := velhoCursor;
    end;

     ShowMessage('Transação efetuada com sucesso');
  END;


  dsDados.DataSet := nil;

  adoMovFin.Destroy;
  Screen.cursor := velhoCursor;

end;

procedure TFrmDadosContabilidade.actTransfereUpdate(Sender: TObject);
begin
  //
  if (dsDados <> nil) and (dsDados.DataSet <> nil) and
    (dsDados.DataSet.RecordCount > 0) then
  begin
    (Sender as Taction).Enabled := true;
  end
  else
    (Sender as Taction).Enabled := false;

end;


procedure TFrmDadosContabilidade.dtData1Change(Sender: TObject);
begin
   dsDados.DataSet := nil;
end;

procedure TFrmDadosContabilidade.dtData2Change(Sender: TObject);
begin
   dsDados.DataSet := nil;
end;

end.


