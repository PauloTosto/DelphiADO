unit FRelProv;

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
  AdoParsePt, System.JSON, EditNumber;

// funcoes,
type

  TObjContabil = class(TObject)
    FERIAS, DECIMO, FGTS, INSS: string;
    MAO_OBRA, GERMAO_OBRA: string;
    DESC_FERIAS, DESC_DECIMO, DESC_FGTS, DESC_INSS: string;
    DESC_MAO_OBRA: string;
  end;

  TObjEStoque = class(TObject)
    ESTOQUE, GERESTOQUE: String;
    DESC_ESTOQUE: string;
  end;

  TREgServico = class(TObject)
    objContabil: TObjContabil;
    TOT: Double;
    gSALFAM: Double;
    gINSS: Double;
    gFGTS: Double;
    gFERIAS: Double;
    gDECIMO: Double;
    gEDUC: Double; // sobre salario
    gTERC: Double; // sobre salario
    gEDUC_FE: Double; // educ+terc sobre provisao ferias
    gEDUC_DEC: Double; // educ+terc sobre provisao decimo
    gFGTS_DEC: Double;
    gFGTS_FE: Double;
  end;

  TREgEstoque = class(TObject)
    objESTOQUE: TObjEStoque;
    TOT: Double;
  end;

  TFrmRelProv = class(TForm)
    Panel1: TPanel;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    sbImprime: TSpeedButton;
    dtData1: TDateTimePicker;
    rbRelatorio: TRadioGroup;
    MaskEdit1: TMaskEdit;
    MaskEdit2: TMaskEdit;
    MaskEdit3: TMaskEdit;
    CBValor: TComboBox;
    cbTransferencia: TComboBox;
    pnString: TPanel;
    SBCabecalho: TStatusBar;
    sgRelatorio: TStringGrid;
    ActionList1: TActionList;
    Action1: TAction;
    Transfere: TSpeedButton;
    Label1: TLabel;
    tblFazend: TADODataSet;
    Label2: TLabel;
    DriveComboBox1: TDriveComboBox;
    DirectoryListBox1: TDirectoryListBox;
    procedure dtData1Enter(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure sbConsultaClick(Sender: TObject);
    procedure sbSaidaClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure sbRecalculaClick(Sender: TObject);
    procedure sbImprimeClick(Sender: TObject);
    procedure rbRelatorioClick(Sender: TObject);
    procedure TransfereClick(Sender: TObject);

  private

    cltcadDemi: TADODataSet;
    procedure MonteStringGrid;
    function PegFormatoContabil(tsetor, tcentro: string): TObjContabil;
    function PegFormatoESTOQUE(tsetor, tcentro: string): TObjEStoque;

    { Private declarations }

  public
    { Public declarations }
    // oPesquisa : TPesquisa;

    Recalcula: boolean;
    ListaServico: TStrings;
    // oRegTotais : TRegRelatorio;
    // oAtualFolha    : TAtualizaFolha;
    // oAtualEstoque : TAtualizaEstoque;

    procedure Filtro_Servico;
    procedure Filtro_Insumo;

    function TabelaCustoMedioInsumosPeriodo(): TADODataSet;

    // function RecalculeVlrBruto(tdata:TdateTime;tgleba:string):TRegAssoc;
    function verifique_demi(ttrab, ttipo: string; tfim: TdateTime): boolean;
  end;

  ffuncao_Filtro = function(Pagina_Pesq: TTabSheet1; linha: integer;
    DataSet: TDataSet): boolean;

function DevolveQueryLocal(sqlstring: string; diretorio: string; index: string;
  adodataset: TADODataSet): TADODataSet;

function AdoQueryLocal(diretorio: String; strselect: string;
  indexname: string = ''): TJSONArray;

function AdoEditeLocal(diretorio, strselect: string): TJSONArray;
function RetornoAdoEditeLocal(str, path: string): boolean;
function AdoEditeArray(diretorio: String; strselect: TJSONArray): TJSONArray;


const

  // Folha
  _DESCMAO_OBRA = 1;
  _SALARIO = 2;
  _FERIAS = 3;
  _DECIMO = 4;
  _FGTS = 5;
  _SALFAM = 6;
  _INSS = 7;

  _EDUC = 8;
  _TERC = 9;

  _EDUC_FE = 10;
  _EDUC_DEC = 11;
  _FGTS_FE = 12;
  _FGTS_DEC = 13;

  _LIQUIDO = 14;
  _TAREFA = 15;

  _DESCESTOQUE = 1;
  _VLRESTOQUE = 2;

var
  FrmRelProv: TFrmRelProv;

implementation

uses u_dmadofinan, fqrGeral; // , fEscolhaBco, fImpRecibo;

{$R *.DFM}

procedure TFrmRelProv.dtData1Enter(Sender: TObject);
begin
  with Sender as TDateTimePicker do
    Date := UltimodiaMes(Date);
end;

procedure TFrmRelProv.FormCreate(Sender: TObject);
var
  Ano, Mes, Dia: word;

begin

  // oRegTotais := TRegRelatorio.Create;

  cltcadDemi := TADODataSet.Create(self);

  ListaServico := TStringList.Create;

  dtData1.Date := UltimodiaMes(Date); // EncodeDate(Ano,Mes,Dia);

  tblFazend := DevolveQuery('SELECT * FROM FAZEND ORDER BY CODFAZ',
    dmadofinan.PATH_TRABALHO, '', tblFazend);

end;

procedure TFrmRelProv.FormDestroy(Sender: TObject);
begin
  // tblFazend.active := false;
  // oRegTotais.Free;
  ListaServico.Destroy;
  // oPesquisa.Destroy;
end;

function TFrmRelProv.PegFormatoContabil(tsetor, tcentro: string): TObjContabil;
begin
  result := TObjContabil.Create;
  result.GERMAO_OBRA := '';
  result.MAO_OBRA := '';
  result.FERIAS := '';
  result.DECIMO := '';
  result.INSS := '';
  result.FGTS := '';

  with tblFazend do
  begin
    Filter := 'CODFAZ = ''' + tcentro + '''';
    Filtered := true;
    if (RecordCount > 0) and (Uppercase(FieldbyName('MAO_OBRA').AsString) <> '')
    then
    begin
      result.MAO_OBRA := FieldbyName('MAO_OBRA').AsString;
      result.FERIAS := FieldbyName('FERIAS').AsString;
      result.DECIMO := FieldbyName('DECIMO').AsString;
      result.INSS := FieldbyName('INSS').AsString;
      result.FGTS := FieldbyName('FGTS').AsString;
    end
    else
    begin
      tsetor := tsetor + '00';
      Filter := 'CODFAZ = ''' + tsetor + '''';
      Filtered := true;
      if (RecordCount > 0) and (Uppercase(FieldbyName('MAO_OBRA').AsString)
        <> '') then
      begin
        result.GERMAO_OBRA := FieldbyName('MAO_OBRA').AsString;
        result.MAO_OBRA := FieldbyName('MAO_OBRA').AsString;
        result.FERIAS := FieldbyName('FERIAS').AsString;
        result.DECIMO := FieldbyName('DECIMO').AsString;
        result.INSS := FieldbyName('INSS').AsString;
        result.FGTS := FieldbyName('FGTS').AsString;
      end;
    end;
    if (result.MAO_OBRA = '') and (result.GERMAO_OBRA = '') then
    begin
      result.MAO_OBRA := 'Codigo Ignorado:' + tsetor;
    end;
    Filtered := false;
  end;
  result.DESC_MAO_OBRA := '';
  result.DESC_FERIAS := '';
  result.DESC_DECIMO := '';
  result.DESC_INSS := '';
  result.DESC_FGTS := '';

end;

function TFrmRelProv.PegFormatoESTOQUE(tsetor, tcentro: string): TObjEStoque;
begin
  result := TObjEStoque.Create;
  result.GERESTOQUE := '';
  result.ESTOQUE := '';

  with tblFazend do
  begin
    Filter := 'CODFAZ = ''' + tcentro + '''';
    Filtered := true;
    if (RecordCount > 0) and (Uppercase(FieldbyName('ESTOQUE').AsString) <> '')
    then
    begin
      result.ESTOQUE := FieldbyName('ESTOQUE').AsString;
    end
    else
    begin
      Filter := 'CODFAZ = ''' + tsetor + '00' + '''';
      Filtered := true;
      if (RecordCount > 0) and (Uppercase(FieldbyName('ESTOQUE').AsString) <> '')
      then
      begin
        if (RecordCount > 0) and (Uppercase(FieldbyName('ESTOQUE').AsString)
          <> '') then
          result.GERESTOQUE := FieldbyName('ESTOQUE').AsString;

        result.ESTOQUE := FieldbyName('ESTOQUE').AsString;
      end;
    end;
    if (result.ESTOQUE = '') and (result.ESTOQUE = '') then
    begin
      result.ESTOQUE := 'Codigo Ignorado:' + tsetor;
    end;
    Filtered := false;
  end;
  result.DESC_ESTOQUE := '';

end;

procedure TFrmRelProv.Filtro_Servico;
var
  i, j, ind, indnum, indser, z: integer;
  tret: boolean;
  oServ: TREgServico;
  // totliq, totbruto, tvlrBruto, tbbValor : double;
  BMark, BMark2: TBookMark;
  ttipo, tindexName, tindexName2: string;
  tactive, tactive2: boolean;
  inicio: TdateTime;
  Ano, Mes, Dia: word;
  localobjContabil: TObjContabil;
  adocltfolha: TADODataSet;
begin
  ListaServico.Clear;
  decodeDate(dtData1.Date, Ano, Mes, Dia);
  inicio := encodeDate(Ano, Mes, 01);
  adocltfolha := TADODataSet.Create(self);

  adocltfolha := DevolveQuery('SELECT * FROM NOVACLTFOLHA as cltfolha where ' +
    ' subs(dtos(data),1,6) = ''' + FormatdateTime('yyyymm', inicio) + '''',
    dmadofinan.PATH_TRABALHO, '', adocltfolha);

  with adocltfolha do
  begin
    while not(Eof = true) and
      (FormatdateTime('yyyymm', FieldbyName('DATA').asDateTime)
      = FormatdateTime('yyyymm', inicio)) do
    begin
      tret := true;
      if (FieldbyName('Tipo').AsString <> 'F') and
        (FieldbyName('Tipo').AsString <> 'D') and
        (FieldbyName('Tipo').AsString <> 'E') and
        (FieldbyName('Tipo').AsString <> 'R') and
        (FieldbyName('Tipo').AsString <> 'Q') then
      begin
        next;
        continue;
      end;
      if ((FieldbyName('SALARIO').asFloat + FieldbyName('VLR_HXA').asFloat +
        FieldbyName('VLR_HXN').asFloat + FieldbyName('VLR_HXS').asFloat +
        FieldbyName('INSS').asFloat + FieldbyName('FGTS').asFloat +
        FieldbyName('FERIAS').asFloat) = 0) then
      begin
        next;
        continue;
      end;

      if verifique_demi(FieldbyName('TRAB').AsString,
        FieldbyName('TIPO').AsString, dtData1.DateTime) then
      begin
        next;
        continue;
      end;
      ttipo := '*';
      if (FieldbyName('Tipo').AsString = 'D') then
        ttipo := '';

      localobjContabil := PegFormatoContabil(FieldbyName('SETOR').AsString,
        FieldbyName('CENTRO').AsString);
      ind := ListaServico.IndexOf(ttipo + localobjContabil.MAO_OBRA);
      if ind = -1 then
      begin
        oServ := TREgServico.Create;
        with oServ do
        begin
          objContabil := localobjContabil;
          objContabil.DESC_MAO_OBRA := Ache_Desc2(objContabil.MAO_OBRA);

          if objContabil.DESC_MAO_OBRA = '' then
            objContabil.DESC_MAO_OBRA := objContabil.MAO_OBRA;
          if ttipo = '' then
          begin
            objContabil.DESC_FERIAS := Ache_Desc2(objContabil.FERIAS);
            objContabil.DESC_DECIMO := Ache_Desc2(objContabil.DECIMO);
            objContabil.DESC_FGTS := Ache_Desc2(objContabil.FGTS);
            objContabil.DESC_INSS := Ache_Desc2(objContabil.INSS);
            if objContabil.DESC_FERIAS = '' then
              objContabil.DESC_FERIAS := objContabil.DESC_MAO_OBRA;
            if objContabil.DESC_DECIMO = '' then
              objContabil.DESC_DECIMO := objContabil.DESC_MAO_OBRA;
            if objContabil.DESC_FGTS = '' then
              objContabil.DESC_FGTS := objContabil.DESC_MAO_OBRA;
            if objContabil.DESC_INSS = '' then
              objContabil.DESC_INSS := objContabil.DESC_MAO_OBRA;
          end
          else
            objContabil.DESC_MAO_OBRA := '*' + objContabil.DESC_MAO_OBRA;

          TOT := 0;
          gSALFAM := 0;
          gFGTS := 0;
          gFERIAS := 0;
          gDECIMO := 0;
          gEDUC := 0;
          gTERC := 0;
          gEDUC_FE := 0;
          gEDUC_DEC := 0;
          gFGTS_FE := 0;
          gFGTS_DEC := 0;

        end;
        ListaServico.AddObject(ttipo + localobjContabil.MAO_OBRA, oServ);
        ind := ListaServico.IndexOf(ttipo + localobjContabil.MAO_OBRA);
      end
      else
        oServ := TREgServico(ListaServico.Objects[ind]);

      with oServ do
      begin
        gEDUC := gEDUC + ptRound(FieldbyName('EDUC').asFloat,2);
        gEDUC_FE := gEDUC_FE + ptRound(FieldbyName('EDUC_FE').asFloat,2);
        gEDUC_DEC := gEDUC_DEC + ptRound(FieldbyName('EDUC_DEC').asFloat,2);
        gTERC := gTERC + ptRound(FieldbyName('TERC').asFloat,2); //
        gFGTS := gFGTS + ptRound(FieldbyName('FGTS').asFloat,2);

        gDECIMO := gDECIMO + ptRound(FieldbyName('DECIMO').asFloat,2); // +
        gFGTS_DEC := gFGTS_DEC + ptRound(FieldbyName('FGTS_DEC').asFloat,2); // + fgts_dec

        gFERIAS := gFERIAS + ptRound(FieldbyName('FERIAS').asFloat,2); // +
        // FieldbyName('FGTS_FE').asFloat; // + fgts_fe
        gFGTS_FE := gFGTS_FE + ptRound(FieldbyName('FGTS_FE').asFloat,2);

        TOT := TOT + ptRound(FieldbyName('SALARIO').asFloat,2) + ptRound(FieldbyName('GRATIF')        .asFloat + FieldbyName('VLR_HXA').asFloat + FieldbyName('VLR_HXN')
          .asFloat,2) + ptRound(FieldbyName('VLR_HXS').asFloat,2);

        gINSS := gINSS + ptRound(FieldbyName('INSS').asFloat,2);
        gSALFAM := gSALFAM + ptRound(FieldbyName('SALFAM').asFloat,2);
      end;
      ListaServico.Objects[ind] := oServ;
      next;
    end;

  end;
  adocltfolha.Destroy;
  // Desdobramento do Relatorio (deve ser comum para as 3 oriens de Mao de Obra

end;

procedure TFrmRelProv.Filtro_Insumo;
var
  i, j, ind, indnum, indser, z: integer;
  tret: boolean;
  oEstoque: TREgEstoque;
  // totliq, totbruto, tvlrBruto, tbbValor : double;
  BMark, BMark2: TBookMark;
  ttipo, tindexName, tindexName2: string;
  tactive, tactive2: boolean;
  inicio: TdateTime;
  Ano, Mes, Dia: word;
  localobjEstoque: TObjEStoque;
  adocltEstoque: TADODataSet;
begin
  ListaServico.Clear;
  decodeDate(dtData1.Date, Ano, Mes, Dia);
  inicio := encodeDate(Ano, Mes, 01);
  adocltEstoque := TADODataSet.Create(self);

  adocltEstoque := DevolveQuery('SELECT * FROM MOVEST where ' +
    ' subs(dtos(data),1,6) = ''' + FormatdateTime('yyyymm', inicio) + ''' ' +
    ' AND (TIPO = ''S'') AND (alltrim(TIPO2) = '''') and (VALOR <> 0)   ',
    dmadofinan.PATH_ESCRITOR, '', adocltEstoque);

  with adocltEstoque do
  begin
    while not(Eof = true) do
    begin
      localobjEstoque := PegFormatoESTOQUE(FieldbyName('SETOR').AsString,
        FieldbyName('GLEBA').AsString);
      ind := ListaServico.IndexOf(localobjEstoque.ESTOQUE);
      if ind = -1 then
      begin
        oEstoque := TREgEstoque.Create;
        with oEstoque do
        begin
          objESTOQUE := localobjEstoque;
          objESTOQUE.DESC_ESTOQUE := Ache_Desc2(objESTOQUE.ESTOQUE);
          if objESTOQUE.DESC_ESTOQUE = '' then
            objESTOQUE.DESC_ESTOQUE := objESTOQUE.ESTOQUE;

          TOT := 0;

        end;
        ListaServico.AddObject(localobjEstoque.ESTOQUE, oEstoque);
        ind := ListaServico.IndexOf(localobjEstoque.ESTOQUE);
      end
      else
        oEstoque := TREgEstoque(ListaServico.Objects[ind]);

      with oEstoque do
      begin
        TOT := TOT + ptRound(FieldbyName('VALOR').asFloat,2);
      end;

      ListaServico.Objects[ind] := oEstoque;
      next;

    end;
  end;
  adocltEstoque.Destroy;
  // Desdobramento do Relatorio (deve ser comum para as 3 oriens de Mao de Obra

END;

procedure TFrmRelProv.sbConsultaClick(Sender: TObject);
var
  vcursor: TCursor;
  ind1: integer;
begin
  Transfere.Enabled := false;
  vcursor := Screen.cursor;
  Screen.cursor := CRHourGlass;

  cltcadDemi := DevolveQuery('Select codcad,demi,admi from cltcad ' +
    'where (alltrim(dtos(demi)) <> '''') ' + ' and   (dtos(demi) <= ''' +
    FormatdateTime('yyyymmdd', dtData1.DateTime) + ''') ',
    dmadofinan.PATH_TRABALHO, '', cltcadDemi);

  if (rbRelatorio.ItemIndex = 0) then
    Filtro_Servico
  else
    Filtro_Insumo;

  with sgRelatorio do
  begin
    Enabled := false;
    Visible := false;
    for ind1 := 0 to RowCount - 1 do
      Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
      Cols[ind1].Clear;

  end;
  if (ListaServico.Count > 0) then
  begin
    MonteStringGrid;
    sgRelatorio.SetFocus;
    Transfere.Enabled := true;
  end
  else
    Transfere.Enabled := false;

  Screen.cursor := vcursor;
end;

procedure TFrmRelProv.MonteStringGrid;
var
  i, ind, ind1, colunas, linhas, j: integer;
  velhoCursor: TCursor;
  ponto: Tpoint;
  col_fixas: integer;
  oReg: TRegRelatorio;

  oServ: TREgServico;
  oEstoque: TREgEstoque;
  indnum, indser: integer;
  totais: array [1 .. 15] of Double;

  oCheque: TRegistroFin;

begin

  pnString.Visible := true;

  col_fixas := 1;

  with sgRelatorio do
  begin
    Enabled := false;
    Visible := false;
    Width := 20;
    SBCabecalho.Visible := false;
    SBCabecalho.Width := 0;
    SBCabecalho.Panels.Items[0].Width := 0;

    SBCabecalho.Panels.Items[1].Width := 0;

    SBCabecalho.Left := Left;

    // sbTotais.Top := ( PnString.Height - sbTotais.Height - 12);
    // sbTotais.visible := false;
    ponto := GetAveCharSize(Canvas);
    for ind1 := 0 to RowCount - 1 do
      Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
      Cols[ind1].Clear;

    FixedRows := 1;
    FixedCols := 1;

    RowCount := 2;

    // tam da coluna fixa
    ColWidths[0] := ponto.x + 5;
    // Montagem do cabecário de 2 linhas
    // ind2
    colunas := 1;
    linhas := 0;

    if rbRelatorio.ItemIndex = 0 then
    begin
      ColCount := col_fixas + _TAREFA;

      Cells[colunas, linhas] := 'Folha ';
      ColWidths[colunas] := 25 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := completestring(Canvas, 'Salarios',
        ColWidths[colunas], false);
      ColWidths[colunas] := 12 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := completestring(Canvas, 'Prv.Ferias',
        ColWidths[colunas], false);
      ColWidths[colunas] := 9 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := completestring(Canvas, 'Prv.Decimo',
        ColWidths[colunas], false);
      ColWidths[colunas] := 9 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := completestring(Canvas, 'Prv.FGTS',
        ColWidths[colunas], false);
      ColWidths[colunas] := 9 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := completestring(Canvas, 'Sal.Familia',
        ColWidths[colunas], false);
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := completestring(Canvas, 'Desc.INSS',
        ColWidths[colunas], false);
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := completestring(Canvas, 'Educ.Folha',
        ColWidths[colunas], false);
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := completestring(Canvas, 'Terceiros',
        ColWidths[colunas], false);
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := completestring(Canvas, 'Educ.Ferias',
        ColWidths[colunas], false);
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := completestring(Canvas, 'Educ.Decimo',
        ColWidths[colunas], false);
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := completestring(Canvas, 'Fgts.Ferias',
        ColWidths[colunas], false);
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := completestring(Canvas, 'Fgts.Decimo',
        ColWidths[colunas], false);
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := completestring(Canvas, 'Vlr.Liq',
        ColWidths[colunas], false);
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := completestring(Canvas, 'Vlr.Tarefas',
        ColWidths[colunas], false);
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      linhas := FixedRows;

      totais[_SALARIO] := 0;
      totais[_FERIAS] := 0;
      totais[_DECIMO] := 0;
      totais[_FGTS] := 0;
      totais[_LIQUIDO] := 0;
      totais[_TAREFA] := 0;
      totais[_EDUC] := 0;
      totais[_TERC] := 0;
      totais[_SALFAM] := 0;
      totais[_INSS] := 0;
      totais[_EDUC_FE] := 0;
      totais[_EDUC_DEC] := 0;
      totais[_FGTS_FE] := 0;
      totais[_FGTS_DEC] := 0;

      (ListaServico as TStringList).Sorted := true;

      for ind := 0 to ListaServico.Count - 1 do
      begin
        oServ := TREgServico(ListaServico.Objects[ind]);
        if (RowCount - 1) < linhas then
          RowCount := linhas + 1;

        with oServ do
        begin

          Cells[_DESCMAO_OBRA, linhas] := objContabil.DESC_MAO_OBRA;
          if copy(objContabil.DESC_MAO_OBRA, 1, 1) <> '*' then
          begin
            Cells[_SALARIO, linhas] := completestring(Canvas,
              floattostrf(TOT, ffnumber, 8, 2), ColWidths[_SALARIO], false);

            Cells[_FERIAS, linhas] := completestring(Canvas,
              floattostrf(gFERIAS, ffnumber, 10, 2), ColWidths[_FERIAS], false);

            Cells[_DECIMO, linhas] := completestring(Canvas,
              floattostrf(gDECIMO, ffnumber, 8, 2), ColWidths[_DECIMO], false);

            Cells[_FGTS, linhas] := completestring(Canvas,
              floattostrf(gFGTS, ffnumber, 8, 2), ColWidths[_FGTS], false);

            Cells[_SALFAM, linhas] := completestring(Canvas,
              floattostrf(gSALFAM, ffnumber, 8, 2), ColWidths[_SALFAM], false);
            Cells[_INSS, linhas] := completestring(Canvas,
              floattostrf(gINSS, ffnumber, 8, 2), ColWidths[_INSS], false);

            Cells[_LIQUIDO, linhas] := completestring(Canvas,
              floattostrf(TOT + gSALFAM - gINSS, ffnumber, 10, 2),
              ColWidths[_LIQUIDO], false);

            Cells[_EDUC, linhas] := completestring(Canvas,
              floattostrf(gEDUC, ffnumber, 8, 2), ColWidths[_EDUC], false);
            Cells[_TERC, linhas] := completestring(Canvas,
              floattostrf(gTERC, ffnumber, 8, 2), ColWidths[_TERC], false);

            Cells[_EDUC_FE, linhas] := completestring(Canvas,
              floattostrf(gEDUC_FE, ffnumber, 8, 2),
              ColWidths[_EDUC_FE], false);

            Cells[_EDUC_DEC, linhas] :=
              completestring(Canvas, floattostrf(gEDUC_DEC, ffnumber, 8, 2),
              ColWidths[_EDUC_DEC], false);

            Cells[_FGTS_FE, linhas] := completestring(Canvas,
              floattostrf(gFGTS_FE, ffnumber, 8, 2),
              ColWidths[_FGTS_FE], false);

            Cells[_FGTS_DEC, linhas] :=
              completestring(Canvas, floattostrf(gFGTS_DEC, ffnumber, 8, 2),
              ColWidths[_FGTS_DEC], false);

            totais[_SALARIO] := totais[_SALARIO] + TOT;
            totais[_FERIAS] := totais[_FERIAS] + gFERIAS;
            totais[_DECIMO] := totais[_DECIMO] + gDECIMO;
            totais[_FGTS] := totais[_FGTS] + gFGTS;
            totais[_LIQUIDO] := totais[_LIQUIDO] + (TOT + gSALFAM - gINSS);
            totais[_EDUC] := totais[_EDUC] + gEDUC;
            totais[_TERC] := totais[_TERC] + gTERC;
            totais[_SALFAM] := totais[_SALFAM] + gSALFAM;
            totais[_INSS] := totais[_INSS] + gINSS;
            totais[_EDUC_FE] := totais[_EDUC_FE] + gEDUC_FE;
            totais[_EDUC_DEC] := totais[_EDUC_DEC] + gEDUC_DEC;
            totais[_FGTS_FE] := totais[_FGTS_FE] + gFGTS_FE;
            totais[_FGTS_DEC] := totais[_FGTS_DEC] + gFGTS_DEC;

          end
          else
          begin
            Cells[_TAREFA, linhas] := completestring(Canvas,
              floattostrf(TOT, ffnumber, 10, 2), ColWidths[_TAREFA], false);
            totais[_TAREFA] := totais[_TAREFA] + TOT;
          end;

        end;

        INC(linhas, 1);

      end;
      // coloca totais
      if (RowCount - 1) < linhas then
        RowCount := linhas + 1;

      // with oREgTotais do begin
      Cells[_DESCMAO_OBRA, linhas] := 'T O T A I S';
      Cells[_SALARIO, linhas] := completestring(Canvas,
        floattostrf(totais[_SALARIO], ffnumber, 8, 2),
        ColWidths[_SALARIO], false);

      Cells[_FERIAS, linhas] := completestring(Canvas,
        floattostrf(totais[_FERIAS], ffnumber, 10, 2),
        ColWidths[_FERIAS], false);

      Cells[_DECIMO, linhas] := completestring(Canvas,
        floattostrf(totais[_DECIMO], ffnumber, 8, 2),
        ColWidths[_DECIMO], false);

      Cells[_FGTS, linhas] := completestring(Canvas, floattostrf(totais[_FGTS],
        ffnumber, 8, 2), ColWidths[_FGTS], false);

      Cells[_SALFAM, linhas] := completestring(Canvas,
        floattostrf(totais[_SALFAM], ffnumber, 8, 2),
        ColWidths[_SALFAM], false);

      Cells[_INSS, linhas] := completestring(Canvas, floattostrf(totais[_INSS],
        ffnumber, 8, 2), ColWidths[_INSS], false);
      Cells[_EDUC, linhas] := completestring(Canvas, floattostrf(totais[_EDUC],
        ffnumber, 8, 2), ColWidths[_EDUC], false);
      Cells[_TERC, linhas] := completestring(Canvas, floattostrf(totais[_TERC],
        ffnumber, 8, 2), ColWidths[_TERC], false);

      Cells[_EDUC_FE, linhas] := completestring(Canvas,
        floattostrf(totais[_EDUC_FE], ffnumber, 8, 2),
        ColWidths[_EDUC_FE], false);

      Cells[_EDUC_DEC, linhas] := completestring(Canvas,
        floattostrf(totais[_EDUC_DEC], ffnumber, 8, 2),
        ColWidths[_EDUC_DEC], false);

      Cells[_FGTS_FE, linhas] := completestring(Canvas,
        floattostrf(totais[_FGTS_FE], ffnumber, 8, 2),
        ColWidths[_FGTS_FE], false);

      Cells[_FGTS_DEC, linhas] := completestring(Canvas,
        floattostrf(totais[_FGTS_DEC], ffnumber, 8, 2),
        ColWidths[_FGTS_DEC], false);

      Cells[_LIQUIDO, linhas] := completestring(Canvas,
        floattostrf(totais[_LIQUIDO], ffnumber, 10, 2),
        ColWidths[_LIQUIDO], false);
      Cells[_TAREFA, linhas] := completestring(Canvas,
        floattostrf(totais[_TAREFA], ffnumber, 10, 2),
        ColWidths[_TAREFA], false);


      // end;

    end
    else
    begin
      ColCount := col_fixas + _VLRESTOQUE;

      Cells[colunas, linhas] := 'Conta ';
      ColWidths[colunas] := 25 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := completestring(Canvas, 'Vlr.Materiais(R$)',
        ColWidths[colunas], false);
      ColWidths[colunas] := 12 * ponto.x;
      INC(colunas, 1);

      linhas := FixedRows;
      totais[_VLRESTOQUE] := 0;

      (ListaServico as TStringList).Sorted := true;

      for ind := 0 to ListaServico.Count - 1 do
      begin
        oEstoque := TREgEstoque(ListaServico.Objects[ind]);
        if (RowCount - 1) < linhas then
          RowCount := linhas + 1;

        with oEstoque do
        begin

          Cells[_DESCESTOQUE, linhas] := objESTOQUE.DESC_ESTOQUE;
          Cells[_VLRESTOQUE, linhas] :=
            completestring(Canvas, floattostrf(TOT, ffnumber, 12, 2),
            ColWidths[_VLRESTOQUE], false);

          totais[_VLRESTOQUE] := totais[_VLRESTOQUE] + TOT;
        end;

        INC(linhas, 1);

      end;
      // coloca totais
      if (RowCount - 1) < linhas then
        RowCount := linhas + 1;

      Cells[_DESCESTOQUE, linhas] := 'T O T A I S';
      Cells[_VLRESTOQUE, linhas] := completestring(Canvas,
        floattostrf(totais[_VLRESTOQUE], ffnumber, 10, 2),
        ColWidths[_VLRESTOQUE], false);

    end;

    Width := 20;
    Height := DefaultRowHeight * RowCount;

    { i := 0;
      while (Top + Height ) > sbTotais.Top  do
      begin
      INC(i,1);
      Height := DefaultRowHeight * (RowCount-i);
      end;

      sbTotais.Panels.clear;
      for i := 1 to (ColCount - Col_Fixas ) do
      sbTotais.Panels.Add;

      sbTotais.Left := Left; }
    for i := 0 to (ColCount - 1) do
    begin
      Width := Width + ColWidths[i] + 1;
      { if i < (Col_Fixas + 1) then
        begin
        sbTotais.Left := sbTotais.Left + ColWidths[i]+1;
        end; }
    end;
    Enabled := true;
    Visible := true;

  end;

  // Guia.Free;
  Screen.cursor := velhoCursor;
end;

procedure TFrmRelProv.sbSaidaClick(Sender: TObject);
begin
  Close;
end;

procedure TFrmRelProv.FormClose(Sender: TObject; var Action: TCloseAction);

begin
  Action := caFree;

end;

procedure TFrmRelProv.sbRecalculaClick(Sender: TObject);

begin
  Recalcula := true;
  sbConsulta.Click;
end;

procedure TFrmRelProv.sbImprimeClick(Sender: TObject);

  function ColunaValida(A: array of integer; numero: integer): boolean;
  var
    i: integer;
  begin
    result := false;
    for i := 0 to High(A) do
      if A[i] = numero then
      begin
        result := true;
        break;
      end;

  end;

var

  ColunasDouble: Array [0 .. 12] of integer;
  i, j, z, g, y: integer;
  tlinha, tcampo, tempresa: string;

  posicao, tamanholabel, posicao_inicial, tamanho: integer;
  ponto: Tpoint;

begin

  tempresa := dmadofinan.UD_NOMEFIRMA; // 'M.Libânio Agrícola S.A.';
{$IFNDEF MLSA}
  tempresa := 'Fazendas Reunidas Vale do Juliana';
{$ENDIF}
  for i := 0 to 12 do
    ColunasDouble[i] := -2;

  if rbRelatorio.ItemIndex = 0 then
  begin
    for i := 2 to 11 do
      ColunasDouble[i] := i;
  end
  else
  begin
    ColunasDouble[0] := 3;
    ColunasDouble[1] := 4;
    ColunasDouble[2] := 7;
  end;

  posicao := 0;
  posicao_inicial := sgRelatorio.Left + 1;

{$IFNDEF QR}
  Application.CreateForm(TFrmQrGeral, FrmQrGeral);
  with FrmQrGeral do
  begin
    qrLbEmpresa.Caption := tempresa;

    // if rbRelatorio.ItemIndex = 0 then
    QrLbRelatorio.Caption := 'RELATORIO INVESTIMENTOS EM ' +
      DataExtendida(dtData1.Date) + ' REFERENTE A SERVI€OS COPERVALE LTDA.';

    ponto := GetAveCharSize(sgRelatorio.Canvas);
    QuickRep1.Font.Assign(sgRelatorio.Font);
    for z := 1 TO sgRelatorio.ColCount - 1 do
      posicao_inicial := (posicao_inicial + sgRelatorio.ColWidths[z] + 1);

    i := 0;
    while i < QRStrings.ControlCount do
    begin
      if ((copy(QRStrings.Controls[i].Name, 1, 3) = 'Exp') or
        (copy(QRStrings.Controls[i].Name, 1, 3) = 'Lab') or
        (copy(QRStrings.Controls[i].Name, 1, 5) = 'SVert')) then
        TQRExpr(QRStrings.Controls[i]).Free
      else
        INC(i, 1);
    end;
    i := 0;
    while i < QRColuna.ControlCount do
    begin
      if ((copy(QRColuna.Controls[i].Name, 1, 4) = 'CExp') or
        (copy(QRColuna.Controls[i].Name, 1, 4) = 'CLab') or
        (copy(QRColuna.Controls[i].Name, 1, 3) = 'Cab') or
        (copy(QRColuna.Controls[i].Name, 1, 5) = 'CVert')) then
        TQRExpr(QRColuna.Controls[i]).Free
      else
        INC(i, 1);
    end;

    tamanholabel := 17;

    //
    QRColuna.Height := (tamanholabel * 2) + 3;

    i := 1;
    posicao := 0;
    // shape
    j := 0;
    with TQRShape.Create(FrmQrGeral) do
    begin
      name := 'CVert' + inttostr(j);
      Left := posicao;
      top := 2 + tamanholabel;
      Height := tamanholabel;
      Width := 1;
      parent := QRColuna;
    end;

    for j := 1 to sgRelatorio.ColCount - 1 do
    begin
      posicao := posicao + ponto.x;
      with TQRLabel.Create(FrmQrGeral) do
      begin
        name := 'CLab' + inttostr(j);
        Left := posicao;
        top := 2 + tamanholabel;
        Height := tamanholabel;
        Width := sgRelatorio.ColWidths[j];
        parent := QRColuna;
        Caption := trim(sgRelatorio.Cells[j, 0]);
        if ColunaValida(ColunasDouble, j) then
          alignment := taRightJustify
        else
          alignment := taLeftJustify;
      end;
      posicao := posicao + sgRelatorio.ColWidths[j];
      // sgRelatorio.ColWidths[j]; // + (incremento div 2);
      with TQRShape.Create(FrmQrGeral) do
      begin
        name := 'CVert' + inttostr(j);
        Left := posicao;
        top := 2 + tamanholabel;
        Height := tamanholabel;
        Width := 1;
        parent := QRColuna;
      end;
    end;

    posicao := posicao + 1;
    // shape  -
    with TQRShape.Create(FrmQrGeral) do
    begin
      name := 'CVert' + inttostr(j + 1);
      Left := 0;
      top := QRColuna.Height - 1;
      Height := 1;
      Width := posicao;
      parent := QRColuna;
    end;
    // traço vertical de cima
    with TQRShape.Create(FrmQrGeral) do
    begin
      name := 'CVert' + inttostr(j + 2);
      Left := 0;
      top := 1 + tamanholabel;
      Height := 1;
      Width := posicao;
      parent := QRColuna;
    end;

    i := 1;
    posicao := 0;
    j := 0;
    with TQRShape.Create(FrmQrGeral) do
    begin
      name := 'SVert' + inttostr(j);
      Left := posicao;
      top := 0;
      Height := QRStrings.Height - 1;
      Width := 1;
      parent := QRStrings;
    end;

    for j := 1 to sgRelatorio.ColCount - 1 do
    begin
      posicao := posicao + ponto.x;
      with TQRExpr.Create(FrmQrGeral) do
      begin
        name := 'Expr' + inttostr(j);
        Left := posicao;
        top := 0;
        Height := QRStrings.Height - 1;
        Width := sgRelatorio.ColWidths[j];
        Expression := 'copy(QRStrings,' + inttostr(i) + ',' +
          inttostr(sgRelatorio.ColWidths[j] div ponto.x) + ')';
        // QrCabecalho.Expression := 'copy(QRStrings,'+inttostr(i)+','+inttostr(sgRelatorio.ColWidths[j] div 6)+ ')';
        i := i + (sgRelatorio.ColWidths[j] div ponto.x);
        parent := QRStrings;
      end;
      posicao := posicao + sgRelatorio.ColWidths[j];
      // + (incremento div 2);
      with TQRShape.Create(FrmQrGeral) do
      begin
        name := 'SVert' + inttostr(j);
        Left := posicao;
        top := 0;
        Height := QRStrings.Height - 1;
        Width := 1;
        parent := QRStrings;
      end;
    end;

    posicao := posicao + 1;

    // horizontal
    with TQRShape.Create(FrmQrGeral) do
    begin
      name := 'SVert' + inttostr(j + 1);
      Left := 0;
      top := QRStrings.Height - 1;
      Height := 1;
      Width := posicao;
      parent := QRStrings;
    end;

    // carrega lista
    QRStrings.Items.Clear;

    for i := 1 to sgRelatorio.RowCount - 1 do
    begin
      tlinha := '';
      for j := 1 to sgRelatorio.ColCount - 1 do
      begin
        tcampo := trim(sgRelatorio.Cells[j, i]);
        if not ColunaValida(ColunasDouble, j) then // valores numéricos
        begin
          if (length(tcampo) > (sgRelatorio.ColWidths[j] div ponto.x)) then
            tcampo := copy(tcampo, 1, (sgRelatorio.ColWidths[j] div ponto.x))
          else
            while (length(tcampo) < (sgRelatorio.ColWidths[j] div ponto.x)) do
              tcampo := tcampo + ' ';
        end
        else
          while (length(tcampo) < (sgRelatorio.ColWidths[j] div ponto.x)) do
            tcampo := ' ' + tcampo;
        tlinha := tlinha + tcampo;
      end;
      if tlinha <> '' then
        QRStrings.Items.add(tlinha);
    end;
    QuickRep1.Page.Orientation := poLandsCAPE;
    QuickRep1.Preview;
  end;
  FrmQrGeral.Destroy;
{$ENDIF}
end;

procedure TFrmRelProv.rbRelatorioClick(Sender: TObject);
begin
  sgRelatorio.Visible := false;
end;

{
  TRANSFERE

  FOR .oBro:atual = 1 TO .oBro:Len_Buf()
  Soma_divs[1] += (.oBro:Vetores[3,.oBro:atual] - .oBro:Vetores[5,.oBro:atual]) +;
  .oBro:Vetores[4,.oBro:atual]
  // salario
  Soma_divs[2] += .oBro:Vetores[5,.oBro:atual]  //inss
  //    Soma_divs[3] += IRFONTE
  Soma_divs[4] += .oBro:Vetores[4,.oBro:atual]
  //    Soma_divs[5] += IMPSIND

  Soma_divs[6] +=  ( .oBro:Vetores[3,.oBro:atual]+.oBro:Vetores[4,.oBro:atual] ) -;
  ( .oBro:Vetores[5,.oBro:atual] )




  APPEND BLANK
  FIELD->DATA    := .oFil:var[1,1]
  FIELD->DEBITO  := .oBro:Vetores[9,.oBro:Atual,3]
  FIELD->CREDITO := "IMP # FGTS"
  FIELD->VALOR   := .oBro:Vetores[8,.oBro:atual]
  FIELD->TP_FIN  := .F.
  FIELD->DOC     := "SIST_RURAL N"
  FIELD->HIST    := "PROVISAO FGTS"
  ////// Credito do Sal_familia
  SELE &tsele



}

procedure TFrmRelProv.TransfereClick(Sender: TObject);
var
  maxid, ind: integer;
  oServ: TREgServico;
  oEstoque: TREgEstoque;
  velhoCursor: TCursor;
  totais: array [1 .. 15] of Double;
  adoMovFin: TADODataSet;
  str, diretorio: string;
begin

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

  // diretorio := dmadofinan.PATH_CONTAB;
  try
    adoMovFin := DevolveQueryLocal('SELECT MAX(MOV_ID) as maxid from MOVFIN',
      diretorio, '', adoMovFin);
  except
    ShowMessage('MOVFIN = Movimento da Contabilidade não Encontrado');
    Exit;
  end;
  maxid := 0;
  if adoMovFin.RecordCount > 0 then
    maxid := adoMovFin.FieldbyName('MAXID').asInteger;

  adoMovFin := TADODataSet.Create(self);
  adoMovFin := DevolveQueryLocal('SELECT * from MOVFIN where (MOV_ID > ' +
    inttostr(maxid + 1) + ')', diretorio, '', adoMovFin);

  totais[_SALARIO] := 0;
  totais[_FERIAS] := 0;
  totais[_DECIMO] := 0;
  totais[_FGTS] := 0;
  totais[_LIQUIDO] := 0;
  totais[_TAREFA] := 0;
  totais[_EDUC] := 0;
  totais[_TERC] := 0;
  totais[_SALFAM] := 0;
  totais[_INSS] := 0;
  totais[_EDUC_FE] := 0;
  totais[_EDUC_DEC] := 0;
  totais[_FGTS_FE] := 0;
  totais[_FGTS_DEC] := 0;

  velhoCursor := Screen.cursor;
  Screen.cursor := CRHourGlass;

  if rbRelatorio.ItemIndex = 1 then
  begin
    str := 'DELETE FROM MOVFIN WHERE (alltrim(DOC) = ''SIST_ALMOX NW'') AND ' +
      ' (subs(DTOS(DATA),1,6) = ''' + FormatdateTime('yyyymm',
      dtData1.Date) + ''') ';

    if not RetornoAdoEditeLocal(str, diretorio) then
    begin
      ShowMessage('Problemas na Exclusao da tabela MOVFIN');
      Exit;
    end;
    with adoMovFin do
    begin
      for ind := 0 to ListaServico.Count - 1 do
      begin
        oEstoque := TREgEstoque(ListaServico.Objects[ind]);
        with oEstoque do
        begin
          append;
          FieldbyName('DATA').asDateTime := dtData1.Date;
          FieldbyName('DEBITO').AsString := objESTOQUE.DESC_ESTOQUE;
          FieldbyName('CREDITO').AsString := 'ALMOX # INSUMOS';
          FieldbyName('VALOR').asFloat := ptRound(TOT,2);
          FieldbyName('TP_FIN').asBoolean := false;
          FieldbyName('DOC').AsString := 'SIST_ALMOX NW';
          FieldbyName('HIST').AsString := 'USO DE INSUMOS TRANSF.ALMOXARIFADO';
          maxid := maxid + 1;
          FieldbyName('MOV_ID').asInteger := maxid;
          str := ConstruaInclusaoLocal(adoMovFin, 'MOVFIN');
          RetornoAdoEditeLocal(str, diretorio);
          post;
        end;
      end;
      Screen.cursor := velhoCursor;
    end;
    Exit;
  end;

  if rbRelatorio.ItemIndex = 0 then
    with adoMovFin do
    begin
      str := 'DELETE FROM MOVFIN WHERE (alltrim(DOC) = ''SIST_RURAL NW'') AND '
        + ' ( subs(DTOS(DATA),1,6) = ''' + FormatdateTime('yyyymm',
        dtData1.Date) + ''') ';

      if not RetornoAdoEditeLocal(str, diretorio) then
      begin
        ShowMessage('Problemas na Exclusao da tabela MOVFIN');
        Exit;
      end;
    end;

  with adoMovFin do
  begin
    // active := true;
    for ind := 0 to ListaServico.Count - 1 do
    begin
      oServ := TREgServico(ListaServico.Objects[ind]);
      with oServ do
      begin
        if copy(objContabil.DESC_MAO_OBRA, 1, 1) = '*' then
          continue;
        if copy(objContabil.DESC_MAO_OBRA, 1, 3) = 'DIR' then
          str := '';

        append;
        FieldbyName('DATA').asDateTime := dtData1.Date;
        FieldbyName('DEBITO').AsString := objContabil.DESC_MAO_OBRA;
        FieldbyName('CREDITO').AsString := '';
        FieldbyName('VALOR').asFloat := TOT;
        FieldbyName('TP_FIN').asBoolean := false;
        FieldbyName('DOC').AsString := 'SIST_RURAL NW';
        FieldbyName('HIST').AsString := 'FOLHA TRAB RURAL';
        maxid := maxid + 1;
        FieldbyName('MOV_ID').asInteger := maxid;
        str := ConstruaInclusaoLocal(adoMovFin, 'MOVFIN');
        RetornoAdoEditeLocal(str, diretorio);
        post;

        append;
        FieldbyName('DATA').asDateTime := dtData1.Date;
        FieldbyName('DEBITO').AsString := objContabil.DESC_FERIAS;
        FieldbyName('CREDITO').AsString := 'PROV # FERIAS';
        FieldbyName('VALOR').asFloat := gFERIAS;
        FieldbyName('TP_FIN').asBoolean := false;
        FieldbyName('DOC').AsString := 'SIST_RURAL NW';
        FieldbyName('HIST').AsString := 'PROVISÃO FERIAS';
        maxid := maxid + 1;
        FieldbyName('MOV_ID').asInteger := maxid;
        str := ConstruaInclusaoLocal(adoMovFin, 'MOVFIN');
        RetornoAdoEditeLocal(str, diretorio);
        post;

        append;
        FieldbyName('DATA').asDateTime := dtData1.Date;
        FieldbyName('DEBITO').AsString := objContabil.DESC_DECIMO;
        FieldbyName('CREDITO').AsString := 'PROV # DECIMO';
        FieldbyName('VALOR').asFloat := gDECIMO;
        FieldbyName('TP_FIN').asBoolean := false;
        FieldbyName('DOC').AsString := 'SIST_RURAL NW';
        FieldbyName('HIST').AsString := 'PROVISÃO DECIMO';
        maxid := maxid + 1;
        FieldbyName('MOV_ID').asInteger := maxid;
        str := ConstruaInclusaoLocal(adoMovFin, 'MOVFIN');
        RetornoAdoEditeLocal(str, diretorio);
        post;

        append;
        FieldbyName('DATA').asDateTime := dtData1.Date;
        FieldbyName('DEBITO').AsString := objContabil.DESC_FERIAS;
        FieldbyName('CREDITO').AsString := 'PROV # FERIAS';
        FieldbyName('VALOR').asFloat := gFGTS_FE;
        FieldbyName('TP_FIN').asBoolean := false;
        FieldbyName('DOC').AsString := 'SIST_RURAL NW';
        FieldbyName('HIST').AsString := 'PROVISÃO FGTS_FERIAS';
        maxid := maxid + 1;
        FieldbyName('MOV_ID').asInteger := maxid;
        str := ConstruaInclusaoLocal(adoMovFin, 'MOVFIN');
        RetornoAdoEditeLocal(str, diretorio);
        post;

        append;
        FieldbyName('DATA').asDateTime := dtData1.Date;
        FieldbyName('DEBITO').AsString := objContabil.DESC_DECIMO;
        FieldbyName('CREDITO').AsString := 'PROV # DECIMO';
        FieldbyName('VALOR').asFloat := gFGTS_DEC;
        FieldbyName('TP_FIN').asBoolean := false;
        FieldbyName('DOC').AsString := 'SIST_RURAL NW';
        FieldbyName('HIST').AsString := 'PROVISÃO FGTS_DECIMO';
        maxid := maxid + 1;
        FieldbyName('MOV_ID').asInteger := maxid;
        str := ConstruaInclusaoLocal(adoMovFin, 'MOVFIN');
        RetornoAdoEditeLocal(str, diretorio);
        post;

        append;
        FieldbyName('DATA').asDateTime := dtData1.Date;
        FieldbyName('DEBITO').AsString := objContabil.DESC_FGTS;
        FieldbyName('CREDITO').AsString := 'IMP # FGTS';
        FieldbyName('VALOR').asFloat := gFGTS;
        FieldbyName('TP_FIN').asBoolean := false;
        FieldbyName('DOC').AsString := 'SIST_RURAL NW';
        FieldbyName('HIST').AsString := 'PROVISÃO FGTS FOLHA';
        maxid := maxid + 1;
        FieldbyName('MOV_ID').asInteger := maxid;
        str := ConstruaInclusaoLocal(adoMovFin, 'MOVFIN');
        RetornoAdoEditeLocal(str, diretorio);
        post;

        append;
        FieldbyName('DATA').asDateTime := dtData1.Date;
        FieldbyName('DEBITO').AsString := objContabil.DESC_INSS;
        FieldbyName('CREDITO').AsString := 'IMP # INSS';
        FieldbyName('VALOR').asFloat := gEDUC + gTERC; // ;// gINSS;
        FieldbyName('TP_FIN').asBoolean := false;
        FieldbyName('HIST').AsString := 'INSS PATRONAL(EDUC+TERC)FOLHA';
        FieldbyName('DOC').AsString := 'SIST_RURAL NW';
        FieldbyName('HIST').AsString := 'PROVISÃO INSS';
        maxid := maxid + 1;
        FieldbyName('MOV_ID').asInteger := maxid;
        str := ConstruaInclusaoLocal(adoMovFin, 'MOVFIN');
        RetornoAdoEditeLocal(str, diretorio);
        post;

        append;
        FieldbyName('DATA').asDateTime := dtData1.Date;
        FieldbyName('DEBITO').AsString := objContabil.DESC_FERIAS;
        FieldbyName('CREDITO').AsString := 'PROV # FERIAS';
        FieldbyName('VALOR').asFloat := gEDUC_FE; // ;// gINSS;
        FieldbyName('TP_FIN').asBoolean := false;
        FieldbyName('HIST').AsString := 'INSS PATRONAL(EDUC+TERC)FERIAS';
        FieldbyName('DOC').AsString := 'SIST_RURAL NW';
        FieldbyName('HIST').AsString := 'PROVISÃO INSS';
        maxid := maxid + 1;
        FieldbyName('MOV_ID').asInteger := maxid;
        str := ConstruaInclusaoLocal(adoMovFin, 'MOVFIN');
        RetornoAdoEditeLocal(str, diretorio);
        post;

        append;
        FieldbyName('DATA').asDateTime := dtData1.Date;
        FieldbyName('DEBITO').AsString := objContabil.DESC_DECIMO;
        FieldbyName('CREDITO').AsString := 'PROV # DECIMO';;
        FieldbyName('VALOR').asFloat := gEDUC_DEC; // ;// gINSS;
        FieldbyName('TP_FIN').asBoolean := false;
        FieldbyName('HIST').AsString := 'INSS PATRONAL(EDUC+TERC)DECIMO';
        FieldbyName('DOC').AsString := 'SIST_RURAL NW';
        FieldbyName('HIST').AsString := 'PROVISÃO INSS';

        maxid := maxid + 1;
        FieldbyName('MOV_ID').asInteger := maxid;
        str := ConstruaInclusaoLocal(adoMovFin, 'MOVFIN');
        RetornoAdoEditeLocal(str, diretorio);
        post;

        totais[_EDUC] := totais[_EDUC] + gEDUC;
        totais[_TERC] := totais[_TERC] + gTERC;
        totais[_EDUC_FE] := totais[_EDUC_FE] + gEDUC_FE;
        totais[_EDUC_DEC] := totais[_EDUC_DEC] + gEDUC_DEC;

        totais[_FGTS_FE] := totais[_FGTS_FE] + gFGTS_FE;
        totais[_FGTS_DEC] := totais[_FGTS_DEC] + gFGTS_DEC;

        totais[_INSS] := totais[_INSS] + gINSS;

        totais[_LIQUIDO] := totais[_LIQUIDO] + TOT;
        totais[_SALFAM] := totais[_SALFAM] + gSALFAM;

      end;

    end;
    if (totais[_INSS] <> 0) then
    begin
      append;
      FieldbyName('DATA').asDateTime := dtData1.Date;
      FieldbyName('CREDITO').AsString := 'IMP # INSS';
      FieldbyName('VALOR').asFloat := totais[_INSS];
      FieldbyName('TP_FIN').asBoolean := false;
      FieldbyName('DOC').AsString := 'SIST_RURAL NW';
      FieldbyName('HIST').AsString := 'DESC. INSS TRAB.';
      maxid := maxid + 1;
      FieldbyName('MOV_ID').asInteger := maxid;
      str := ConstruaInclusaoLocal(adoMovFin, 'MOVFIN');
      RetornoAdoEditeLocal(str, diretorio);
      post;
    end;
    if totais[_LIQUIDO] <> 0 then
    begin
      append;
      FieldbyName('DATA').asDateTime := dtData1.Date;
      FieldbyName('CREDITO').AsString := 'PROV # FOLHA';
      FieldbyName('VALOR').asFloat :=
        (totais[_LIQUIDO] + totais[_SALFAM] - totais[_INSS]);
      FieldbyName('TP_FIN').asBoolean := false;
      FieldbyName('DOC').AsString := 'SIST_RURAL NW';
      FieldbyName('HIST').AsString := 'FOLHA (LIQ.) TRAB.';
      maxid := maxid + 1;
      FieldbyName('MOV_ID').asInteger := maxid;
      str := ConstruaInclusaoLocal(adoMovFin, 'MOVFIN');
      RetornoAdoEditeLocal(str, diretorio);
      post;
    end;
    if totais[_SALFAM] <> 0 then
    begin
      append;
      FieldbyName('DATA').asDateTime := dtData1.Date;
      FieldbyName('DEBITO').AsString := 'IMP # INSS';
      FieldbyName('VALOR').asFloat := totais[_SALFAM];
      FieldbyName('TP_FIN').asBoolean := false;
      FieldbyName('DOC').AsString := 'SIST_RURAL NW';
      FieldbyName('HIST').AsString := 'FOLHA SAL. FAMILIA TRAB.';
      maxid := maxid + 1;
      FieldbyName('MOV_ID').asInteger := maxid;
      str := ConstruaInclusaoLocal(adoMovFin, 'MOVFIN');
      RetornoAdoEditeLocal(str, diretorio);
      post;
    end;

  end;
  adoMovFin.Destroy;
  Screen.cursor := velhoCursor;
end;

function TFrmRelProv.verifique_demi(ttrab, ttipo: string;
  tfim: TdateTime): boolean;
begin
  result := false;
  cltcadDemi.Filter := 'CODCAD = ''' + ttrab + '''';
  cltcadDemi.Filtered := true;
  if cltcadDemi.RecordCount > 0 then
    result := true;

  {
    function verifique_demi(ttrab, ttipo: string; tfim: TdateTime): boolean;
    var
    oTable: TAdoDataSet;
    begin
    result := false;
    oTable := TAdoDataSet;
    with oTable do
    begin
    if active = false then
    active := true;
    IndexDefs.Update;
    setkey;
    FieldbyName('CODCAD').AsString := ttrab;
    if gotokey then
    if (not FieldbyName('DEMI').isnull) and
    (trunc(FieldbyName('DEMI').asDateTime) <= tfim) then
    result := true;
    active := false;

    end;

    end;


  }
end;

function TFrmRelProv.TabelaCustoMedioInsumosPeriodo: TADODataSet;
var
  i: integer;
  TabProv: TADODataSet;
  str: string;
  adocltEstoque: TADODataSet;
begin
  TabProv := TADODataSet.Create(self);
  with TabProv do
  begin
    Name := 'TPESQ1';
    with FieldDefs do
    begin
      Clear;
      add('COD', ftString, 4, false);
      add('DESCR', ftString, 35, false);
      add('SDOANT', ftFloat, 0, false);
      add('ENTRADA', ftFloat, 0, false);
      add('SAIDA', ftFloat, 0, false);
    end;
    try
      CreateDataSet;
    except
      ShowMessage('Erro ao criar Tabela Temporaria');
      Destroy;
      Exit;
    end;
  end;

  adocltEstoque := TADODataSet.Create(self);

  adocltEstoque := DevolveQuery
    ('SELECT DISTINCT COD,DATA_CAD, FROM MOVEST,CADEST where ' +
    ' (cadest.cod = movest.cod)  and ' + '(COD  subs(dtos(data),1,6) = ''' +
    FormatdateTime('yyyymm', dtData1.Date) + ''' ' +
    ' AND (TIPO = ''S'') AND (alltrim(TIPO2) = '''')    ',
    dmadofinan.PATH_ESCRITOR, '', adocltEstoque);

  { while not adocltEstoque









    { str := 'Select cadest.Cod,cad ,sum(movest.Quant) as tot  FROM Cadest, '+
    ' Movest WHERE (cadest.cod = movest.cod) AND '+
    ' ( MOVEST.DATA BETWEEN CTOD('''+Formatdatetime('mm/dd/yyyy',dtdata1.Date) +''') '+
    ' and CTOD('''+Formatdatetime('mm/dd/yyyy',dtdata2.Date) +''') ) '+
    ' and (TIPO = ''E'') '+datastring+' group by cadest.cod,cadestc order by cadest.cod';

  }

end;

function DevolveQueryLocal(sqlstring: string; diretorio: string; index: string;
  adodataset: TADODataSet): TADODataSet;

var
  jsonclass: ClassAdoParse; // .Create;
  arrayjson: TJSONArray;
begin
  try
    if (not dmadofinan.SqlConnection1.Connected) then
      dmadofinan.SqlConnection1.Connected := true;
    jsonclass := ClassAdoParse.Create;
    arrayjson := AdoQueryLocal(diretorio, sqlstring, index);
    result := jsonclass.JSontoAdoDataSet(adodataset, arrayjson);
  except
    ShowMessage('Pesquisa Invalida:' + sqlstring);
    raise;
  end;

end;

function AdoQueryLocal(diretorio: String; strselect: string;
  indexname: string = ''): TJSONArray;
var
  ADODataSet1: TADODataSet;
  ConnStr: WideString;
  ojson: ClassAdoParse;
begin
  ConnStr := 'Provider=VFPOLEDB.1;Data Source =' + diretorio + ';';
  ADODataSet1 := TADODataSet.Create(nil); // CoRecordSet.Create;
  // AdoDataSet1.Connection := AdoConnection1;
  ADODataSet1.ConnectionString := ConnStr;
  ADODataSet1.CommandType := CmdText;
  ADODataSet1.CommandText := strselect;
  ADODataSet1.CursorLocation := clUseClient;
  if (indexname <> '') then
    ADODataSet1.indexname := indexname;
  ADODataSet1.active := true;

  ojson := ClassAdoParse.Create;
  result := ojson.AdoDataSettoJson(ADODataSet1);

  ADODataSet1.active := false;
  // AdoConnection1.Connected := false;
  ADODataSet1.Destroy;
  ojson.Free;
end;

function RetornoAdoEditeLocal(str, path: string): boolean;
var

  oarray: TJSONArray;
  retorno: string;
begin
  result := true;
  try

    oarray := AdoEditeLocal(path, str);
    if oarray.Get(0).Value = '-1' then
    begin
      ShowMessage('Msg Serviço: Problemas na Edição da tabela:' + str);
      result := false;
    end;

  except
    result := false;
    raise;
  end;

end;

function AdoEditeLocal(diretorio, strselect: string): TJSONArray;
var
  AdoCommand: TAdoCommand;
begin
  result := TJSONArray.Create;
  result.add('0');

  AdoCommand := TAdoCommand.Create(nil);
  AdoCommand.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
    diretorio + ';';
  AdoCommand.CommandText := strselect;
  try
    try
      AdoCommand.Execute;
    except
      result := TJSONArray.Create;
      result.add('-1');

    end;
  finally
    AdoCommand.Destroy;
  end;

end;

function AdoEditeArray(diretorio: String; strselect: TJSONArray): TJSONArray;
var
  AdoCommand: TAdoCommand;
  i: integer;
  strExecScript: string;
begin

  result := TJSONArray.Create;
  result.add('0');

  AdoCommand := TAdoCommand.Create(nil);
  AdoCommand.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
    diretorio + ';';
  if (strselect.Get(0).Value <> '0') then
  begin // normall
    try
      try
        for i := 0 to strselect.Size - 1 do
        Begin
          AdoCommand.CommandText := strselect.Get(i).Value;
          AdoCommand.Execute;
        End;
      except
        // result.Value := '-1';
        result := TJSONArray.Create;
        result.add('-1');

      end;
    finally
      AdoCommand.Destroy;
    end;
  end
  else
  begin // com execscript

    try
      try
        strExecScript := '';
        for i := 1 to strselect.Size - 1 do
        Begin
          if (strExecScript = '') then
            strExecScript := strExecScript + '[' + strselect.Get(i).Value + ']'
          else
            strExecScript := strExecScript + '+[' + strselect.Get(i)
              .Value + ']';
          if i < strselect.Size - 2 then
            strExecScript := strExecScript + '+CHR(13)';
        end;
        strExecScript := 'execscript(' + strExecScript + ')';

        AdoCommand.CommandText := strExecScript;
        AdoCommand.Execute;
      except
        // result.Value := '-1';
        result := TJSONArray.Create;
        result.add('-1');

      end;
    finally
      AdoCommand.Destroy;
    end;

  end;

end;

end.

