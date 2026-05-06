unit FEdiFaz_plano;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, ComCtrls, NumEdit, StdCtrls, Mask, ExtCtrls, Buttons,
  DBctrls, DBGrids, Ntableado, funcoes_obj, DB,
  funcoesfiltro, funcoes_check,
  //dbfuncoes,
  ufuncoes, funcoes_hist,
  funcoes_conversao, fPadraoOk,
  QuickRpt, QRCtrls, QRextra,
  Printers, funcoes_trab_cliente, ActnList,
  funcoes_estoque,
  FUNCOES_PREV, formDlg, funcoes_server, Data.Win.ADODB;

type

  TObjContabil = class(TObject)
    FERIAS, DECIMO, FGTS, INSS, INDEZ: string;
    MAO_OBRA, GERMAO_OBRA: string;
    DESC_FERIAS, DESC_DECIMO, DESC_FGTS, DESC_INSS, DESC_INDEZ: string;
    DESC_MAO_OBRA: string;
    ESTOQUE, GERESTOQUE: String;
    DESC_ESTOQUE: string;
    ID_FAZ: Integer;
  end;

  TREgServico = class(TObject)
    codigo, descricao: string;
    EGleba: boolean;
    objContabil: TObjContabil;

  end;

  TFrmEdicaoDlg = Class(TFormDlgForm)
    CBSetores: TComboBox;
    CBGlebas: TComboBox;

    btnOk, btnCancel: TButton;

    LBINFORME, LBSETORES, LBGLEBAS, LBMAOOBRA, LBESTOQUE, LBFERIAS, LBDECIMO,
      LBFGTS, LBINSS, LBINDEZ: TLabel;

    CBMAOOBRA, CBESTOQUE, CBFERIAS, CBDECIMO, CBFGTS, CBINSS,
      CBINDEZ: TComboBox;

    CBLISTANUMCONTA: TComboBox;

    procedure CBGlebasEnter(Sender: TObject);

    procedure CBSetoresChange(Sender: TObject);

    procedure PesquiseIndexSetor;

    procedure GraveAltera;
    procedure GraveNovo;
    procedure Exclui;

    procedure ReDesenheStringGrid;

  end;

  TFrmEdFazPlano = class(TForm)
    Panel1: TPanel;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    sbImprime: TSpeedButton;
    MaskEdit1: TMaskEdit;
    MaskEdit2: TMaskEdit;
    MaskEdit3: TMaskEdit;
    CBValor: TComboBox;
    EDValor: TEditNum;
    cbTransferencia: TComboBox;
    pnString: TPanel;
    SBCabecalho: TStatusBar;
    sgRelatorio: TStringGrid;
    sbNovoCentro: TSpeedButton;
    sbNovo: TSpeedButton;
    sbExclui: TSpeedButton;
    QrGleba: TADODataSet;
    QrSetor: TADODataSet;
    tblMovContab: TADODataSet;

    procedure dtData1Enter(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure sbConsultaClick(Sender: TObject);
    procedure sbSaidaClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure sbRecalculaClick(Sender: TObject);
    procedure sbImprimeClick(Sender: TObject);
    procedure rbRelatorioClick(Sender: TObject);
    procedure sbNovoCentroClick(Sender: TObject);
    procedure sbAltereClick(Sender: TObject);
    procedure sbExcluiClick(Sender: TObject);

  private
    FormEdicao: TFrmEdicaoDlg;

    function PegDesc2(obj: TObjContabil): TObjContabil;

    procedure CrieFormEdicao;

    { Private declarations }

  public
    { Public declarations }

    Recalcula: boolean;
    ListaServico: TStrings;

    // oAtualFolha    : TAtualizaFolha;
    // oAtualEstoque : TAtualizaEstoque;

    procedure Filtro_Servico;
    procedure MonteStringGrid;
    procedure DadosEntrada(tipo: Integer);

  end;

  ffuncao_Filtro = function(Pagina_Pesq: TTabSheet1; linha: Integer;
    DataSet: TDataSet): boolean;

const



  // Folha

  _CODFAZ = 1;

  _DESCMAO_OBRA = 2;
  _DESCESTOQUE = 3;

  _FERIAS = 4;
  _DECIMO = 5;

  _FGTS = 6;
  _INSS = 7;
  _INDEZ = 8;

  TAM_SETOR = 2;
  TAM_GLEBA = 4;

var
  FrmEdFazPlano: TFrmEdFazPlano;

implementation

uses u_dmadofinan, fqrGeral; // fEscolhaBco, fImpRecibo;

{$R *.DFM}

procedure TFrmEdFazPlano.dtData1Enter(Sender: TObject);
begin
  with Sender as TDAteTimePicker do
    Date := UltimodiaMes(Date);
end;

procedure TFrmEdFazPlano.FormCreate(Sender: TObject);
var
  Ano, Mes, Dia: word;

begin
  ListaServico := TStringList.Create;
  CrieFormEdicao;

end;

procedure TFrmEdFazPlano.FormDestroy(Sender: TObject);
begin
  ListaServico.Destroy;
end;

function TFrmEdFazPlano.PegDesc2(obj: TObjContabil): TObjContabil;
begin
  result := obj;
  result.DESC_MAO_OBRA := '';
  result.DESC_FERIAS := '';
  result.DESC_DECIMO := '';
  result.DESC_INSS := '';
  result.DESC_FGTS := '';
  result.DESC_ESTOQUE := '';
  result.DESC_INDEZ := '';

  if (result.MAO_OBRA = '') and (result.GERMAO_OBRA = '') then
  begin
    result.MAO_OBRA := 'Codigo Ignorado';
  end
  else
  begin
    result.DESC_MAO_OBRA := Ache_Desc2(result.MAO_OBRA);
    if result.DESC_MAO_OBRA = '' then
      result.DESC_MAO_OBRA := result.MAO_OBRA;
    if trim(result.FERIAS) <> '' then
      result.DESC_FERIAS := Ache_Desc2(result.FERIAS);
    if trim(result.DECIMO) <> '' then
      result.DESC_DECIMO := Ache_Desc2(result.DECIMO);
    if trim(result.FGTS) <> '' then
      result.DESC_FGTS := Ache_Desc2(result.FGTS);
    if trim(result.INSS) <> '' then
      result.DESC_INSS := Ache_Desc2(result.INSS);
    if trim(result.INDEZ) <> '' then
      result.DESC_INDEZ := Ache_Desc2(result.INDEZ);
  end;
  if (result.ESTOQUE = '') and (result.ESTOQUE = '') then
  begin
    result.ESTOQUE := 'Codigo Ignorado';
  end
  else
  begin
    result.DESC_ESTOQUE := Ache_Desc2(result.ESTOQUE);
  end;

end;

procedure TFrmEdFazPlano.Filtro_Servico;
var
  i, j, ind, indnum, indser, z: Integer;
  tret: boolean;
  oServ: TREgServico;
  tactive, tactive2: boolean;
  inicio: TDateTime;
  Ano, Mes, Dia: word;
  localobjContabil: TObjContabil;

begin
  ListaServico.Clear;
  // ((mao_obra <> '') or (estoque <> '')) and
  QrGleba := DevolveQuery
    ('select faz.id as id_faz, cod,glebas.DESCRI,setor, descfaz,mao_obra,estoque,ferias,decimo,inss,fgts,indez,tipo from glebas,'
    + ' fazend faz where (glebas.cod = faz.codfaz) ' +
    ' and   (alltrim(dtos(glebas.fim)) = '''') ', dmadofinan.PATH_TRABALHO,
    '', QrGleba);

  QrSetor := DevolveQuery
    ('select fazend.id as id_faz,cod,Setores.DESCRI, descfaz,mao_obra,estoque,ferias,decimo,inss,fgts,indez,tipo  '+
    'from Setores,'
    + 'Fazend  where (Setores.cod+''00'' = fazend.codfaz) ' +
    ' and  (alltrim(dtos(setores.fim)) = '''') order by cod',
    dmadofinan.PATH_TRABALHO, '', QrSetor);

  with QrSetor do
  begin
    First;
    while not(Eof = true) do
    begin

      localobjContabil := TObjContabil.Create;
      // PegFormatoContabil(FieldbyName('COD').asString,'');
      localobjContabil.ID_FAZ := FieldbyName('ID_FAZ').asInteger;
      localobjContabil.GERMAO_OBRA := FieldbyName('MAO_OBRA').asString;
      localobjContabil.MAO_OBRA := FieldbyName('MAO_OBRA').asString;
      localobjContabil.FERIAS := FieldbyName('FERIAS').asString;
      localobjContabil.DECIMO := FieldbyName('DECIMO').asString;
      localobjContabil.INSS := FieldbyName('INSS').asString;
      localobjContabil.INDEZ := FieldbyName('INDEZ').asString;
      localobjContabil.FGTS := FieldbyName('FGTS').asString;
      localobjContabil.ESTOQUE := FieldbyName('ESTOQUE').asString;
      localobjContabil.GERESTOQUE := FieldbyName('ESTOQUE').asString;
      localobjContabil := PegDesc2(localobjContabil);

      oServ := TREgServico.Create;
      with oServ do
      begin
        codigo := FieldbyName('COD').asString;
        descricao := FieldbyName('DESCRI').asString;
        objContabil := localobjContabil;
      end;
      ListaServico.AddObject(FieldbyName('COD').asString, oServ);
      QrGleba.Filter := '(SETOR = ''' + QrSetor.FieldbyName('COD')
        .asString + ''')';
      QrGleba.Filtered := true;
      with QrGleba do
      begin
        while not Eof do
        begin
          if copy(FieldbyName('COD').asString, 3, 2) = '00' then
          begin
            next;
            continue;
          end;
          localobjContabil := TObjContabil.Create;
          localobjContabil.ID_FAZ := FieldbyName('ID_FAZ').asInteger;
          localobjContabil.GERMAO_OBRA := FieldbyName('MAO_OBRA').asString;
          localobjContabil.MAO_OBRA := FieldbyName('MAO_OBRA').asString;
          localobjContabil.FERIAS := FieldbyName('FERIAS').asString;
          localobjContabil.DECIMO := FieldbyName('DECIMO').asString;
          localobjContabil.INSS := FieldbyName('INSS').asString;
          localobjContabil.INDEZ := FieldbyName('INDEZ').asString;
          localobjContabil.FGTS := FieldbyName('FGTS').asString;
          localobjContabil.ESTOQUE := FieldbyName('ESTOQUE').asString;
          localobjContabil.GERESTOQUE := FieldbyName('ESTOQUE').asString;
          localobjContabil := PegDesc2(localobjContabil);
          oServ := TREgServico.Create;
          with oServ do
          begin
            EGleba := true;
            codigo := FieldbyName('COD').asString;
            descricao := FieldbyName('DESCRI').asString;
            objContabil := localobjContabil;
          end;
          ListaServico.AddObject(FieldbyName('COD').asString, oServ);
          next;
        end;
        Filtered := false;

      end;
      next;
    end;
    close;
  end;
  // Desdobramento do Relatorio (deve ser comum para as 3 oriens de Mao de Obra

end;

procedure TFrmEdFazPlano.sbConsultaClick(Sender: TObject);
var
  vcursor: TCursor;
begin
  vcursor := Screen.cursor;
  Screen.cursor := CRHourGlass;
  Screen.cursor := vcursor;

  Filtro_Servico;

  if (ListaServico.Count > 0) then
  begin
    sbNovoCentro.Enabled := true;
    sbNovo.Enabled := true;
    sbExclui.Enabled := true;

    MonteStringGrid;
    sgRelatorio.SetFocus;

  end
  else
  begin
    sbNovoCentro.Enabled := false;

    sbNovo.Enabled := false;
    sbExclui.Enabled := false;

  end;
  // transfere.Enabled := false;
end;

procedure TFrmEdFazPlano.MonteStringGrid;
var
  i, ind, ind1, colunas, linhas, j: Integer;

  ponto: Tpoint;
  col_fixas: Integer;
  oReg: TRegRelatorio;

  oServ: TREgServico;

  indnum, indser: Integer;

  oCheque: TRegistroFin;

begin


  // PnString.Visible := true;

  col_fixas := 1;

  with sgRelatorio do
  begin
    Enabled := false;
    visible := false;
    Width := 20;
    SBCabecalho.visible := false;
    SBCabecalho.Width := 0;
    SBCabecalho.Panels.Items[0].Width := 0;

    SBCabecalho.Panels.Items[1].Width := 0;

    SBCabecalho.Left := Left;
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

    ColCount := col_fixas + _INDEZ;

    Cells[colunas, linhas] := 'FAZENDAS/GLEBAS ';
    ColWidths[colunas] := 30 * ponto.x;
    INC(colunas, 1);

    Cells[colunas, linhas] := completestring(Canvas, 'MAO DE OBRA ',
      ColWidths[colunas], false);
    ColWidths[colunas] := 25 * ponto.x;
    INC(colunas, 1);

    Cells[colunas, linhas] := completestring(Canvas, 'ESTOQUE',
      ColWidths[colunas], false);
    ColWidths[colunas] := 22 * ponto.x;
    INC(colunas, 1);

    Cells[colunas, linhas] := completestring(Canvas, 'FERIAS',
      ColWidths[colunas], false);
    ColWidths[colunas] := 22 * ponto.x;
    INC(colunas, 1);

    Cells[colunas, linhas] := completestring(Canvas, 'DECIMO',
      ColWidths[colunas], false);
    ColWidths[colunas] := 22 * ponto.x;
    INC(colunas, 1);

    Cells[colunas, linhas] := completestring(Canvas, 'FGTS',
      ColWidths[colunas], false);
    ColWidths[colunas] := 22 * ponto.x;
    INC(colunas, 1);

    Cells[colunas, linhas] := completestring(Canvas, 'INSS',
      ColWidths[colunas], false);
    ColWidths[colunas] := 22 * ponto.x;
    INC(colunas, 1);

    Cells[colunas, linhas] := completestring(Canvas, 'RESCISOES',
      ColWidths[colunas], false);
    ColWidths[colunas] := 22 * ponto.x;
    INC(colunas, 1);

    linhas := FixedRows;
    (ListaServico as TStringList).Sorted := true;

    for ind := 0 to ListaServico.Count - 1 do
    begin
      oServ := TREgServico(ListaServico.Objects[ind]);
      if (RowCount - 1) < linhas then
        RowCount := linhas + 1;
      with oServ do
      begin
        if EGleba then
          Cells[_CODFAZ, linhas] := '   ' + codigo + ' ' + descricao
        else
          Cells[_CODFAZ, linhas] := codigo + ' ' + descricao;

        Cells[_DESCMAO_OBRA, linhas] := objContabil.DESC_MAO_OBRA;
        Cells[_FERIAS, linhas] := objContabil.DESC_FERIAS;
        Cells[_DECIMO, linhas] := objContabil.DESC_DECIMO;
        Cells[_FGTS, linhas] := objContabil.DESC_FGTS;
        Cells[_INSS, linhas] := objContabil.DESC_INSS;
        Cells[_INDEZ, linhas] := objContabil.DESC_INDEZ;
        Cells[_DESCESTOQUE, linhas] := objContabil.DESC_ESTOQUE;
        Objects[0, linhas] := ListaServico.Objects[ind];
      end;
      INC(linhas, 1);
    end;

    Width := 20;
    Height := DefaultRowHeight * RowCount;

    for i := 0 to (ColCount - 1) do
    begin
      Width := Width + ColWidths[i] + 1;
      { if i < (Col_Fixas + 1) then
        begin
        sbTotais.Left := sbTotais.Left + ColWidths[i]+1;
        end; }
    end;
    Enabled := true;
    visible := true;

    ListaServico.Clear;
  end;

end;

procedure TFrmEdFazPlano.sbSaidaClick(Sender: TObject);
begin
  close;
end;

procedure TFrmEdFazPlano.FormClose(Sender: TObject; var Action: TCloseAction);

begin
  Action := caFree;

end;

procedure TFrmEdFazPlano.sbRecalculaClick(Sender: TObject);
begin
  Recalcula := true;
  sbConsulta.Click;
end;

procedure TFrmEdFazPlano.sbImprimeClick(Sender: TObject);

  function ColunaValida(A: array of Integer; numero: Integer): boolean;
  var
    i: Integer;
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

  ColunasDouble: Array [0 .. 12] of Integer;
  i, j, z, g, y: Integer;
  tlinha, tcampo, tempresa: string;

  posicao, tamanholabel, posicao_inicial, tamanho: Integer;
  ponto: Tpoint;

begin

  tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';
{$IFNDEF MLSA}
  tempresa := 'Fazendas Reunidas Vale do Juliana';
{$ENDIF}
  for i := 0 to 12 do
    ColunasDouble[i] := -2;

  for i := 2 to 11 do
    ColunasDouble[i] := i;

  posicao := 0;
  posicao_inicial := sgRelatorio.Left + 1;
{$IFNDEF QR}
  Application.CreateForm(TFrmQrGeral, FrmQrGeral);
  with FrmQrGeral do
  begin
    qrLbEmpresa.Caption := tempresa;

    // if rbRelatorio.ItemIndex = 0 then
    // QrLbRelatorio.Caption := 'RELATORIO INVESTIMENTOS EM ' + DataExtendida(dtData1.Date)
    // + ' REFERENTE A SERVI€OS COPERVALE LTDA.';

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

procedure TFrmEdFazPlano.rbRelatorioClick(Sender: TObject);
begin
  sgRelatorio.visible := false;
end;

procedure TFrmEdFazPlano.sbAltereClick(Sender: TObject);
var
  linhas: Integer;
  oServ: TREgServico;
begin

  if not(sgRelatorio.Row > -1) then
    exit;

  with FormEdicao do
  begin
    CBGlebas.Clear;
    CBGlebas.Text := '';
    if not(sgRelatorio.Row > -1) then
      exit;

    try
      DadosEntrada(1);
      CBSetores.Enabled := false;
      CBGlebas.Enabled := false;
      CBMAOOBRA.Enabled := true;
      CBESTOQUE.Enabled := true;
      CBFERIAS.Enabled := true;
      CBFGTS.Enabled := true;
      CBINSS.Enabled := true;
      CBINDEZ.Enabled := true;

      FormEdicao.activecontrol := FormEdicao.CBMAOOBRA;
      FormEdicao.LBINFORME.Caption := 'ALTERAR';

      if (FormEdicao.ShowModal = mrOK) then
        GraveAltera;

    finally
    end;

  end;

end;

procedure TFrmEdFazPlano.sbNovoCentroClick(Sender: TObject);
var
  linhas: Integer;
  oServ: TREgServico;
begin

  if not(sgRelatorio.Row > -1) then
    exit;

  with FormEdicao do
  begin
    CBGlebas.Clear;
    CBGlebas.Text := '';
    if not(sgRelatorio.Row > -1) then
      exit;

    try

      DadosEntrada(0);
      CBSetores.Enabled := true;
      CBGlebas.Enabled := true;
      CBMAOOBRA.Enabled := true;
      CBESTOQUE.Enabled := true;
      CBFERIAS.Enabled := true;
      CBFGTS.Enabled := true;
      CBINSS.Enabled := true;
      CBINDEZ.Enabled := true;
      FormEdicao.LBINFORME.Caption := 'NOVO';
      FormEdicao.activecontrol := FormEdicao.CBSetores;
      if (FormEdicao.ShowModal = mrOK) then
        GraveNovo;

    finally
      // form.Destroy;

    end;

  end;

end;

procedure TFrmEdFazPlano.sbExcluiClick(Sender: TObject);
var
  linhas: Integer;
  oServ: TREgServico;
begin

  if not(sgRelatorio.Row > -1) then
    exit;

  with FormEdicao do
  begin
    CBGlebas.Clear;
    CBGlebas.Text := '';
    if not(sgRelatorio.Row > -1) then
      exit;

    try
      DadosEntrada(2);
      CBSetores.Enabled := false;
      CBGlebas.Enabled := false;
      CBMAOOBRA.Enabled := false;
      CBESTOQUE.Enabled := false;
      CBFERIAS.Enabled := false;
      CBFGTS.Enabled := false;
      CBINSS.Enabled := false;
      CBINDEZ.Enabled := false;
      FormEdicao.activecontrol := FormEdicao.btnOk;
      FormEdicao.LBINFORME.Caption := 'EXCLUIR ESTE REGISTRO';
      if (FormEdicao.ShowModal = mrOK) then
        Exclui;

    finally
      // form.Destroy;

    end;

  end;

  //
end;

{ TFrmEdicaoDlg }

procedure TFrmEdicaoDlg.CBGlebasEnter(Sender: TObject);
begin
  with Sender as TComboBox do
    if (Items.Count > 0) then
      exit;
  if Verifique_Cod(CBSetores, copy(CBSetores.Text, 1, TAM_SETOR)) = -1 then
    exit;
  Preencha_CbCentro(TCustomComboBox(Sender),
    TObjDoc(CBSetores.Items.Objects[CBSetores.ItemIndex]).tdoc);

end;

procedure TFrmEdicaoDlg.CBSetoresChange(Sender: TObject);
begin
  CBGlebas.Clear;
  CBGlebas.Text := '';
end;

procedure TFrmEdicaoDlg.Exclui;
var
  // qrFazenda: TADODataSet;
  oServ: TREgServico;
  linhas: Integer;
  qrPesquisa: TADODataSet;
  ret: boolean;
  str, diretorio: string;
  AdoGrave: TADODataSet;
begin

  qrPesquisa := TADODataSet.Create(self);
  oServ := TREgServico(FrmEdFazPlano.sgRelatorio.Objects[0,
    FrmEdFazPlano.sgRelatorio.Row]);

  if(oServ.codigo.Length) = 2 then
  begin // verifique se existem glebas subordinadas...
    qrPesquisa := DevolveQuery('SELECT * FROM FAZEND WHERE CODFAZ LIKE ''' +
      copy(oServ.codigo, 1, 2) + '%' + '''', dmadofinan.PATH_TRABALHO, '',
      qrPesquisa);
    with qrPesquisa do
    begin
      ret := false;
      while (not Eof) and (not ret) do
      begin
        if (copy(FieldbyName('codfaz').asString, 1, 2) = copy(oServ.codigo, 1,
          2)) and (copy(FieldbyName('codfaz').asString, 3, 2) <> '00') then
        begin
          ret := true;
          continue;
        end;
        next;
      end;

      Destroy;
      if ret then
      begin
        showmessage('Delete Primeiro os Centros do Setor: ' + oServ.codigo);
        exit;
      end;
    end;
  end;

  { //  oServ := TREgServico.Create; // (ListaServico.Objects[index]);
    if trim(CBGlebas.Text) = '' then
    begin
    oServ.EGleba := false;
    oServ.codigo := copy(CBSetores.Text, 1, 2) + '00';
    qrPesquisa := DevolveQuery('SELECT * FROM FAZEND WHERE CODFAZ LIKE ''' +
    copy(oServ.codigo, 1, 2) + '%' + '''', dmadofinan.PATH_TRABALHO, '',
    qrPesquisa);
    with qrPesquisa do
    begin
    ret := false;
    while (not Eof) and (not ret) do
    begin
    if (copy(FieldbyName('codfaz').asString, 1, 2) = copy(oServ.codigo, 1,
    2)) and (copy(FieldbyName('codfaz').asString, 3, 2) <> '00') then
    begin
    ret := true;
    continue;
    end;
    next;
    end;

    Destroy;
    if ret then
    begin
    showmessage('Delete Primeiro os Centros do Setor: ' + oServ.codigo);
    exit;
    end;
    end;
    end
    else
    begin
    oServ.EGleba := true;
    oServ.codigo := copy(CBGlebas.Text, 1, 4);
    oServ.descricao := copy(CBGlebas.Items[CBGlebas.ItemIndex], 4, 25);
    end;

  }

  // oServ := TREgServico(FrmEdFazPlano.sgRelatorio.Objects[0,
  // FrmEdFazPlano.sgRelatorio.Row]);

  diretorio := dmadofinan.PATH_TRABALHO;
  str := 'DELETE FROM FAZEND  WHERE (ID = ' +
    oServ.objContabil.ID_FAZ.ToString() + ')';

  if not GenericoAdoEdite(str, diretorio) then
  begin
    showmessage('Problemas na Exclusao da tabela FAZEND ');
    exit;
  end;

  // altera e dá o refresh nesta linha
  linhas := FrmEdFazPlano.sgRelatorio.Row;

  FrmEdFazPlano.sgRelatorio.Rows[FrmEdFazPlano.sgRelatorio.Row].Clear;
  FrmEdFazPlano.sgRelatorio.Objects[0, FrmEdFazPlano.sgRelatorio.Row] := nil;
  // FrmEdFazPlano.sgrelatorio.Refresh;
  ReDesenheStringGrid;
  linhas := linhas - 1;
  if linhas > (FrmEdFazPlano.sgRelatorio.RowCount - 1) then
    linhas := (FrmEdFazPlano.sgRelatorio.RowCount - 1);
  if linhas < (FrmEdFazPlano.sgRelatorio.FixedRows) then
    linhas := FrmEdFazPlano.sgRelatorio.FixedRows;

  FrmEdFazPlano.sgRelatorio.Row := linhas;

end;

procedure TFrmEdicaoDlg.GraveAltera;
var
  // qrFazenda: Tquery;
  oServ: TREgServico;
  linhas: Integer;
  str, diretorio: string;
  AdoGrave: TADODataSet;
begin
  oServ := TREgServico(FrmEdFazPlano.sgRelatorio.Objects[0,
    FrmEdFazPlano.sgRelatorio.Row]);

  oServ.objContabil.DESC_MAO_OBRA := CBMAOOBRA.Text;
  oServ.objContabil.DESC_ESTOQUE := CBESTOQUE.Text;
  oServ.objContabil.DESC_FERIAS := CBFERIAS.Text;
  oServ.objContabil.DESC_DECIMO := CBDECIMO.Text;
  oServ.objContabil.DESC_FGTS := CBFGTS.Text;
  oServ.objContabil.DESC_INSS := CBINSS.Text;
  oServ.objContabil.DESC_INDEZ := CBINDEZ.Text;

  oServ.objContabil.MAO_OBRA := Ache_Emissor(CBMAOOBRA.Text);
  oServ.objContabil.ESTOQUE := Ache_Emissor(CBESTOQUE.Text);
  oServ.objContabil.FERIAS := Ache_Emissor(CBFERIAS.Text);
  oServ.objContabil.DECIMO := Ache_Emissor(CBDECIMO.Text);
  oServ.objContabil.FGTS := Ache_Emissor(CBFGTS.Text);
  oServ.objContabil.INSS := Ache_Emissor(CBINSS.Text);
  oServ.objContabil.INDEZ := Ache_Emissor(CBINDEZ.Text);

  diretorio := dmadofinan.PATH_TRABALHO;

  AdoGrave := TADODataSet.Create(self);
  str := 'SELECT * FROM FAZEND WHERE ID = ' +
    oServ.objContabil.ID_FAZ.ToString();

  AdoGrave := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', AdoGrave);
  if (AdoGrave.RecordCount = 0) then
  begin
    showmessage('ID do FAZEND???');
    exit;
  end;

  AdoGrave.Edit;
  AdoGrave.FieldbyName('MAO_OBRA').asString := oServ.objContabil.MAO_OBRA;
  AdoGrave.FieldbyName('ESTOQUE').asString := oServ.objContabil.ESTOQUE;
  AdoGrave.FieldbyName('FERIAS').asString := oServ.objContabil.FERIAS;
  AdoGrave.FieldbyName('DECIMO').asString := oServ.objContabil.DECIMO;
  AdoGrave.FieldbyName('INSS').asString := oServ.objContabil.INSS;
  AdoGrave.FieldbyName('FGTS').asString := oServ.objContabil.FGTS;
  AdoGrave.FieldbyName('INDEZ').asString := oServ.objContabil.INDEZ;
  GraveRegistro(AdoGrave, dmadofinan.PATH_TRABALHO, 'FAZEND');
  AdoGrave.Post;
  { str := 'update FAZEND set  MAO_OBRA = ''' + oServ.objContabil.MAO_OBRA +
    ''', ' + ' ESTOQUE = ''' + oServ.objContabil.ESTOQUE + ''' ,' +
    ' FERIAS = ''' + oServ.objContabil.FERIAS + ''', ' + ' DECIMO =  ''' +
    oServ.objContabil.DECIMO + ''',' + ' INSS = ''' + oServ.objContabil.INSS +
    ''', ' + ' FGTS = ''' + oServ.objContabil.FGTS + ''',' + ' INDEZ = ''' +
    oServ.objContabil.INDEZ + ''' ' + '  where CODFAZ = ''' +
    copy(oServ.codigo, 1, 2) + '00' + ''' ';

    if not GenericoAdoEdite(str, diretorio) then
    begin
    showmessage('Problemas na Alteracao da tabela FAZEND');
    exit;
    end;
  }
  // altera e dá o refresh nesta linha
  with FrmEdFazPlano.sgRelatorio do
  begin
    // linhas := linhas + FixedRows;
    Cells[_DESCMAO_OBRA, Row] := oServ.objContabil.DESC_MAO_OBRA;
    Cells[_FERIAS, Row] := oServ.objContabil.DESC_FERIAS;
    Cells[_DECIMO, Row] := oServ.objContabil.DESC_DECIMO;
    Cells[_FGTS, Row] := oServ.objContabil.DESC_FGTS;
    Cells[_INSS, Row] := oServ.objContabil.DESC_INSS;
    Cells[_INDEZ, Row] := oServ.objContabil.DESC_INDEZ;
    Cells[_DESCESTOQUE, Row] := oServ.objContabil.DESC_ESTOQUE;
    Objects[0, Row] := oServ;
  end;
  // ReDesenheStringGrid;
  FrmEdFazPlano.sgRelatorio.Refresh;

end;

procedure TFrmEdicaoDlg.GraveNovo;
var
  qrFazenda, qrPesquisa: TADODataSet;
  oServ: TREgServico;
  linhas: Integer;
  str, diretorio, tcodfaz: string;
  AdoGrave: TADODataSet;
begin

  qrPesquisa := TADODataSet.Create(self);

  oServ := TREgServico.Create; // (ListaServico.Objects[index]);
  if trim(CBGlebas.Text) = '' then
  begin
    oServ.EGleba := false;
    oServ.codigo := copy(CBSetores.Text, 1, 2) + '00';
    oServ.descricao := copy(CBSetores.Items[CBSetores.ItemIndex], 4, 25);
  end
  else
  begin
    oServ.EGleba := true;
    oServ.codigo := copy(CBGlebas.Text, 1, 4);
    oServ.descricao := copy(CBGlebas.Items[CBGlebas.ItemIndex], 6, 25);
  end;

  if oServ.EGleba then
    qrPesquisa := DevolveQuery('Select * from FAZEND WHERE CODFAZ = ''' +
      oServ.codigo + '''', dmadofinan.PATH_TRABALHO, '', qrPesquisa)
  else
    qrPesquisa := DevolveQuery('Select * from FAZEND WHERE CODFAZ = ''' +
      copy(oServ.codigo, 1, 2) + '00' + '''', dmadofinan.PATH_TRABALHO, '',
      qrPesquisa);
  if (not qrPesquisa.Eof) or (qrPesquisa.RecordCount > 0) then
  begin

    showmessage('Conta ' + oServ.codigo + ' já existe no FAZEND.DBF ');
    exit;
  end;

  oServ.objContabil := TObjContabil.Create;
  oServ.objContabil.DESC_MAO_OBRA := CBMAOOBRA.Text;
  oServ.objContabil.DESC_ESTOQUE := CBESTOQUE.Text;
  oServ.objContabil.DESC_FERIAS := CBFERIAS.Text;
  oServ.objContabil.DESC_DECIMO := CBDECIMO.Text;
  oServ.objContabil.DESC_FGTS := CBFGTS.Text;
  oServ.objContabil.DESC_INSS := CBINSS.Text;
  oServ.objContabil.DESC_INDEZ := CBINDEZ.Text;

  oServ.objContabil.MAO_OBRA := Ache_Emissor(CBMAOOBRA.Text);
  oServ.objContabil.ESTOQUE := Ache_Emissor(CBESTOQUE.Text);
  oServ.objContabil.FERIAS := Ache_Emissor(CBFERIAS.Text);
  oServ.objContabil.DECIMO := Ache_Emissor(CBDECIMO.Text);
  oServ.objContabil.FGTS := Ache_Emissor(CBFGTS.Text);
  oServ.objContabil.INSS := Ache_Emissor(CBINSS.Text);
  oServ.objContabil.INDEZ := Ache_Emissor(CBINDEZ.Text);

  if oServ.EGleba then
    tcodfaz := oServ.codigo
  else
    tcodfaz := copy(oServ.codigo, 1, 2) + '00';

  AdoGrave := TADODataSet.Create(self);
  str := 'SELECT * FROM FAZEND WHERE ID = null ';
  AdoGrave := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', AdoGrave);

  AdoGrave.Insert;
  AdoGrave.FieldbyName('CODFAZ').asString := tcodfaz;
  AdoGrave.FieldbyName('DESCFAZ').asString := oServ.descricao;
  AdoGrave.FieldbyName('MAO_OBRA').asString := oServ.objContabil.MAO_OBRA;
  AdoGrave.FieldbyName('ESTOQUE').asString := oServ.objContabil.ESTOQUE;
  AdoGrave.FieldbyName('FERIAS').asString := oServ.objContabil.FERIAS;
  AdoGrave.FieldbyName('DECIMO').asString := oServ.objContabil.DECIMO;
  AdoGrave.FieldbyName('INSS').asString := oServ.objContabil.INSS;
  AdoGrave.FieldbyName('FGTS').asString := oServ.objContabil.FGTS;
  AdoGrave.FieldbyName('INDEZ').asString := oServ.objContabil.INDEZ;

  GraveRegistro(AdoGrave, dmadofinan.PATH_TRABALHO, 'FAZEND');
  AdoGrave.Post;

  oServ.objContabil.ID_FAZ := AdoGrave.FieldbyName('ID').asInteger;

  {
    diretorio := dmadofinan.PATH_TRABALHO;
    str := 'INSERT INTO FAZEND (CODFAZ,DESCFAZ,MAO_OBRA,ESTOQUE ,' +
    ' FERIAS,DECIMO,' + ' INSS,  FGTS,' + ' INDEZ ) VALUES (''' + tcodfaz +
    '''+,''' + oServ.descricao + ''',''' + oServ.objContabil.MAO_OBRA + ''',' +
    '''' + oServ.objContabil.ESTOQUE + ''',' + ' ''' + oServ.objContabil.FERIAS
    + ''',''' + oServ.objContabil.DECIMO + ''',' + ' ''' +
    oServ.objContabil.INSS + ''',''' + oServ.objContabil.FGTS + ''',' + ' ''' +
    oServ.objContabil.INDEZ + ''') ';

    // altera e dá o refresh nesta linha

    if not GenericoAdoEdite(str, diretorio) then
    begin
    showmessage('Problemas na Inserção da tabela FAZEND');
    exit;
    end;

  }
  // FrmEdFazPlano.ListaServico.AddObject(oserv.codigo,oserv);

  with FrmEdFazPlano.sgRelatorio do
  begin
    linhas := Row + 1;
    if (RowCount - 1) < linhas then
      RowCount := linhas + 1;

    if oServ.EGleba then
      Cells[_CODFAZ, linhas] := '   ' + oServ.codigo + ' ' + oServ.descricao
    else
      Cells[_CODFAZ, linhas] := oServ.codigo + ' ' + oServ.descricao;

    Cells[_DESCMAO_OBRA, linhas] := oServ.objContabil.DESC_MAO_OBRA;
    Cells[_FERIAS, linhas] := oServ.objContabil.DESC_FERIAS;
    Cells[_DECIMO, linhas] := oServ.objContabil.DESC_DECIMO;
    Cells[_FGTS, linhas] := oServ.objContabil.DESC_FGTS;
    Cells[_INSS, linhas] := oServ.objContabil.DESC_INSS;
    Cells[_INDEZ, linhas] := oServ.objContabil.DESC_INDEZ;
    Cells[_DESCESTOQUE, linhas] := oServ.objContabil.DESC_ESTOQUE;
    Objects[0, linhas] := oServ;
  end;
  // FrmEdFazPlano.sgrelatorio.Refresh;

  ReDesenheStringGrid;
  FOR linhas := FrmEdFazPlano.sgRelatorio.FixedRows to FrmEdFazPlano.
    sgRelatorio.RowCount - 1 do
  begin
    if (FrmEdFazPlano.sgRelatorio.Objects[0, linhas] = nil) then
      continue;
    if oServ.codigo = TREgServico(FrmEdFazPlano.sgRelatorio.Objects[0, linhas]).codigo
    then
    begin
      FrmEdFazPlano.sgRelatorio.Row := linhas;
      break;
    end;
  end;

end;

procedure TFrmEdicaoDlg.PesquiseIndexSetor;
var
  oServ: TREgServico;
  linhas: Integer;
begin
  // linhas := index;
  if not(FrmEdFazPlano.sgRelatorio.Row > 0) then
  begin
    CBSetores.ItemIndex := -1;
    exit;
  end;
  oServ := TREgServico(FrmEdFazPlano.sgRelatorio.Objects[0,
    FrmEdFazPlano.sgRelatorio.Row]);
  // TRegServico(ListaServico.Objects[index]);

  linhas := FrmEdFazPlano.sgRelatorio.Row;
  while (linhas > 0) and oServ.EGleba do
  begin
    dec(linhas, 1);
    oServ := TREgServico(FrmEdFazPlano.sgRelatorio.Objects[0, linhas]);
  end;
  if not oServ.EGleba then
  begin
    CBSetores.ItemIndex := CBSetores.Items.indexOf
      (oServ.codigo + ' ' + oServ.descricao);
  end;
end;

procedure TFrmEdFazPlano.CrieFormEdicao;
var
  // frmDialog := TDialog.
  //

  QrPesqDesc2: TADODataSet;
  linhas: Integer;
  oServ: TREgServico;
begin

  FormEdicao := TFrmEdicaoDlg.Create(self);

  QrPesqDesc2 := TADODataSet.Create(self);
  with FormEdicao do
  begin

    Align := alnone;
    Canvas.Font := self.Canvas.Font;
    Caption := '';
    borderIcons := [];
    borderstyle := BsSingle;
    Borderwidth := 2;

    // BorderStyle := bsnone;

    // Tamanho da área cliente do Form

    // POnto := GetAveMaiuscula(Canvas);
    ClientWidth := FrmEdFazPlano.ClientWidth div 2;
    ClientHeight := FrmEdFazPlano.ClientHeight div 2;
    // +MulDiv(1, DialogUnits.Y, 8); //MulDiv(63, DialogUnits.Y, 8);

    Font := self.Font;
    color := self.color;

    Left := 100; // esquerda+left_check; // inicio.Y;
    top := 250;
    // cima+inicio_check; //inicio.X + inicio_linha.top + inicio_check;

    LBINFORME := TLabel.Create(FormEdicao);
    with LBINFORME do
    begin
      parent := FormEdicao;
      Left := 12;
      top := 0;
      Width := 120;
      Height := 12;
      Font.Size := 12;
      TabStop := false;
      Caption := '';
    end;

    LBSETORES := TLabel.Create(FormEdicao);
    with LBSETORES do
    begin
      parent := FormEdicao;
      Left := 12;
      top := 40 - 12;
      Width := 120;
      Height := 10;
      TabStop := false;
      Caption := 'SETOR';
    end;

    CBSetores := TComboBox.Create(FormEdicao);
    with CBSetores do
    begin
      parent := FormEdicao;
      Left := 12;
      top := 40;
      Width := 180;
      Height := 21;
      ItemHeight := 13;
      TabOrder := 1;
    end;

    LBGLEBAS := TLabel.Create(FormEdicao);
    with LBGLEBAS do
    begin
      parent := FormEdicao;
      Left := 215;
      top := 40 - 12;
      Width := 153;
      Height := 21;
      TabStop := false;
      Caption := 'GLEBA';
    end;

    CBGlebas := TComboBox.Create(FormEdicao);
    with CBGlebas do
    begin
      parent := FormEdicao;
      Left := 215;
      top := 40;
      Width := 153;
      Height := 21;
      ItemHeight := 13;
      TabOrder := 2;
      Sorted := true;
      CharCase := ecuppercase;
      onEnter := CBGlebasEnter;
    end;

    with CBSetores do
    begin
      Sorted := true;
      CharCase := ecuppercase;
      onchange := CBSetoresChange;
    end;

    LBMAOOBRA := TLabel.Create(FormEdicao);
    with LBMAOOBRA do
    begin
      parent := FormEdicao;
      Left := 12;
      top := 40 + 40 - 11;
      Width := 120;
      Height := 10;
      TabStop := false;
      Caption := 'MÃO DE OBRA';
    end;

    CBMAOOBRA := TComboBox.Create(FormEdicao);
    with CBMAOOBRA do
    begin
      parent := FormEdicao;
      Left := 12;
      top := 40 + 40;
      Width := 180;
      Height := 21;
      ItemHeight := 13;
      TabOrder := 3;
      Sorted := true;
      CharCase := ecuppercase;

    end;

    LBESTOQUE := TLabel.Create(FormEdicao);
    with LBESTOQUE do
    begin
      parent := FormEdicao;
      Left := 215;
      top := 40 + 40 - 12;
      Width := 120;
      Height := 10;
      TabStop := false;
      Caption := 'ESTOQUE';
    end;

    CBESTOQUE := TComboBox.Create(FormEdicao);
    with CBESTOQUE do
    begin
      parent := FormEdicao;
      Left := 215;
      top := 40 + 40;
      Width := 180;
      Height := 21;
      ItemHeight := 13;
      TabOrder := 4;
      Sorted := true;
      CharCase := ecuppercase;

    end;

    LBFERIAS := TLabel.Create(FormEdicao);
    with LBFERIAS do
    begin
      parent := FormEdicao;
      Left := 12;
      top := (40 * 3) - 12;
      Width := 120;
      Height := 10;
      TabStop := false;
      Caption := 'FERIAS';
    end;
    CBFERIAS := TComboBox.Create(FormEdicao);
    with CBFERIAS do
    begin
      parent := FormEdicao;
      Left := 12;
      top := (40 * 3);
      Width := 180;
      Height := 21;
      ItemHeight := 13;
      TabOrder := 5;
      Sorted := true;
      CharCase := ecuppercase;

    end;

    LBDECIMO := TLabel.Create(FormEdicao);
    with LBDECIMO do
    begin
      parent := FormEdicao;
      Left := 215;
      top := (40 * 3) - 12;
      Width := 120;
      Height := 10;
      TabStop := false;
      Caption := 'DECIMO';
    end;
    CBDECIMO := TComboBox.Create(FormEdicao);
    with CBDECIMO do
    begin
      parent := FormEdicao;
      Left := 215;
      top := (40 * 3);
      Width := 180;
      Height := 21;
      ItemHeight := 13;
      TabOrder := 6;
      Sorted := true;
      CharCase := ecuppercase;

    end;

    LBFGTS := TLabel.Create(FormEdicao);
    with LBFGTS do
    begin
      parent := FormEdicao;
      Left := 12;
      top := (40 * 4) - 12;
      Width := 120;
      Height := 10;
      TabStop := false;
      Caption := 'FGTS';
    end;
    CBFGTS := TComboBox.Create(FormEdicao);
    with CBFGTS do
    begin
      parent := FormEdicao;
      Left := 12;
      top := (40 * 4);
      Width := 180;
      Height := 21;
      ItemHeight := 13;
      TabOrder := 7;
      Sorted := true;
      CharCase := ecuppercase;

    end;

    LBINSS := TLabel.Create(FormEdicao);
    with LBINSS do
    begin
      parent := FormEdicao;
      Left := 215;
      top := (40 * 4) - 12;
      Width := 120;
      Height := 10;
      TabStop := false;
      Caption := 'INSS';
    end;
    CBINSS := TComboBox.Create(FormEdicao);
    with CBINSS do
    begin
      parent := FormEdicao;
      Left := 215;
      top := (40 * 4);
      Width := 180;
      Height := 21;
      ItemHeight := 13;
      TabOrder := 8;
      Sorted := true;
      CharCase := ecuppercase;

    end;

    LBINDEZ := TLabel.Create(FormEdicao);
    with LBINDEZ do
    begin
      parent := FormEdicao;
      Left := 12;
      top := (40 * 5) - 12;
      Width := 120;
      Height := 10;
      TabStop := false;
      Caption := 'RESCISOES';
    end;
    CBINDEZ := TComboBox.Create(FormEdicao);
    with CBINDEZ do
    begin
      parent := FormEdicao;
      Left := 12;
      top := (40 * 5);
      Width := 180;
      Height := 21;
      ItemHeight := 13;
      TabOrder := 9;
      Sorted := true;
      CharCase := ecuppercase;
    end;

    btnOk := TButton.Create(FormEdicao);
    with btnOk do
    begin
      parent := FormEdicao;
      Left := 250;
      top := FormEdicao.ClientHeight - 50;
      Width := 100;
      Height := 21;
      modalresult := mrOK;
      Caption := '&Ok';
    end;

    btnCancel := TButton.Create(FormEdicao);
    with btnCancel do
    begin
      parent := FormEdicao;
      Left := 250 + 105;
      top := FormEdicao.ClientHeight - 50;
      Width := 100;
      Height := 21;
      modalresult := mrCancel;
      Caption := '&Cancele';
    end;

    Preencha_CbSetores(TCustomComboBox(CBSetores)); // funcoes_prev

    QrPesqDesc2 := DevolveQuery(' SELECT DESC2,NUMCONTA FROM PLACON ' +
      ' WHERE  DESC2 IS NOT NULL ORDER BY DESC2 ', dmadofinan.PATH_ESCRITOR, '',
      QrPesqDesc2);

    with QrPesqDesc2 do
    begin
      First;
      CBMAOOBRA.Items.Clear;
      CBESTOQUE.Items.Clear;
      CBDECIMO.Items.Clear;
      CBFERIAS.Items.Clear;

      while not Eof do
      begin
        if (trim(copy(FieldbyName('NUMCONTA').asString, 6, 3)) <> '') and
          (trim(copy(FieldbyName('NUMCONTA').asString, 6, 3)) <> '000') then
        begin
          CBMAOOBRA.Items.add(FieldbyName('Desc2').asString);
          CBESTOQUE.Items.add(FieldbyName('Desc2').asString);
          CBFERIAS.Items.add(FieldbyName('Desc2').asString);
          CBDECIMO.Items.add(FieldbyName('Desc2').asString);
          CBFGTS.Items.add(FieldbyName('Desc2').asString);
          CBINSS.Items.add(FieldbyName('Desc2').asString);
          CBINDEZ.Items.add(FieldbyName('Desc2').asString);

        end;
        // CBListaNum.Items.Add(fieldbyName('Desc2').asString);

        // objGuarde := TObjDoc.Create;
        // objGuarde.tdoc := fieldbyName('NUMCONTA').asString;
        // dbCbCentroCOntab.Items.AddObject(fieldbyName('Desc2').asString,OBJguarde);

        next;
      end;
    end;
    // CBListaNum.Sorted := true;
  end;
  QrPesqDesc2.Destroy;
end;

procedure TFrmEdicaoDlg.ReDesenheStringGrid;
var
  ind: Integer;
begin
  with FrmEdFazPlano do
  begin
    for ind := sgRelatorio.FixedRows to sgRelatorio.RowCount - 1 do
    begin
      if sgRelatorio.Objects[0, ind] <> nil then
        ListaServico.AddObject(TREgServico(sgRelatorio.Objects[0, ind]).codigo,
          sgRelatorio.Objects[0, ind]);

    end;
    MonteStringGrid;

  end;
end;

procedure TFrmEdFazPlano.DadosEntrada(tipo: Integer);
var
  linhas: Integer;
  oServ: TREgServico;
begin

  with FormEdicao do
  begin
    CBGlebas.Clear;
    CBGlebas.Text := '';
    if not(sgRelatorio.Row > -1) then
      exit;
    linhas := sgRelatorio.Row - sgRelatorio.FixedRows;
    oServ := TREgServico(sgRelatorio.Objects[0, sgRelatorio.Row]);
    with oServ do
    begin
      if tipo <> 0 then
      begin
        if not EGleba then
          CBSetores.ItemIndex := CBSetores.Items.indexOf
            (codigo + ' ' + descricao)
        else
        begin
          PesquiseIndexSetor; // (linhas,ListaServico);
          Preencha_CbCentro(TCustomComboBox(CBGlebas),
            TObjDoc(CBSetores.Items.Objects[CBSetores.ItemIndex]).tdoc);
          CBGlebas.ItemIndex := CBGlebas.Items.indexOf
            (codigo + ' ' + descricao);
        end;
        with CBMAOOBRA do
        begin
          ItemIndex := Items.indexOf(objContabil.DESC_MAO_OBRA);
        end;
        with CBESTOQUE do
        begin
          ItemIndex := Items.indexOf(objContabil.DESC_ESTOQUE);
        end;
        with CBFERIAS do
        begin
          ItemIndex := Items.indexOf(objContabil.DESC_FERIAS);
        end;
        with CBDECIMO do
        begin
          ItemIndex := Items.indexOf(objContabil.DESC_DECIMO);
        end;
        with CBFGTS do
        begin
          ItemIndex := Items.indexOf(objContabil.DESC_FGTS);
        end;
        with CBINSS do
        begin
          ItemIndex := Items.indexOf(objContabil.DESC_INSS);
        end;
        with CBINDEZ do
        begin
          ItemIndex := Items.indexOf(objContabil.DESC_INDEZ);
        end;
      end
      else
      begin
        CBSetores.ItemIndex := -1;
        CBGlebas.ItemIndex := -1;
        with CBMAOOBRA do
        begin
          ItemIndex := -1;
        end;
        with CBESTOQUE do
        begin
          ItemIndex := -1;
        end;
        with CBFERIAS do
        begin
          ItemIndex := -1;
        end;
        with CBDECIMO do
        begin
          ItemIndex := -1;
        end;
        with CBFGTS do
        begin
          ItemIndex := -1;
        end;
        with CBINSS do
        begin
          ItemIndex := -1;
        end;
        with CBINDEZ do
        begin
          ItemIndex := -1;
        end;

      end;

    end;
  end;

end;

end.
