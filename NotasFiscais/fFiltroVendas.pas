unit fFiltroVendas;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  DBCtrls, NumEdit, StdCtrls, Mask, Buttons, ExtCtrls, Db, AdoDB, DBGrids,
  NTableAdo,
  funcoes_obj, funcoesfiltro, funcoes_check, ufuncoes, funcoes_hist,
  fPadraoOk, // funcoes_trab,
  Grids, ComCtrls, funcoes_server, funcoes_conversao;

type
  TfrmFiltroVendas = class(TForm)
    Panel1: TPanel;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    CbProdutos: TComboBox;
    Label1: TLabel;
    Label3: TLabel;
    CbSafra: TComboBox;
    PageControl1: TPageControl;
    TabSheet1: TTabSheet;
    sbTotais: TStatusBar;
    SBCabecalho: TStatusBar;
    sgCompara: TStringGrid;
    TabSaida: TTabSheet;
    sbItensSai: TStatusBar;
    SGItensSai: TStringGrid;
    sbTotItensSai: TStatusBar;
    sbItensEnt: TStatusBar;
    sgItensEnt: TStringGrid;
    sbTotItensEnt: TStatusBar;
    QrContratos: TADODataSet;
    QrEntFiscal: TADODataSet;
    QrSaiFiscal: TADODataSet;
    qrSaldo: TADODataSet;
    qrSaidaFiscal: TADODataSet;
    tabEntrada: TTabSheet;
    Label2: TLabel;
    medDataDe: TMaskEdit;
    medDataAte: TMaskEdit;
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure sbConsultaClick(Sender: TObject);
    // procedure sbLimpaFiltroClick(Sender: TObject);
    // procedure spMontaClick(Sender: TObject);
    procedure sbSaidaClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);

    { Private declarations }

    procedure ApronteSaida(linhaGeral: integer);
    procedure ApronteEntrada(linhaGeral: integer);
    procedure PageControl1Change(Sender: TObject);

    public
      { Public declarations }

      inicio: TDateTime;

      // procedure FiltroMestre;
      // procedure FiltroProdMov(DataSet : TDataSet);

  end;

  TobjProd = Class(TObject)
    cod: string;
    Natura: string;
    Unid_bene: string;
    Conversao: double;
    Parceria: double;
    Reinvest: double;
  end;

  { TRegProd = Class(TObject)
    transp : TDateTime; // maior data campo do lote
    apronte : TDateTime; // data da chegada do lote cacau seco
    Natura : double;
    Benef : double;
    mudou : boolean;
    end; }

  TObjDoc = class(TObject)
    tDoc: string;
    tunid: string;
    ttp: string;
    ttipo: string;
    tprod: string;
  end;

function SituacaoProdOrdem(tprod, tsafra, tcont, tcliente: string;
  tdata: TDateTime; tsdoquant, tsdovalor: double): Boolean;

const
  DATA_Ven = 1;
  CONT_Ven = 2;
  UNID_Ven = 3;
  CLIENTE_Ven = 4;
  QUANT_Ven = 5;
  VALOR_Ven = 6;
  PRECO_Ven = 7;
  SDOQUANT_ven = 8;
  SDOVALOR_ven = 9;
  DOC_ven = 10;

  DATA_EMI_Ent = 1;
  TP_EMISSOR_Ent = 2;
  E_ORIG_Ent = 3;
  FORN_CLI_Ent = 4;
  QUANT_Ent = 5;
  VALOR_Ent = 6;
  VUNIT_Ent = 7;
  DOC_Ent = 8;

  DATA_EMI_Sai = 1;
  TP_EMISSOR_Sai = 2;
  E_ORIG_Sai = 3;
  DOC_Sai = 4;
  QUANT_Sai = 5;
  VALOR_Sai = 6;
  VUNIT_Sai = 7;
  CODIGOF_Sai = 8;

var
  frmFiltroVendas: TfrmFiltroVendas;

implementation

uses u_dmadofinan; // dmtrabalho;

{$R *.DFM}

procedure TfrmFiltroVendas.FormCreate(Sender: TObject);
var

  oProd: TobjProd;

  i: integer;
  ano: integer;
begin

  CbProdutos.Clear;
  dmadofinan.AtualQuery('CATPROD');
  with dmadofinan.QrCatprod do
    begin
      first;
      while not eof do
        begin
          if trim(FieldByName('COD').asString) = '' then
            begin
              next;
              continue;
            end;
          oProd := TobjProd.Create;
          oProd.cod := FieldByName('COD').asString;
          oProd.Natura := FieldByName('NATURA').asString;
          oProd.Unid_bene := FieldByName('Unid_Bene').asString;
          oProd.Conversao := FieldByName('Conversao').asFloat;
          oProd.Parceria := FieldByName('Parceria').asFloat;
          oProd.Reinvest := FieldByName('Reinvest').asFloat;
          CbProdutos.Items.AddObject(FieldByName('DESCRI').asString, oProd);
          next;
        end;
    end;
  if CbProdutos.Items.Count > 0 then
    CbProdutos.ItemIndex := 0;

  CbSafra.Clear;
  ano := strtoint(FormatDateTime('yyyy', Date));

  CbSafra.Items.Add('TODAS');
  ano := ano - 12;
  for i := 0 to 20 do
    CbSafra.Items.Add(inttostr(ano + i));
  CbSafra.ItemIndex := CbSafra.Items.IndexOf(inttostr(ano + 12));

 


end;

procedure TfrmFiltroVendas.FormDestroy(Sender: TObject);
var
  i: integer;
begin
end;

{ function ExisteForm(lClass : TFormClass; var fm_Var):boolean;
  var
  i : integer;
  begin
  result := false;
  for i := 0 to Application.MainForm.MdiChildCount-1 do
  if (Application.MainForm.MdiChildren[i].ClassType = lClass) and
  (Assigned(TForm(fm_var))) and (TForm(fm_var).Name = Application.MainForm.MdiChildren[i].Name) Then
  result := true;

  end; }

procedure TfrmFiltroVendas.sbSaidaClick(Sender: TObject);
begin
  Close;
end;

procedure TfrmFiltroVendas.FormClose(Sender: TObject; var Action: TCloseAction);

begin
  Action := caFree;

end;

procedure TfrmFiltroVendas.sbConsultaClick(Sender: TObject);
var
  tdir, tprod, tsafra,tunid_bene: string;
  i, ind1, colunas, linhas, j: integer;
  velhoCursor: TCursor;
  ponto: Tpoint;

  data1, data2, inicio, fim: TDateTime;
  ano, Mes, Dia: word;
  str: string;
  // Guia : TStringList;
  totquant, totvalor: double;
  totsdoquant, totsdovalor: double;
  tsdoquant, tsdovalor, preco: double;
  QrPreContrato: TADODataSet;

begin
  // pegue o sdo disponivel nas firmas pela ultima atualizacao
  // e
  if CbProdutos.ItemIndex = -1 then
    begin
      ShowMessage('Defina Produto');
      exit;
    end;
  if CbSafra.ItemIndex = -1 then
    begin
      ShowMessage('Defina Safra');
      exit;
    end;
 // Alterado em NOV 2023
  if (medDataDe.Text <> '  /  /    ') and (medDataAte.Text <> '  /  /    ') then
  begin
    try
      data1 := StrToDate(medDataDe.Text);
      data2 := StrToDate(medDataAte.Text);
    except
      ShowMessage('Informe Periodo Incorreto');
      exit;
    end;
    if data1 > data2 then
    begin
      ShowMessage('Informe Periodo Incorreto');
      exit;
    end;
  end
  else
  begin
    ShowMessage('Informe Periodo Completo');
    exit;
  end;



  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  // try
  tprod := '';
  if (CbProdutos.ItemIndex > -1) then
    tprod := TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).cod
  else
    begin
      ShowMessage('Produto Não Selecionao');
      Screen.Cursor := velhoCursor;
      exit;
    end;

  tsafra := '';
  if (CbSafra.ItemIndex > -1) then
    tsafra := CbSafra.Items[CbSafra.ItemIndex];

  { str := 'Select DATA,SAFRA,PROD,QUANT,CONT, VALOR,DOC,FIRMA,PRECO '+
    'CatProd.UNID_BENE as Unidade FROM Vendas '+
    'LEFT OUTER JOIN  ":DBTRABALHO:CatProd" as CatProd ON (Vendas.PROD = CatProd.COD)'
  }



  str := 'Select vendas.DATA,vendas.SAFRA,vendas.PROD,vendas.QUANT,vendas.CONT,'
   +' (valor + ISNULL(compl.VALOR_COMPLEM,0)) VALOR,vendas.DOC,vendas.FIRMA,'
   +'  CAST(ROUND((valor + ISNULL(compl.VALOR_COMPLEM,0))/ quant,2) as float) PRECO ' +
    ' FROM Vendas '
      + ' LEFT JOIN  VENDAS_COMPLEM compl ON compl.SAFRA = vendas.safra and compl.PROD = vendas.PROD and compl.CONT = vendas.CONT '
    +' WHERE (vendas.PROD = ''' + tprod + ''') ';
  if tsafra <> 'TODAS' then
    str := str + ' AND (vendas.SAFRA = ''' + tsafra + ''') ';
  if (medDataDe.Text <> '  /  /    ') then
            str := str
            + ' AND (VENDAS.DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy', data1) +
                    ''')  AND CTOD(''' + FormatDateTime('mm/dd/yyyy', data2) +
                    ''') )';

             //+ ' AND (VENDAS.DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy', data1) +
        // ''') ' + ' AND CTOD(''' + FormatDateTime('mm/dd/yyyy', data2) + ''') ) ';                                                                   '' +

  str := str + 'ORDER BY vendas.DATA ';

  // 'LEFT OUTER JOIN  ":DBTRABALHO:CatProd" as CatProd ON (Vendas.PROD = CatProd.COD)'
  QrPreContrato := TADODataSet.Create(self);
  QrPreContrato := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
    QrPreContrato);

  QrContratos.Recordset := nil;
  QrContratos.FieldDefs.Clear;
  QrContratos.Fields.Clear;
  for i := 0 to QrPreContrato.FieldDefs.Count - 1 do
    begin
      QrContratos.FieldDefs.Add(
          QrPreContrato.FieldDefs[i].Name,
          QrPreContrato.FieldDefs[i].DataType,
          QrPreContrato.FieldDefs[i].Size);
    end;
  // acrescentei ID para permitir a exclusao...
  with QrContratos.FieldDefs.AddFieldDef do
    begin
      Name := 'UNIDADE';//'UNID_BENE';
      DataType := ftString;
      Size := 10;
    end;
  QrContratos.CreateDataSet;
  dmadoFinan.AtualQuery('CATPROD');
  dmadoFinan.QrCatProd.Filter := 'COD = '''+tprod+'''';
  dmadoFinan.QrCatProd.Filtered := true;
  tunid_bene := '';
  if dmadoFinan.QrCatProd.RecordCount > 0 then
     tunid_bene := dmadoFinan.QrCatProd.FieldByName('UNID_BENE').AsString;
  dmadoFinan.QrCatProd.Filtered := false;
  while not QrPreContrato.eof do
    begin
      QrContratos.Insert;
      for i := 0 to QrPreContrato.FieldCount - 1 do
        begin
          if (QrContratos.FieldDefs.IndexOf(QrPreContrato.Fields[i]
            .DisplayName) < 0) then
            continue;
          if (QrPreContrato.Fields[i].FieldKind = fkdata) then
            QrContratos.FieldByName(QrPreContrato.Fields[i].DisplayName).Value
              := QrPreContrato.Fields[i].Value;
        end;
      QrContratos.FieldByName('UNIDADE').AsString := tunid_bene;
      QrContratos.Post;
      QrPreContrato.next;
    end;
  QrPreContrato.Destroy;
  QrContratos.first;
  with sgCompara do
    begin
      totquant := 0;
      totvalor := 0;
      enabled := false;
      visible := false;
      sbTotais.visible := false;
      ponto := GetAveCharSize(Canvas);
      for ind1 := 0 to RowCount - 1 do
        Rows[ind1].Clear;
      for ind1 := 0 to ColCount - 1 do
        Cols[ind1].Clear;

      ColCount := DOC_ven + 1; // data ,produto, entrega, fecha, saldo
      FixedRows := 1;
      FixedCols := 1;
      // ponto.x := 6;
      RowCount := 2;
      // tam da coluna fixa
      ColWidths[0] := ponto.x;
      // Montagem do cabecário de 2 linhas
      // ind2
      colunas := 1;
      linhas := 0;

      Cells[colunas, linhas] := '  Data  ';
      ColWidths[colunas] := 12 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := 'N.Ordem';
      ColWidths[colunas] := 8 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := 'Unidade';
      ColWidths[colunas] := 12 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := 'Cliente';
      ColWidths[colunas] := 9 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := '  Quantidade';
      ColWidths[colunas] := 12 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := '  Valor (R$)';
      ColWidths[colunas] := 12 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := '  Preco (R$)';
      ColWidths[colunas] := 12 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := ' Sdo(Quant.)';
      ColWidths[colunas] := 12 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := 'Sdo(Valor R$)';
      ColWidths[colunas] := 12 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := 'Documento';
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      colunas := FixedCols;

      linhas := FixedRows;

      //
      {

      }
      totsdoquant := 0;
      totsdovalor := 0;
      totquant := 0;
      totvalor := 0;

      while not(QrContratos.eof) do
        begin
          if (RowCount - 1) < linhas then
            RowCount := linhas + 1;

          preco := 0;
          if (QrContratos.FieldByName('QUANT').asFloat <> 0) then
            preco := QrContratos.FieldByName('VALOR').asFloat /
              QrContratos.FieldByName('QUANT').asFloat;

          qrSaldo := DevolveQuery
            ('SELECT SUM(QUANT) as totQuant, SUM(VALOR) as TotValor from ITENSFIS '
            + ' where (PROD = ''' + QrContratos.FieldByName('PROD').asString +
            ''') and  ' + '(FORN_CLI = ''' + QrContratos.FieldByName('FIRMA')
            .asString + ''') and ' + '(CONT = ''' + QrContratos.FieldByName('SAFRA').asString+ QrContratos.FieldByName
            ('CONT').asString + ''' ) ', dmadofinan.PATH_ESCRITOR, '', qrSaldo);
          tsdoquant := QrContratos.FieldByName('QUANT').asFloat;
          tsdovalor := QrContratos.FieldByName('VALOR').asFloat;
          if qrSaldo.RecordCount > 0 then
            begin
              tsdoquant := tsdoquant - qrSaldo.FieldByName('TotQuant').asFloat;
              tsdovalor := tsdovalor - qrSaldo.FieldByName('TotValor').asFloat;
            end;
          // Se os saldos forem diferentes de zero teste
          // // o cacau à ordem
          // qrSaldo.active := false;
          if (tsdoquant <> 0) then
            if SituacaoProdOrdem(QrContratos.FieldByName('PROD').asString,
              tsafra, QrContratos.FieldByName('CONT').asString,
              QrContratos.FieldByName('FIRMA').asString,
              QrContratos.FieldByName('DATA').asDateTime, tsdoquant, tsdovalor)
            then
              begin
                qrSaldo :=
                  DevolveQuery
                  ('SELECT SUM(QUANT) as totQuant, SUM(VALOR) as TotValor from ITENSFIS '
                  + ' where (PROD = ''' + QrContratos.FieldByName('PROD')
                  .asString + ''') and  ' + '(FORN_CLI = ''' +
                  QrContratos.FieldByName('FIRMA').asString + ''') and ' +
                  '(CONT = ''' + QrContratos.FieldByName('SAFRA').asString+ QrContratos.FieldByName('CONT').asString +
                  ''' ) ', dmadofinan.PATH_ESCRITOR, '', qrSaldo);

                tsdoquant := QrContratos.FieldByName('QUANT').asFloat;
                tsdovalor := QrContratos.FieldByName('VALOR').asFloat;
                if qrSaldo.RecordCount > 0 then
                  begin
                    tsdoquant := tsdoquant - qrSaldo.FieldByName
                      ('TotQuant').asFloat;
                    tsdovalor := tsdovalor - qrSaldo.FieldByName
                      ('TotValor').asFloat;
                  end;
                // Se os saldos forem diferentes de zero teste
                // // o cacau à ordem

              end;

          with QrContratos do
            begin
              Cells[DATA_Ven, linhas] := FormatDateTime('dd/mm/yyyy',
                FieldByName('DATA').asDateTime);
              Cells[CONT_Ven, linhas] := FieldByName('CONT').asString;
              Cells[UNID_Ven, linhas] := FieldByName('Unidade').asString;
              Cells[CLIENTE_Ven, linhas] := FieldByName('FIRMA').asString;
              Cells[QUANT_Ven, linhas] :=
                CompleteString(Canvas, floattostrf(FieldByName('Quant').asFloat,
                ffnumber, 12, 2), ColWidths[QUANT_Ven], false);
              Cells[VALOR_Ven, linhas] :=
                CompleteString(Canvas, floattostrf(FieldByName('VALOR').asFloat,
                ffnumber, 12, 2), ColWidths[VALOR_Ven], false);
              Cells[PRECO_Ven, linhas] :=
                CompleteString(Canvas, floattostrf(preco, ffnumber, 12, 2),
                ColWidths[PRECO_Ven], false);
              Cells[SDOQUANT_ven, linhas] :=
                CompleteString(Canvas, floattostrf(tsdoquant, ffnumber, 12, 2),
                ColWidths[SDOQUANT_ven], false);
              Cells[SDOVALOR_ven, linhas] :=
                CompleteString(Canvas, floattostrf(tsdovalor, ffnumber, 12, 2),
                ColWidths[SDOVALOR_ven], false);
              Cells[DOC_ven, linhas] := FieldByName('DOC').asString;
              totsdoquant := totsdoquant + tsdoquant;
              totsdovalor := totsdovalor + tsdovalor;
              totquant := totquant + FieldByName('Quant').asFloat;
              totvalor := totvalor + FieldByName('VALOR').asFloat;

              INC(linhas, 1);

            end;
          QrContratos.next;
        end;

      Width := 30;
      // Height := (DefaultRowHeight * RowCount) + DefaultRowHeight;

      sbTotais.Panels.Clear;
      for i := 0 to 4 do
        sbTotais.Panels.Add;

      sbTotais.Left := Left;
      for i := 0 to (ColCount - 1) do
        begin
          Width := Width + ColWidths[i] + 1;
          if i < CLIENTE_Ven + 1 then
            begin
              sbTotais.Left := sbTotais.Left + ColWidths[i] + 1;
            end;
        end;
      sbTotais.Top := Top + Height + 5;
      sbTotais.Width := 0;
      for i := 0 to (sbTotais.Panels.Count - 1) do
        begin
          sbTotais.Panels.Items[i].Width := ColWidths[CLIENTE_Ven + i + 1] + 1;
          sbTotais.Width := sbTotais.Width + ColWidths[CLIENTE_Ven + i + 1] + 1
        end;
      sbTotais.Panels.Items[0].text := CompleteString(Canvas,
        floattostrf(totquant, ffnumber, 12, 2), ColWidths[QUANT_Ven], false);
      sbTotais.Panels.Items[1].text := CompleteString(Canvas,
        floattostrf(totvalor, ffnumber, 12, 2), ColWidths[VALOR_Ven], false);
      if totquant <> 0 then
        sbTotais.Panels.Items[2].text :=
          CompleteString(Canvas, floattostrf(ptRound(totvalor / totquant, 2),
          ffnumber, 12, 2), ColWidths[SDOQUANT_ven], false);
      sbTotais.Panels.Items[3].text := CompleteString(Canvas,
        floattostrf(totsdoquant, ffnumber, 12, 2),
        ColWidths[SDOQUANT_ven], false);
      sbTotais.Panels.Items[4].text := CompleteString(Canvas,
        floattostrf(totsdovalor, ffnumber, 12, 2),
        ColWidths[SDOVALOR_ven], false);

      enabled := true;
      visible := true;
      sbTotais.visible := true;

    end;

  // Guia.Free;
  Screen.Cursor := velhoCursor;

  QrContratos.first;

end;

procedure TfrmFiltroVendas.PageControl1Change(Sender: TObject);
begin
  with Sender as TPageControl do
    begin
      if UPPERCASE(ActivePage.Name) = 'TABSAIDA' then
        begin
          if sgCompara.RowCount > 0 then
            ApronteSaida(sgCompara.Row);
        end
      else
        begin
          if (UPPERCASE(ActivePage.Name) = 'TABENTRADA') and
            (sgCompara.RowCount > 0) then
            ApronteEntrada(sgCompara.Row);

        end;
    end;

end;

procedure TfrmFiltroVendas.ApronteSaida(linhaGeral: integer);
var
  ponto: Tpoint;
  tprod, tfirma, tsafra_cont: string;
  j, i, ind1, colunas, linhas, nmeses: integer;

  tdata, inicio, fim: TDateTime;
  ano, Mes, Dia: word;
  totquant, totvalor: double;

begin

  // if linhaGeral = -1 then
  linhaGeral := sgCompara.Row;

  if linhaGeral = -1 then
    exit;

  tprod := '';
  if (CbProdutos.ItemIndex > -1) then
    tprod := TObjDoc(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).tDoc
  else
    begin
      ShowMessage('Produto Não Selecionao');
      exit;
    end;

  tfirma := sgCompara.Cells[CLIENTE_Ven, linhaGeral];

  tsafra_cont := '';
  if (CbSafra.ItemIndex > -1) then
    tsafra_cont := CbSafra.Items[CbSafra.ItemIndex];

  tsafra_cont := tsafra_cont + sgCompara.Cells[CONT_Ven, linhaGeral];

  QrSaiFiscal := DevolveQuery('SELECT * from ITENSFIS ' + ' where (PROD = ''' +
    tprod + ''') and  ' + '(FORN_CLI = ''' + tfirma + ''') and  ' + '(CONT = '''
    + tsafra_cont + ''' ) and ' + '(CODIGOF LIKE ''5%'' )  ' +
    'order by Data_EMI ', dmadofinan.PATH_ESCRITOR, '', QrSaiFiscal);
  if QrSaiFiscal.RecordCount < 1 then
    begin
      // SgItensSai.Rows.Clear;
      // sbTotItensSai.visible := false;
      with SGItensSai do
        begin
          enabled := false;
          visible := false;
          sbTotItensSai.visible := false;
          for ind1 := 0 to RowCount - 1 do
            Rows[ind1].Clear;
          for ind1 := 0 to ColCount - 1 do
            Cols[ind1].Clear;
        end;

      exit;
    end;

  with SGItensSai do
    begin
      totquant := 0;
      totvalor := 0;
      enabled := false;
      visible := false;
      sbTotItensSai.visible := false;
      sbTotItensSai.Top := SGItensSai.Parent.Height -
        (sbTotItensSai.Height * 2);
      ponto := GetAveCharSize(Canvas);
      for ind1 := 0 to RowCount - 1 do
        Rows[ind1].Clear;
      for ind1 := 0 to ColCount - 1 do
        Cols[ind1].Clear;

      ColCount := DOC_Ent + 1; // data ,produto, entrega, fecha, saldo
      FixedRows := 1;
      FixedCols := 1;
      // ponto.x := 6;
      RowCount := 2;
      // tam da coluna fixa
      ColWidths[0] := ponto.x;
      // Montagem do cabecário de 2 linhas
      // ind2
      colunas := 1;
      linhas := 0;

      Cells[colunas, linhas] := ' Emissão';
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := 'O/D    ';
      ColWidths[colunas] := 6 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := ' Origem';
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := 'Documento';
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := '  Quantidade';
      ColWidths[colunas] := 12 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := '  Valor (R$)';
      ColWidths[colunas] := 12 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := '  V.Unit.(R$)';
      ColWidths[colunas] := 12 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := 'Cod. Fiscal';
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      colunas := FixedCols;

      linhas := FixedRows;

      //
      {

      }
      totquant := 0;
      totvalor := 0;

      with QrSaiFiscal do
        while not(eof) do
          begin
            if (RowCount - 1) < linhas then
              RowCount := linhas + 1;
            Cells[DATA_EMI_Sai, linhas] := FormatDateTime('dd/mm/yyyy',
              FieldByName('DATA_EMI').asDateTime);
            Cells[TP_EMISSOR_Sai, linhas] := FieldByName('TP_EMISSOR').asString;
            Cells[E_ORIG_Sai, linhas] := FieldByName('E_ORIG').asString;
            Cells[DOC_Sai, linhas] := FieldByName('DOC').asString;
            Cells[QUANT_Sai, linhas] :=
              CompleteString(Canvas, floattostrf(FieldByName('Quant').asFloat,
              ffnumber, 12, 2), ColWidths[QUANT_Sai], false);
            Cells[VALOR_Sai, linhas] :=
              CompleteString(Canvas, floattostrf(FieldByName('VALOR').asFloat,
              ffnumber, 12, 2), ColWidths[VALOR_Sai], false);
            Cells[VUNIT_Sai, linhas] :=
              CompleteString(Canvas, floattostrf(FieldByName('VUNIT').asFloat,
              ffnumber, 12, 2), ColWidths[VALOR_Sai], false);
            Cells[CODIGOF_Sai, linhas] := FieldByName('CODIGOF').asString;
            totquant := totquant + FieldByName('Quant').asFloat;
            totvalor := totvalor + FieldByName('VALOR').asFloat;
            INC(linhas, 1);
            next;
          end;

      Width := 20;
      Height := (DefaultRowHeight * RowCount) + DefaultRowHeight;
      if ((Height + (2 * sbTotItensSai.Height)) > sbTotItensSai.Top) then
        Height := Height - (3 * sbTotItensSai.Height);
      sbTotItensSai.Panels.Clear;
      for i := 0 to 1 do
        sbTotItensSai.Panels.Add;

      sbTotItensSai.Left := Left;
      for i := 0 to (ColCount - 1) do
        begin
          Width := Width + ColWidths[i] + 1;
          if i < DOC_Sai + 1 then
            begin
              sbTotItensSai.Left := sbTotItensSai.Left + ColWidths[i] + 1;
            end;
        end;
      sbTotItensSai.Top := Top + Height + 5;
      sbTotItensSai.Width := 0;
      for i := 0 to (sbTotItensSai.Panels.Count - 1) do
        begin
          sbTotItensSai.Panels.Items[i].Width := ColWidths[DOC_Sai + i + 1] + 1;
          sbTotItensSai.Width := sbTotItensSai.Width + ColWidths
            [DOC_Sai + i + 1] + 1
        end;
      sbTotItensSai.Panels.Items[0].text :=
        CompleteString(Canvas, floattostrf(totquant, ffnumber, 12, 2),
        ColWidths[QUANT_Sai], false);
      sbTotItensSai.Panels.Items[1].text :=
        CompleteString(Canvas, floattostrf(totvalor, ffnumber, 12, 2),
        ColWidths[VALOR_Sai], false);
      // sbTotItensSai.Panels.Items[1].text  := CompleteString(Canvas,floattostrf(totValor,ffnumber,12,2),ColWidths[VALOR_Ent],false);

      enabled := true;
      visible := true;
      sbTotItensSai.visible := true;
      refresh;

    end;

end;

procedure TfrmFiltroVendas.ApronteEntrada(linhaGeral: integer);
var
  ponto: Tpoint;
  tprod, tfirma, tsafra_cont: string;
  j, i, ind1, colunas, linhas, nmeses: integer;
  totquant, totvalor: double;

  tdata, inicio, fim: TDateTime;
  ano, Mes, Dia: word;

begin


  // if linhaGeral = -1 then

  linhaGeral := sgCompara.Row;

  if linhaGeral = -1 then
    exit;

  tprod := '';
  if (CbProdutos.ItemIndex > -1) then
    tprod := TObjDoc(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).tDoc
  else
    begin
      ShowMessage('Produto Não Selecionao');
      exit;
    end;


  tsafra_cont := '';
  if (CbSafra.ItemIndex > -1) then
    tsafra_cont := CbSafra.Items[CbSafra.ItemIndex];

  tsafra_cont := tsafra_cont + sgCompara.Cells[CONT_Ven, linhaGeral];

  QrEntFiscal := DevolveQuery('SELECT * from ITENSFIS ' + ' where (PROD = ''' +
    tprod + ''') and  ' + '(CONT = ''' + tsafra_cont + ''' ) ' +
    'and (CODIGOF = ''122'' ) ' + 'order by Data ', dmadofinan.PATH_ESCRITOR,
    '', QrEntFiscal);

  if QrEntFiscal.RecordCount < 1 then
    begin
      with sgItensEnt do
        begin
          enabled := false;
          visible := false;
          sbTotItensEnt.visible := false;
          for ind1 := 0 to RowCount - 1 do
            Rows[ind1].Clear;
          for ind1 := 0 to ColCount - 1 do
            Cols[ind1].Clear;

        end;

      exit;
    end;
  with sgItensEnt do
    begin
      totquant := 0;
      totvalor := 0;
      enabled := false;
      visible := false;
      sbTotItensEnt.Top := sgItensEnt.Parent.Height -
        (sbTotItensEnt.Height * 2);
      sbTotItensEnt.visible := false;
      ponto := GetAveCharSize(Canvas);
      for ind1 := 0 to RowCount - 1 do
        Rows[ind1].Clear;
      for ind1 := 0 to ColCount - 1 do
        Cols[ind1].Clear;

      ColCount := DOC_Ent + 1; // data ,produto, entrega, fecha, saldo
      FixedRows := 1;
      FixedCols := 1;
      // ponto.x := 6;
      RowCount := 2;
      // tam da coluna fixa
      ColWidths[0] := ponto.x;
      // Montagem do cabecário de 2 linhas
      // ind2
      colunas := 1;
      linhas := 0;

      Cells[colunas, linhas] := ' Emissão';
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := 'O/D    ';
      ColWidths[colunas] := 6 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := ' Origem';
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := 'Destino';
      ColWidths[colunas] := 9 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := '  Quantidade';
      ColWidths[colunas] := 12 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := '  Valor (R$)';
      ColWidths[colunas] := 12 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := '  V.Unit.(R$)';
      ColWidths[colunas] := 12 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := 'Documento';
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      colunas := FixedCols;

      linhas := FixedRows;

      //
      {

      }
      totquant := 0;
      totvalor := 0;

      with QrEntFiscal do
        while not(eof) do
          begin
            if (RowCount - 1) < linhas then
              RowCount := linhas + 1;

            Cells[DATA_EMI_Ent, linhas] := FormatDateTime('dd/mm/yyyy',
              FieldByName('DATA_EMI').asDateTime);
            Cells[TP_EMISSOR_Ent, linhas] := FieldByName('TP_EMISSOR').asString;
            Cells[E_ORIG_Ent, linhas] := FieldByName('E_ORIG').asString;
            Cells[FORN_CLI_Ent, linhas] := FieldByName('FORN_CLI').asString;
            Cells[QUANT_Ent, linhas] :=
              CompleteString(Canvas, floattostrf(FieldByName('Quant').asFloat,
              ffnumber, 12, 2), ColWidths[QUANT_Ent], false);
            Cells[VALOR_Ent, linhas] :=
              CompleteString(Canvas, floattostrf(FieldByName('VALOR').asFloat,
              ffnumber, 12, 2), ColWidths[VALOR_Ent], false);
            Cells[VUNIT_Ent, linhas] :=
              CompleteString(Canvas, floattostrf(FieldByName('VUNIT').asFloat,
              ffnumber, 12, 2), ColWidths[VALOR_Ent], false);
            Cells[DOC_Ent, linhas] := FieldByName('DOC').asString;
            totquant := totquant + FieldByName('Quant').asFloat;
            totvalor := totvalor + FieldByName('VALOR').asFloat;
            INC(linhas, 1);
            next;
          end;

      Width := 20;
      Height := (DefaultRowHeight * RowCount) + DefaultRowHeight;
      if ((Height + (2 * sbTotItensEnt.Height)) > sbTotItensEnt.Top) then
        Height := Height - (3 * sbTotItensEnt.Height);
      sbTotItensEnt.Panels.Clear;
      for i := 0 to 1 do
        sbTotItensEnt.Panels.Add;

      sbTotItensEnt.Left := Left;
      for i := 0 to (ColCount - 1) do
        begin
          Width := Width + ColWidths[i] + 1;
          if i < FORN_CLI_Ent + 1 then
            begin
              sbTotItensEnt.Left := sbTotItensEnt.Left + ColWidths[i] + 1;
            end;
        end;
      sbTotItensEnt.Top := Top + Height + 5;
      sbTotItensEnt.Width := 0;
      for i := 0 to (sbTotItensEnt.Panels.Count - 1) do
        begin
          sbTotItensEnt.Panels.Items[i].Width :=
            ColWidths[FORN_CLI_Ent + i + 1] + 1;
          sbTotItensEnt.Width := sbTotItensEnt.Width + ColWidths
            [FORN_CLI_Ent + i + 1] + 1
        end;
      sbTotItensEnt.Panels.Items[0].text :=
        CompleteString(Canvas, floattostrf(totquant, ffnumber, 12, 2),
        ColWidths[QUANT_Ent], false);
      sbTotItensEnt.Panels.Items[1].text :=
        CompleteString(Canvas, floattostrf(totvalor, ffnumber, 12, 2),
        ColWidths[VALOR_Ent], false);
      // sbTotItensEnt.Panels.Items[1].text  := CompleteString(Canvas,floattostrf(totValor,ffnumber,12,2),ColWidths[VALOR_Ent],false);

      enabled := true;
      visible := true;
      sbTotItensEnt.visible := true;

    end;

end;

function SituacaoProdOrdem(tprod, tsafra, tcont, tcliente: string;
  tdata: TDateTime; tsdoquant, tsdovalor: double): Boolean;

var
  tot_quant: double;
  tot_valor, necessita1, necessita2, sobra1, sobra2: double;
  //
  adoItensFis: TADODataSet;
begin
  result := false;
  adoItensFis := TADODataSet.Create(nil);
  adoItensFis := DevolveQuery('Select * from itensfis where (PROD = ''' + tprod
    + ''') AND (ALLTRIM(CONT) = '''') ' +
    ' ORDER BY PROD,CONT,DATA_EMI,E_ORIG ', dmadofinan.PATH_ESCRITOR, '',
    adoItensFis);

  with adoItensFis do
    begin
      tot_valor := 0;
      tot_quant := 0;
      while not eof do
        begin
          if (FieldByName('FORN_CLI').asString = tcliente) and
            (FieldByName('DATA').asDateTime <= tdata) and
            (FieldByName('CODIGOF').asString = '599') then
            begin
              if (tsdoquant >= (tot_quant + FieldByName('QUANT').asFloat)) then
                begin
                  tot_quant := tot_quant + FieldByName('QUANT').asFloat;
                  tot_valor := tot_valor + FieldByName('VALOR').asFloat;
                  edit;
                  FieldByName('CONT').asString := tsafra + tcont;
                  GraveRegistro(adoItensFis, dmadofinan.PATH_ESCRITOR,
                    'ITENSFIS');
                  Post;
                  result := true;
                  // tbuff += L2BIN(RECNO())
                end
              else
                begin

                  necessita1 := (tsdoquant - tot_quant);
                  // sdo necessario para comp. nota
                  necessita2 :=
                    ptRound(((FieldByName('VALOR').asFloat /
                    FieldByName('QUANT').asFloat) * necessita1), 2);
                  if necessita1 <= 0 then
                    break;
                  sobra1 := FieldByName('QUANT').asFloat - necessita1;
                  sobra2 := FieldByName('VALOR').asFloat - necessita2;
                  edit;
                  FieldByName('CONT').asString := tsafra + tcont;
                  FieldByName('QUANT').asFloat := necessita1;
                  FieldByName('VALOR').asFloat := necessita2;
                  GraveRegistro(adoItensFis, dmadofinan.PATH_ESCRITOR,
                    'ITENSFIS');
                  Post;
                  result := true;
                  if (sobra1 > 0) then
                    begin
                      appendRecord([Fields[0].Value, Fields[1].Value,
                        Fields[2].Value, Fields[3].Value, Fields[4].Value,
                        Fields[5].Value, Fields[6].Value, Fields[7].Value,
                        Fields[8].Value, Fields[9].Value, Fields[10].Value,
                        Fields[11].Value, Fields[12].Value, Fields[13].Value,
                        Fields[14].Value, Fields[15].Value, Fields[16].Value,
                        Fields[17].Value, Fields[18].Value, Fields[19].Value]);
                      edit;
                      FieldByName('QUANT').asFloat := sobra1;
                      FieldByName('VALOR').asFloat := sobra2;
                      GraveRegistro(adoItensFis, dmadofinan.PATH_ESCRITOR,
                        'ITENSFIS');
                      Post;
                    end;
                  tot_quant := tot_quant + FieldByName('QUANT').asFloat;
                  tot_valor := tot_valor + FieldByName('VALOR').asFloat;
                  break;
                end;
            end;
          next;

        end;
      adoItensFis.Destroy;
    end;

end;

{ function Gera2_Complemento(tot_quant,tquant,tprod_Cont)
  LOCAL i,j, necessita := {0,0.00|, tvet, adb, tcampo
  LOCAL sobra := {0,0.00|
  LOCAL n_quant, n_valor, nreg := RECNO()
  LOCAL tbuffer := ""

  GOTO BIN2L(tult)

  necessita[1] := tquant - tot_quant // sdo necessario para comp. nota
  necessita[2] := ROUND( (VALOR/QUANT)* necessita[1],2)

  sobra[1] := QUANT - necessita[1]
  sobra[2] := VALOR - necessita[2]

  adb := ACLONE(DBSTRUCT())
  tvet := {|
  FOR j = 1 TO  LEN(adb)
  tcampo := adb[j,1]
  AADD(tvet,&tcampo)
  NEXT
  DO WHILE !RLOCK(); ENDDO
  FIELD->QUANT := necessita[1]
  FIELD->VALOR := necessita[2]
  //  FIELD->CONT  := SUBS(tprod_Cont,4)
  UNLOCK

  tbuffer := L2BIN( RECNO() )
  IF sobra[1] > 0
  APPEND BLANK
  DO WHILE !RLOCK(); ENDDO
  FOR j = 1 TO LEN(tvet)
  tcampo := adb[j,1]
  REPLACE &tcampo WITH tvet[j]
  NEXT
  FIELD->QUANT :=  sobra[1]
  FIELD->VALOR :=  sobra[2]
  FIELD->CONT  := SPACE(7)
  UNLOCK
  // tbuffer += L2BIN( RECNO() )
  ENDIF
  GOTO nreg
  RETURN(tbuffer)






  {FUNCTION SituacaoProdOrdem(tprod,safra_cont,tcliente,tdata,tsdo,Tvar)
  LOCAL tsele := SELECT(), tord, nreg
  LOCAL tot_quant := 0, tot_valor := 0
  LOCAL adb, tcampo, tvet, j, tbuff := ""
  LOCAL tsdoquant := tsdo[1], tsdovlr := tsdo[2]
  IF !(tsdoQuant > 0)
  RETURN({tsdoQuant,tsdovlr|)
  ENDIF


  SELE (.Arquivos[_ITENSFIS]:Arq_SEle)
  IF !USED()
  .Arquivos[_ITENSFIS]:INicia_Arq()
  ENDIF
  nreg := RECNO()
  tord := INDEXORD()
  SET ORDER TO 3
  // Verifique se Existe lancamento de cacau a ordem // Aqueles
  // que nao tem numero de contrato e que o cliente ‚ o mesmo, e
  // cuja data ‚ inferior ao Valor do Contrato
  // Geralmente esta situa‡ao s¢ ir  ocorrer quando for lancado um novo
  // contrato
  SET SOFTSEEK ON
  SEEK .oB:Vetores[1,.oB:atual]+SPACE(7)
  DO WHILE !EOF() .AND. (.oB:Vetores[1,.oB:atual]+SPACE(7) = PROD+CONT)
  IF (FORN_CLI == tcliente) .AND. (DATA <= tdata)  .AND. ;
  CODIGOF = "599" .AND. PesqPosicao(L2BIN( RECNO() ),;
  .oBro:Vetores[2,.oBro:atual])

  IF tsdoquant >= (tot_quant + QUANT)
  tot_quant += QUANT
  tot_valor += VALOR
  tbuff += L2BIN(RECNO())
  ELSE
  IF TVar = "*"
  Gera2_Complemento(L2BIN( RECNO() ),;
  tot_quant,tsdoquant,tprod_Safra_Cont)
  tbuff += L2BIN(RECNO())
  ENDIF
  tot_valor += VALOR
  tot_quant += QUANT
  EXIT
  ENDIF

  ENDIF
  SKIP
  ENDDO
  tsdoquant :=( tsdoquant - tot_quant)
  tsdovlr :=( tsdovlr - tot_valor)
  IF !EMPTY(tbuff) .AND. TVar = "*"
  FOR i = 1 TO LEN(tbuff)/4
  GOTO BIN2L(SUBS(tbuff,(i*4)-3,4))
  DO WHILE !RLOCK(); ENDDO
  FIELD->CONT := SUBS(tprod_safra_cont,4)
  UNLOCK
  NEXT
  ENDIF
  GOTO nreg

  SELE &tsele
  RETURN({tsdoquant,tsdovlr|)

}




// totais ano



// QrProdMensal.Close;

// calcula as Percentagens

{

  // No PegCOntrato
  tsdo := NotasdoContrato(PROD+SAFRA+CONT,FIRMA,QUANT,VALOR)

  tsdo := SituacaoProdOrdem(PROD+SAFRA+CONT,FIRMA,DATA,tsdo,.ofil:var[3,1])

  NotasEntrada(PROD+SAFRA+CONT,FIRMA,DATA,QUANT,VALOR,.ofil:var[3,1])

  // Notas Fiscais de Saida do Contrato
  FUNCTION NotasdoContrato(tprod_safra_cont,tcliente,tquant,tvalor)
  LOCAL tsele := SELECT(), tord, nreg
  // peg pelos Itens
  SELE (.Arquivos[_ITENSFIS]:Arq_SEle)
  IF !USED()
  .Arquivos[_ITENSFIS]:INicia_Arq()
  ENDIF
  nreg := RECNO()
  tord := INDEXORD()
  SET ORDER TO 3
  SET SOFTSEEK ON
  SEEK tprod_Safra_Cont
  DO WHILE !EOF() .AND. (tprod_Safra_Cont = PROD+CONT)
  IF SUBS(CODIGOF,1,1) = "5"
  IF tcliente <> FORN_CLI
  Disp_Msg("N.F.:"+DOC + "acerto de Informe do CLIENTE:"+FORN_CLI,20,20)
  //   DO WHILE !RLOCK(); ENDDO
  //  FIELD->FORN_CLI := tcliente
  //  UNLOCK
  ENDIF
  tquant -= QUANT
  tvalor -= VALOR
  .oBro:Vetores[2,.oBro:atual] += L2BIN( RECNO() )
  ENDIF
  SKIP
  ENDDO
  GOTO nreg
  SET SOFTSEEK OFF
  SET ORDER TO tord
  SELE &tsele
  RETURN({tquant,tvalor|)




  FUNCTION SituacaoProdOrdem(tprod_safra_cont,tcliente,tdata,tsdo,Tvar)
  LOCAL tsele := SELECT(), tord, nreg
  LOCAL tot_quant := 0, tot_valor := 0
  LOCAL adb, tcampo, tvet, j, tbuff := ""
  LOCAL tsdoquant := tsdo[1], tsdovlr := tsdo[2]
  IF !(tsdoQuant > 0)
  RETURN({tsdoQuant,tsdovlr|)
  ENDIF

  IF !(tsdoQuant > 0)
  RETURN({tsdoQuant,tsdovlr|)
  ENDIF

  SELE (.Arquivos[_ITENSFIS]:Arq_SEle)
  IF !USED()
  .Arquivos[_ITENSFIS]:INicia_Arq()
  ENDIF
  nreg := RECNO()
  tord := INDEXORD()
  SET ORDER TO 3
  // Verifique se Existe lancamento de cacau a ordem // Aqueles
  // que nao tem numero de contrato e que o cliente ‚ o mesmo, e
  // cuja data ‚ inferior ao Valor do Contrato
  // Geralmente esta situa‡ao s¢ ir  ocorrer quando for lancado um novo
  // contrato
  SET SOFTSEEK ON
  SEEK .oB:Vetores[1,.oB:atual]+SPACE(7)
  DO WHILE !EOF() .AND. (.oB:Vetores[1,.oB:atual]+SPACE(7) = PROD+CONT)
  IF (FORN_CLI == tcliente) .AND. (DATA <= tdata)  .AND. ;
  CODIGOF = "599" .AND. PesqPosicao(L2BIN( RECNO() ),;
  .oBro:Vetores[2,.oBro:atual]) // se o registro já estiver no buffer não traga
  IF tsdoquant > 0
  IF tsdoquant >= (tot_quant + QUANT)
  tot_quant += QUANT
  tot_valor += VALOR
  tbuff += L2BIN(RECNO())
  ELSE
  IF TVar = "*"
  Gera2_Complemento(L2BIN( RECNO() ),;
  tot_quant,tsdoquant,tprod_Safra_Cont)
  tbuff += L2BIN(RECNO())
  ENDIF
  tot_valor += VALOR
  tot_quant += QUANT
  EXIT
  ENDIF
  ENDIF
  ENDIF
  SKIP
  ENDDO
  tsdoquant :=( tsdoquant - tot_quant)
  tsdovlr :=( tsdovlr - tot_valor)
  IF !EMPTY(tbuff) .AND. TVar = "*"
  FOR i = 1 TO LEN(tbuff)/4
  GOTO BIN2L(SUBS(tbuff,(i*4)-3,4))
  DO WHILE !RLOCK(); ENDDO
  FIELD->CONT := SUBS(tprod_safra_cont,4)
  UNLOCK
  NEXT
  ENDIF
  GOTO nreg

  SELE &tsele
  RETURN({tsdoquant,tsdovlr|)










  FUNCTION NotasEntrada(tprod_safra_cont,tcliente,tdata,tquant, tvalor,Tvar)
  LOCAL tsele := SELECT(), tord,nreg, tot_Quant := 0, tot_VLR := 0
  LOCAL tult_NF := "", tsdovlr := tvalor
  LOCAL tprod, tbuff := "", tbuff2 := ""
  LOCAL tot_valor := 0
  IF !(tQuant > 0)
  RETURN(tquant)
  ENDIF

  SELE (.Arquivos[_ITENSFIS]:Arq_SEle)
  IF !USED()
  .Arquivos[_ITENSFIS]:INicia_Arq()
  ENDIF
  SET SOFTSEEK ON
  nreg := RECNO()
  tord := INDEXORD()
  SET ORDER TO 3

  SEEK tprod_Safra_Cont

  DO WHILE !EOF() .AND. (tprod_Safra_Cont = PROD+CONT)
  IF CODIGOF <> "122"
  SKIP
  LOOP
  ENDIF
  tot_quant += QUANT
  tot_Vlr   += VALOR
  .oBro:Vetores[3,.oBro:atual] += L2BIN( RECNO() )
  SKIP
  ENDDO

  IF tquant > tot_quant
  SEEK SUBS(tprod_Safra_Cont,1,3)+SPACE(7)
  DO WHILE !EOF() .AND. (SUBS(tprod_Safra_Cont,1,3) = PROD) .AND.;
  CONT = SPACE(7)
  IF CODIGOF <> "122"
  SKIP
  LOOP
  ENDIF
  IF tquant > 0
  IF tquant >= (tot_quant + QUANT)
  tot_quant += QUANT
  tot_valor += VALOR
  tbuff += L2BIN(RECNO())
  ELSE
  IF TVar = "*"
  tbuff += Gera2_Complemento(L2BIN( RECNO() ),;
  tot_quant,tquant,tprod_Safra_Cont)
  ENDIF
  tot_valor += VALOR
  tot_quant += QUANT
  EXIT
  ENDIF
  ENDIF
  SKIP
  ENDDO
  ENDIF
  tquant :=( tquant - tot_quant)
  tsdovlr :=( tsdovlr - tot_valor)
  IF !EMPTY(tbuff) .AND. TVar = "*"
  FOR i = 1 TO LEN(tbuff)/4
  GOTO BIN2L(SUBS(tbuff,(i*4)-3,4))
  DO WHILE !RLOCK(); ENDDO
  FIELD->CONT := SUBS(tprod_safra_cont,4)
  UNLOCK
  NEXT
  ENDIF
  SET SOFTSEEK OFF
  SET ORDER TO tord
  GOTO nreg
  SELE &tsele

  RETURN(tquant)



  STATIC FUNCTION Gera2_Complemento(tult,tot_quant,;
  tquant,tprod_Cont)
  LOCAL i,j, necessita := {0,0.00|, tvet, adb, tcampo
  LOCAL sobra := {0,0.00|
  LOCAL n_quant, n_valor, nreg := RECNO()
  LOCAL tbuffer := ""

  GOTO BIN2L(tult)

  necessita[1] := tquant - tot_quant // sdo necessario para comp. nota
  necessita[2] := ROUND( (VALOR/QUANT)* necessita[1],2)

  sobra[1] := QUANT - necessita[1]
  sobra[2] := VALOR - necessita[2]

  adb := ACLONE(DBSTRUCT())
  tvet := {|
  FOR j = 1 TO  LEN(adb)
  tcampo := adb[j,1]
  AADD(tvet,&tcampo)
  NEXT
  DO WHILE !RLOCK(); ENDDO
  FIELD->QUANT := necessita[1]
  FIELD->VALOR := necessita[2]
  //  FIELD->CONT  := SUBS(tprod_Cont,4)
  UNLOCK

  tbuffer := L2BIN( RECNO() )
  IF sobra[1] > 0
  APPEND BLANK
  DO WHILE !RLOCK(); ENDDO
  FOR j = 1 TO LEN(tvet)
  tcampo := adb[j,1]
  REPLACE &tcampo WITH tvet[j]
  NEXT
  FIELD->QUANT :=  sobra[1]
  FIELD->VALOR :=  sobra[2]
  FIELD->CONT  := SPACE(7)
  UNLOCK
  // tbuffer += L2BIN( RECNO() )
  ENDIF
  GOTO nreg
  RETURN(tbuffer)





}

{
  STATIC FUNCTION Peg_Contrato(oFil,N)
  LOCAL sim, i
  LOCAL    jan_espera := {20,50,22,71| , tl_espera
  LOCAL  ret, tord, filt_cond1, oLinha , tsele

  tl_espera := SAVESCREEN(jan_espera[1],jan_espera[2],jan_espera[3],jan_espera[4])
  @ jan_espera[1],jan_espera[2] CLEAR TO jan_espera[3],jan_espera[4]
  @ jan_espera[1],jan_espera[2] TO jan_espera[3],jan_espera[4] DOUBLE
  @ jan_espera[1]+1,jan_espera[2]+1 SAY "Pesquisando Arquivo"
  SELE (.Arquivos[_VENDAS]:Arq_Sele)

  .obro:buffer   := ""
  .obro:atual    := 0
  .oBro:Vetores  := { {|, {|, {|,{|,{| |
  IF !EMPTY(.obro:bro_tot)
  FOR j = 1 TO LEN(.obro:bro_tot)
  .obro:bro_tot[j] := 0
  NEXT
  IF LEN(.obro:bro_tot) != LEN(.oBro:tot_Pict)
  ASIZE(.oBro:tot_Pict,LEN(.obro:bro_tot) )
  ENDIF
  .obro:disp := .T.
  ENDIF
  // filt_cond1 := Condicao_Filtro({1|,oFil)
  .oFil:cond_lin := {|
  IF LEN(.oFil:linha) # 0   // verifica as condicoes de excessao
  FOR j = 1 TO LEN(.oFil:Anti_Var)
  AADD(.oFil:cond_lin,{|)
  .oFil:Var := ACLONE(.oFil:Anti_Var[j])
  FOR i = 1 TO LEN(.oFil:linha)    // verifica as condicoes de excessao
  olinha := .oFil:linha[i]     // de cada linha de variaveis do filtro
  IF EVAL(.olinha:exc_cond,oFil)
  AADD(.oFil:cond_lin[j],.olinha:inc_cond)
  ENDIF
  NEXT
  NEXT
  .oFil:Var := .oFil:Anti_Var[1]
  ENDIF

  // Poe em cond_lin o vetor que define as condicoes que estao em uso(sendo validas)
  // na selecao em curso
  GOTO TOP

  .ofil:fim_jet := {|ofil| !EOF() |

  SET ORDER TO 1
  DO WHILE EVAL(.oFil:fim_jet,oFil)
  IF inkey() == 27
  IF Confirmas(20,20,"Interrompe Pesquisa?")
  GOTO BOTTOM
  SKIP
  .oBro:Buffer := ""
  LOOP
  ENDIF
  ENDIF
  IF (PROD <> .oB:Vetores[1,.oB:Atual])
  SKIP
  LOOP
  ENDIF
  sim := .oFil:Testa()

  IF sim
  .oBro:Buffer += L2BIN( RECNO() )
  AADD(.Obro:Vetores[1],PROD+SAFRA+CONT)
  AADD(.oBro:Vetores[2],"")
  AADD(.oBro:Vetores[3],"")
  AADD(.oBro:Vetores[4],0)
  AADD(.oBro:Vetores[5],0)
  .oBro:atual := LEN(.oBro:Vetores[1])

  tsdo := NotasdoContrato(PROD+SAFRA+CONT,FIRMA,QUANT,VALOR)

  tsdo := SituacaoProdOrdem(PROD+SAFRA+CONT,FIRMA,DATA,tsdo,.ofil:var[3,1])


  NotasEntrada(PROD+SAFRA+CONT,FIRMA,DATA,QUANT,VALOR,.ofil:var[3,1])

  .oBro:vetores[4,.oBro:Atual] := tsdo[1]
  .oBro:vetores[5,.oBro:Atual] := tsdo[2]

  IF !EMPTY(.obro:bro_tot)
  FOR j = 1 TO LEN(.oBro:bro_tot)
  .oBro:bro_tot[j] += EVAL(.oBro:bro_bktot[j])
  NEXT
  ENDIF
  ENDIF
  SKIP
  ENDDO


  IF !EMPTY(.obro:buffer)
  .oBro:Atual := 1
  ELSE
  .obro:atual := 0 // posiciona no 1 registro
  ENDIF

  .oFil:brow[1] := oBro
  IF EMPTY(.oFil:nbrow)
  .oFil:nbrow := 1
  ENDIF
  .oFil:Reinicia  := .F.
  RESTSCREEN(jan_espera[1],jan_espera[2],jan_espera[3],jan_espera[4],tl_espera)
  RETURN(NIL)

}

end.
