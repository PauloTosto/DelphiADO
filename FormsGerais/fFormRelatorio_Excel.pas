unit fFormRelatorio_Excel;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, ntableado, funcoes_conversao,
  funcoes_excel, Eventos_SetGet_Text,
  Vcl.Buttons, Vcl.ExtCtrls, Vcl.ComCtrls, Vcl.OleServer, ExcelXP, Data.DB,
  Vcl.Grids, Vcl.DBGrids, funcoes_uti, Vcl.StdCtrls, AdoDb, funcoes_server,
  funcoes_estoque;

type
  TFrmRelatorioGenerico_Excel = class(TForm)
    pnBotoes: TPanel;
    PnDbGrid: TPanel;
    sbExcel: TSpeedButton;
    DBGrid1: TDBGrid;
    DataSource1: TDataSource;
    SaveDialog1: TSaveDialog;
    ExcelApplication1: TExcelApplication;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    ckFiltroSetor: TCheckBox;
    sbConsulta: TSpeedButton;
    procedure sbExcelClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure ckFiltroSetorClick(Sender: TObject);
    procedure sbConsultaClick(Sender: TObject);
    procedure dtData1Change(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
    oFiltro: TAdoFiltroEspecial;
    titulo: string;
    periodo: string;
    ListaTotal: TStrings;
    setor: string;
    dataref: TDAte;
    adoCustoMedio: TadoDAtaSet;
    function PonhaSdoInsumos(movimento: TadoDAtaSet): TadoDAtaSet;
    function MonteGrid(oFiltro: TAdoFiltroEspecial): Boolean;
  end;

var
  FrmRelatorioGenerico_Excel: TFrmRelatorioGenerico_Excel;

implementation

uses u_dmadofinan;

{$R *.dfm}

procedure TFrmRelatorioGenerico_Excel.ckFiltroSetorClick(Sender: TObject);
begin
  if (Sender as TCheckBox).Checked and (setor <> '') then
  begin
    oFiltro.oTable.Filter := '(SETOR = ' + QuotedStr(setor) + ')';
    oFiltro.oTable.Filtered := true;
  end
  else
  begin
    oFiltro.oTable.Filter := '';
    oFiltro.oTable.Filtered := false;
  end;
end;

procedure TFrmRelatorioGenerico_Excel.dtData1Change(Sender: TObject);
begin
  sbConsulta.Enabled := true;
end;

procedure TFrmRelatorioGenerico_Excel.FormCreate(Sender: TObject);
begin
  // ListaTotal := TStringList.Create;
  dtData1.Date := PrimeiroDiaMes(Date);
  dtData2.Date := UltimoDiaMes(Date);
  periodo := DataExtendida(dtData1.Date) + '  a  ' +
    DataExtendida(dtData2.Date);

end;

function TFrmRelatorioGenerico_Excel.MonteGrid
  (oFiltro: TAdoFiltroEspecial): Boolean;
var
  campo: TField;
begin
  with oFiltro do
  begin
    with oTable.FieldByName('QUANT') as TBCDField do
      DisplayFormat := '####,##0.0000';

    with oTable.FieldByName('SDOQUANT') as TBCDField do
      DisplayFormat := '####,##0.0000';

    with oTable.FieldByName('QUANTENT') as TBCDField do
      DisplayFormat := '####,##0.0000';

    with oTable.FieldByName('QUANTSAI') as TBCDField do
      DisplayFormat := '####,##0.0000';
    with oTable.FieldByName('VALSAI') as TBCDField do
      DisplayFormat := '##,###,##0.00';

    campo := oTable.FindField('CODSER');
    if campo <> nil then
    begin

      campo.onGetText := TGetSet.COD_SERVICOGetText;
    end;

    campo := oTable.FindField('NUM_MOD');
    if campo <> nil then
    begin

      campo.onGetText := TGetSet.NUM_MODGetText;
    end;

    Campos.Add('DATA');
    Campos.Cabecalho[Campos.Count - 1] := 'Data';
    Campos.Tamanho[Campos.Count - 1] := 10;

    Campos.Add('DEPOSITO');
    Campos.Cabecalho[Campos.Count - 1] := 'Dep';
    Campos.Tamanho[Campos.Count - 1] := 4;

    Campos.Add('SETOR');
    Campos.Cabecalho[Campos.Count - 1] := 'Setor';
    Campos.Tamanho[Campos.Count - 1] := 5;

    Campos.Add('GLEBA');
    Campos.Cabecalho[Campos.Count - 1] := 'Gleba';
    Campos.Tamanho[Campos.Count - 1] := 5;

    Campos.Add('QUADRA');
    Campos.Cabecalho[Campos.Count - 1] := 'Quadra';
    Campos.Tamanho[Campos.Count - 1] := 5;

    Campos.Add('DESC_MAT');
    Campos.Cabecalho[Campos.Count - 1] := 'Materiais';
    Campos.Tamanho[Campos.Count - 1] := 25;

    Campos.Add('CODSER');
    Campos.Cabecalho[Campos.Count - 1] := 'Serv.Atividade';
    Campos.Tamanho[Campos.Count - 1] := 25;

    Campos.Add('NUM_MOD');
    Campos.Cabecalho[Campos.Count - 1] := 'Modelo';
    Campos.Tamanho[Campos.Count - 1] := 15;

    Campos.Add('UNID_MAT');
    Campos.Cabecalho[Campos.Count - 1] := 'Unid';
    Campos.Tamanho[Campos.Count - 1] := 6;

    Campos.AddValores('QUANTENT', 'Entradas', 10, false, 0);

    Campos.AddValores('QUANTSAI', 'Saidas', 10, false, 0);

    Campos.AddValores('SDOQUANT', 'SdoQuant', 10, false, 0);

    Campos.AddValores('VALSAI', 'Custo(R$)', 10, false, 0);

    Campos.Add('OBS');
    Campos.Cabecalho[Campos.Count - 1] := 'OBS';
    Campos.Tamanho[Campos.Count - 1] := 8;

  end;

end;

procedure TFrmRelatorioGenerico_Excel.sbConsultaClick(Sender: TObject);

var
  adodetalheVirtual: TadoDAtaSet;
  str: string;
  i: integer;
  velhoCursor: TCursor;
  fieldNotify1, fieldNotify2: TFieldGetTextEvent;
begin
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  oFiltro.oTable.DisableControls;
  str := 'SELECT  *,' + QuotedStr('            ') +
    ' as UNID_COD , 1 as FALSOINC ' + ' FROM            movest ' + ' WHERE     '
    + ' (data BETWEEN ctod(''' + FormatDateTime('mm/dd/yyyy', dtData1.Date) +
    ''') and ctod(''' + FormatDateTime('mm/dd/yyyy', dtData2.Date) + ''') ) ' +
    ' and (movest.tipo = ''S'') ' + ' and (movest.tipo2 <> ''T'') ' +
    ' and setor = ' + QuotedStr(setor) + ' order by num_mod,codser';

  adodetalheVirtual := TadoDAtaSet.Create(self);

  adodetalheVirtual := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    adodetalheVirtual);

  with oFiltro.oTable do
  begin
    fieldNotify1 := FindField('CODSER').onGetText;
    fieldNotify2 := FindField('NUM_MOD').onGetText;
  end;
  oFiltro.oTable.Filter := '';
  oFiltro.oTable.Filtered := false;
  while oFiltro.oTable.RecordCount > 0 do
    oFiltro.oTable.Delete;

  while not adodetalheVirtual.eof do
  begin
    oFiltro.oTable.Append;
    for i := 0 to adodetalheVirtual.FieldDefs.Count - 1 do
    begin
      if oFiltro.oTable.FindField(adodetalheVirtual.FieldDefs[i].Name) <> nil
      then
        oFiltro.oTable.FieldByName(adodetalheVirtual.FieldDefs[i].Name).Value :=
          adodetalheVirtual.FieldByName(adodetalheVirtual.FieldDefs[i]
          .Name).Value;
    end;
    oFiltro.oTable.POst;
    adodetalheVirtual.Next;
  end;

  oFiltro.oTable := PonhaSdoInsumos(oFiltro.oTable);
  oFiltro.oTable.Filtered := false;
  // oFiltro.oTable.Sort := 'DATA';
  with oFiltro.oTable do
  begin
    FindField('CODSER').onGetText := fieldNotify1;
    FindField('NUM_MOD').onGetText := fieldNotify2;
    with FieldByName('QUANT') as TBCDField do
      DisplayFormat := '####,##0.0000';

    with FieldByName('SDOQUANT') as TBCDField do
      DisplayFormat := '####,##0.0000';

  end;

  DataSource1.DataSet := oFiltro.oTable;
  if ckFiltroSetor.Checked and (setor <> '') then
  begin
    oFiltro.oTable.Filter := '(SETOR = ' + QuotedStr(setor) + ')';
    oFiltro.oTable.Filtered := true;
  end
  else
  begin
    oFiltro.oTable.Filter := '';
    oFiltro.oTable.Filtered := false;
  end;

  oFiltro.oTable.First;

  oFiltro.oTable.EnableControls;
  adodetalheVirtual.Destroy;
  Screen.Cursor := velhoCursor;
end;

procedure TFrmRelatorioGenerico_Excel.sbExcelClick(Sender: TObject);

var
  ListaTotal: TStrings;
  ogenerico: TExcel_Generico;
  velhoCursor: TCursor;
begin
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  //
  if oFiltro.oTable.RecordCount < 1 then
    exit;
  ogenerico := TExcel_Generico.Create;
  FecheExcel;
  periodo := DataExtendida(dtData1.Date) + '  a  ' +
    DataExtendida(dtData2.Date);

  ogenerico.SuperGenericoExportaExcel(titulo, periodo, oFiltro.oTable,
    oFiltro.DbGrid, SaveDialog1, ExcelApplication1, nil);
  Screen.Cursor := velhoCursor;
end;

{


}

function TFrmRelatorioGenerico_Excel.PonhaSdoInsumos(movimento: TadoDAtaSet)
  : TadoDAtaSet;
var
  QrSaldo, qrEntradas, qrSaidasForaSetor, QrSaidasPorTRansf: TadoDAtaSet;
  str, tcod: string;
  tdeposito: string;
  inicio, fim: TdateTime;
  saldo: double;
  i: integer;
begin
  result := TadoDAtaSet.Create(self);
  result.Clone(movimento);
  result.RecordSet := nil;
  result.CreateDataSet;

  if movimento.RecordCount = 0 then
    exit;
  QrSaldo := TadoDAtaSet.Create(nil);
  qrEntradas := TadoDAtaSet.Create(nil);
  qrSaidasForaSetor := TadoDAtaSet.Create(nil);
  QrSaidasPorTRansf := TadoDAtaSet.Create(nil);
  try
    movimento.Sort := 'DATA';
    movimento.First;
    inicio := movimento.FieldByName('DATA').AsDateTime;
    movimento.Last;
    fim := movimento.FieldByName('DATA').AsDateTime;
    // saldo antes do inicio do mavimento
    str := 'SELECT movest.deposito, movest.cod ,alltrim(cadest.DESCRI) as descricao, cadest.unid,'
      + ' SUM(iif((tipo=''E''),movest.quant,movest.quant*-1)) AS totquant ' +
      ' FROM movest,cadest  where (movest.cod = cadest.cod) and ' +
      ' movest.DATA >= CTOD(' + QuotedStr(FormatDateTime('mm/dd/yyyy', dataref))
      + ') ' + ' AND movest.DATA < CTOD(' +
      QuotedStr(FormatDateTime('mm/dd/yyyy', inicio)) + ') ' +
      '  GROUP BY deposito, movest.cod,cadest.DESCRI,cadest.unid  ORDER BY deposito, movest.cod ';

    QrSaldo := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrSaldo);

    str := 'SELECT SETOR,TIPO2,DATA, movest.deposito, movest.cod ,' +
      ' movest.quant,movest.valor ' + ' FROM movest  where  ' + ' movest.DATA >= CTOD(' +
      QuotedStr(FormatDateTime('mm/dd/yyyy', inicio)) + ') ' +
      ' AND movest.DATA <= CTOD(' + QuotedStr(FormatDateTime('mm/dd/yyyy', fim))
      + ') ' + ' and (TIPO = ''E'') ' + ' ORDER BY DATA';

    qrEntradas := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', qrEntradas);

    str := 'SELECT SETOR,GLEBA,QUADRA,NUM_MOD,CODSER,DATA, movest.deposito, movest.cod ,'
      + ' movest.quant,movest.valor ' + ' FROM movest  where  ' + ' movest.DATA >= CTOD(' +
      QuotedStr(FormatDateTime('mm/dd/yyyy', inicio)) + ') ' +
      ' AND movest.DATA <= CTOD(' + QuotedStr(FormatDateTime('mm/dd/yyyy', fim))
      + ') ' + ' and (TIPO = ''S'') AND (SETOR <> ' + QuotedStr(setor) + ')' +
      ' ORDER BY DATA';

    qrSaidasForaSetor := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      qrSaidasForaSetor);

    str := 'SELECT SETOR,GLEBA,QUADRA,NUM_MOD,CODSER,DATA, movest.deposito, movest.cod ,'
      + ' movest.quant,movest.valor ' + ' FROM movest  where  ' + ' movest.DATA >= CTOD(' +
      QuotedStr(FormatDateTime('mm/dd/yyyy', inicio)) + ') ' +
      ' AND movest.DATA <= CTOD(' + QuotedStr(FormatDateTime('mm/dd/yyyy', fim))
      + ') ' + ' and (TIPO = ''S'') AND (SETOR = ' + QuotedStr(setor) + ')' +
      ' and (TIPO2 = ''T'') ' + ' ORDER BY DATA';

    QrSaidasPorTRansf := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      QrSaidasPorTRansf);

    movimento.Filtered := false;
    movimento.Sort := 'DEPOSITO,COD,DATA';
    movimento.First;
    while not movimento.eof do
    begin
      tcod := movimento.FieldByName('COD').AsString;
      if (tcod = ' 280') then
        tdeposito := '';
      tdeposito := movimento.FieldByName('DEPOSITO').AsString;
      saldo := 0;
      QrSaldo.Filter := '(COD = ' + QuotedStr(tcod) + ') and ' + '(DEPOSITO = '
        + QuotedStr(tdeposito) + ')';
      QrSaldo.Filtered := true;
      if QrSaldo.RecordCount > 0 then
        saldo := QrSaldo.FieldByName('TOTQUANT').AsFloat;

      qrEntradas.Filter := '(COD = ' + QuotedStr(tcod) + ') and ' +
        '(DEPOSITO = ' + QuotedStr(tdeposito) + ')';
      qrEntradas.Filtered := true;
      qrEntradas.Sort := 'DATA';

      qrSaidasForaSetor.Filter := '(COD = ' + QuotedStr(tcod) + ') and ' +
        '(DEPOSITO = ' + QuotedStr(tdeposito) + ')';
      qrSaidasForaSetor.Filtered := true;
      qrSaidasForaSetor.Sort := 'DATA';

      QrSaidasPorTRansf.Filter := '(COD = ' + QuotedStr(tcod) + ') and ' +
        '(DEPOSITO = ' + QuotedStr(tdeposito) + ')';
      QrSaidasPorTRansf.Filtered := true;
      QrSaidasPorTRansf.Sort := 'DATA';

      while (not movimento.eof) and
        (tcod + tdeposito = movimento.FieldByName('COD').AsString +
        movimento.FieldByName('DEPOSITO').AsString) do
      begin
        if (qrEntradas.RecordCount > 0) then
          if (not qrEntradas.eof) then
            if (qrEntradas.FieldByName('DATA').AsDateTime <=
              movimento.FieldByName('DATA').AsDateTime) then
            begin
              saldo := saldo + qrEntradas.FieldByName('QUANT').AsFloat;
              result.Insert;
              result.FieldByName('DATA').AsDateTime :=
                qrEntradas.FieldByName('DATA').AsDateTime;
              result.FieldByName('DEPOSITO').AsString := tdeposito;
              result.FieldByName('COD').AsString := tcod;
              result.FieldByName('QUANT').AsFloat :=
                qrEntradas.FieldByName('QUANT').AsFloat;
              result.FieldByName('QUANTENT').AsFloat :=
                qrEntradas.FieldByName('QUANT').AsFloat;

              result.FieldByName('SETOR').AsString :=
                qrEntradas.FieldByName('SETOR').AsString;
              result.FieldByName('FALSOINC').AsInteger := 3;
              result.FieldByName('SDOQUANT').AsFloat := saldo;
              result.FieldByName('DESC_MAT').AsString :=
                trim(QrSaldo.FieldByName('DESCRICAO').AsString);
              // +'(TRANSF)'

              result.FieldByName('UNID_MAT').AsString :=
                QrSaldo.FieldByName('UNID').AsString;
              if qrEntradas.FieldByName('TIPO2').AsString = 'T' then
                result.FieldByName('OBS').AsString := '(E)TRANSF'
              else
                result.FieldByName('OBS').AsString := 'COMPRA';

              result.POst;
              qrEntradas.Next;
              continue;
            end;

        if (qrSaidasForaSetor.RecordCount > 0) then
          if (not qrSaidasForaSetor.eof) then
            if (qrSaidasForaSetor.FieldByName('DATA').AsDateTime <=
              movimento.FieldByName('DATA').AsDateTime) then
            begin
              saldo := saldo - qrSaidasForaSetor.FieldByName('QUANT').AsFloat;
              result.Insert;
              result.FieldByName('DATA').AsDateTime :=
                qrSaidasForaSetor.FieldByName('DATA').AsDateTime;
              result.FieldByName('DEPOSITO').AsString := tdeposito;
              result.FieldByName('COD').AsString := tcod;
              result.FieldByName('QUANT').AsFloat :=
                qrSaidasForaSetor.FieldByName('QUANT').AsFloat;
              result.FieldByName('QUANTSAI').AsFloat :=
                qrSaidasForaSetor.FieldByName('QUANT').AsFloat;
              if qrSaidasForaSetor.FieldByName('VALOR').AsFloat > 0 then
                result.FieldByName('VALSAI').AsFloat :=
                  qrSaidasForaSetor.FieldByName('VALOR').AsFloat
              else
                result.FieldByName('VALSAI').AsFloat :=
                  ptRound(result.FieldByName('QUANTSAI').AsFloat *
                  pegCustoMedio(adoCustoMedio, result.FieldByName('COD')
                  .AsString, result.FieldByName('DATA').AsDateTime), 2);

              result.FieldByName('SETOR').AsString :=
                qrSaidasForaSetor.FieldByName('SETOR').AsString;
              result.FieldByName('GLEBA').AsString :=
                qrSaidasForaSetor.FieldByName('GLEBA').AsString;
              result.FieldByName('QUADRA').AsString :=
                qrSaidasForaSetor.FieldByName('QUADRA').AsString;
              result.FieldByName('NUM_MOD').AsString :=
                qrSaidasForaSetor.FieldByName('NUM_MOD').AsString;
              result.FieldByName('CODSER').AsString :=
                qrSaidasForaSetor.FieldByName('CODSER').AsString;
              result.FieldByName('FALSOINC').AsInteger := 2;
              result.FieldByName('SDOQUANT').AsFloat := saldo;
              result.FieldByName('DESC_MAT').AsString :=
                QrSaldo.FieldByName('DESCRICAO').AsString;
              result.FieldByName('UNID_MAT').AsString :=
                QrSaldo.FieldByName('UNID').AsString;
              result.POst;
              qrSaidasForaSetor.Next;
              continue;
            end;

        if (QrSaidasPorTRansf.RecordCount > 0) then
          if (not QrSaidasPorTRansf.eof) then
            if (QrSaidasPorTRansf.FieldByName('DATA').AsDateTime <=
              movimento.FieldByName('DATA').AsDateTime) then
            begin
              saldo := saldo - QrSaidasPorTRansf.FieldByName('QUANT').AsFloat;
              result.Insert;
              result.FieldByName('DATA').AsDateTime :=
                QrSaidasPorTRansf.FieldByName('DATA').AsDateTime;
              result.FieldByName('DEPOSITO').AsString := tdeposito;
              result.FieldByName('COD').AsString := tcod;
              result.FieldByName('QUANT').AsFloat :=
                QrSaidasPorTRansf.FieldByName('QUANT').AsFloat;
              result.FieldByName('QUANTSAI').AsFloat :=
                QrSaidasPorTRansf.FieldByName('QUANT').AsFloat;

              result.FieldByName('SETOR').AsString :=
                QrSaidasPorTRansf.FieldByName('SETOR').AsString;
              result.FieldByName('FALSOINC').AsInteger := 5;
              result.FieldByName('SDOQUANT').AsFloat := saldo;
              result.FieldByName('DESC_MAT').AsString :=
                QrSaldo.FieldByName('DESCRICAO').AsString;
              result.FieldByName('UNID_MAT').AsString :=
                QrSaldo.FieldByName('UNID').AsString;
              result.FieldByName('OBS').AsString := '(S)TRANSF';
              result.POst;
              QrSaidasPorTRansf.Next;
              continue;
            end;

        saldo := saldo - movimento.FieldByName('QUANT').AsFloat;

        result.Insert;
        for i := 0 to movimento.FieldDefs.Count - 1 do
        begin
          if result.FindField(movimento.FieldDefs[i].Name) <> nil then
            result.FieldByName(movimento.FieldDefs[i].Name).Value :=
              movimento.FieldByName(movimento.FieldDefs[i].Name).Value;
        end;
        result.FieldByName('QUANTSAI').AsFloat :=
          movimento.FieldByName('QUANT').AsFloat;
        if movimento.FieldByName('VALOR').AsFloat > 0 then
          result.FieldByName('VALSAI').AsFloat :=
            movimento.FieldByName('VALOR').AsFloat
        else
          result.FieldByName('VALSAI').AsFloat :=
            ptRound(movimento.FieldByName('QUANT').AsFloat *
            pegCustoMedio(adoCustoMedio, movimento.FieldByName('COD').AsString,
            movimento.FieldByName('DATA').AsDateTime), 2);

        result.FieldByName('SDOQUANT').AsFloat := saldo;
        result.FieldByName('DESC_MAT').AsString :=
          QrSaldo.FieldByName('DESCRICAO').AsString;
        result.FieldByName('UNID_MAT').AsString :=
          QrSaldo.FieldByName('UNID').AsString;

        result.POst;

        // movimento.Edit;
        // movimento.POst;
        movimento.Next;
      end;
    end;

  finally
    QrSaldo.Destroy;
    qrEntradas.Destroy;
    qrSaidasForaSetor.Destroy;
  end;
end;

end.
