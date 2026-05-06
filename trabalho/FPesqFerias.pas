unit FPesqFerias;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, Db, ExtCtrls,
  //DBfuncoes,
  StdCtrls, Buttons,
  OleServer, ExcelXP, variants, // DbTables,Funcoes,,funcoespesq,Funcoes_trab
  ADODB, funcoes_server, DBXJSON, funcoes_uti, funcoes_conversao,
  funcoes_trab_cliente, System.DateUtils, funcoes_check;
// , funcoes_NovoSelecao;

type
  TfrmFeriasVenc = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    sgFerias: TStringGrid;
    btnOk: TBitBtn;
    btnCancel: TBitBtn;
    Panel3: TPanel;
    EdSetores: TEdit;
    Label1: TLabel;
    SpeedButton1: TSpeedButton;
    SpeedButton2: TSpeedButton;
    ExcelApplication1: TExcelApplication;
    OpenDialog1: TOpenDialog;
    procedure FormActivate(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure SpeedButton2Click(Sender: TObject);
//    procedure btnOkClick(Sender: TObject);

    private
      { Private declarations }
      oListString: TstringList;
    public
      { Public declarations }
      DataMes: TDateTime;
      oAtualFolha: TAtualizaFolha_Cliente;
      adoFeriasAquisicao: TAdoDataSet;
      PrimeiraVez: BooLean;
  end;

  { NovoObj = class(TObject)
    cod: string;
    salbase: double;
    admi: TDateTime;
    salmedia: double;
    aquis_fim: TDateTime;
    nomecad, setor, centro: string;
    FALTAS: INTEGER;
    limitedegozo: TDateTime;

    end; }

var
  frmFeriasVenc: TfrmFeriasVenc;

implementation

Uses u_dmadofinan; // dmTRabalho;
{$R *.DFM}


procedure TfrmFeriasVenc.FormActivate(Sender: TObject);

var
  tgleba: string;
  // bMark: TBookMark;
  obMark: TobjBookMark;
  velhoIndex: string;
  Data1, tnovadata: TDateTime;
  ano, mes, dia: word;
  linhas, i: INTEGER;
  // tguarde : TStrings;
  // tguarde: NovoObj;
  AdoCltCad: TAdoDataSet;
  str, datastring: string;

begin
  if PrimeiraVez then
    begin

      AdoCltCad := TAdoDataSet.Create(Self);
      oListString.Clear;
      DecodeDate(DataMes, ano, mes, dia);
      dia := 1;
      Data1 := EncodeDate(ano, mes, dia);

      datastring := '  (alltrim(dtos(admi)) <> '''') AND  ' +
        ' ( ADMI < CTOD(''' + FormatDateTime('mm/dd/yyyy', DataMes) + ''') ) ' +
        ' AND (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
        + '  (substr(dtos(cltcad.demi), 1, 8) >= ''' +
        FormatDateTime('yyyymmdd', DataMes) + ''')) ';

      AdoCltCad := DevolveQuery('SELECT * FROM CLTCAD WHERE ' + datastring +
        ' ORDER BY NOMECAD', dmadofinan.PATH_TRABALHO, '', AdoCltCad);

      with AdoCltCad do
        begin
          while (not eof) do
            begin
              // Pesquisar os afastados
              // P1/O1  = ultimo dia trabalhado  ( + 1 + 15) a partir do 16 comeca contar o periododeafast
              // z1 = ultimo dia afastamento ... // com seis meses (no dia da data de anive´rsário (já perdeu a antiga data de aquisiçao))
              //
              // adquire nova data de aquis um dia após a volta..data de retorno ao trabalho
              // U3 Continua como se fosse P1
              tnovadata := oAtualFolha.NovaDataAquis
                (FieldbyName('CODCAD').AsString,
                FieldbyName('ADMI').asDateTime,DataMes);
              ///

              if not(tnovadata > DataMes) then
                begin
                  adoFeriasAquisicao.Insert;
                  adoFeriasAquisicao.FieldbyName('nomecad').AsString :=
                    FieldbyName('NOMECAD').AsString;
                  adoFeriasAquisicao.FieldbyName('cod').AsString :=
                    FieldbyName('CODCAD').AsString;
                  adoFeriasAquisicao.FieldbyName('salbase').Value :=
                    FieldbyName('SALBASE').Value;
                  adoFeriasAquisicao.FieldbyName('admi').Value :=
                    FieldbyName('ADMI').Value;
                  adoFeriasAquisicao.FieldbyName('centro').AsString :=
                    FieldbyName('GLECAD').AsString;
                  adoFeriasAquisicao.FieldbyName('setor').AsString :=
                    SetorAtual(adoFeriasAquisicao.FieldbyName('centro')
                    .AsString);
                  adoFeriasAquisicao.FieldbyName('CARTTRAB').AsString :=
                    FieldbyName('CARTTRAB').AsString;
                  adoFeriasAquisicao.FieldbyName('SERIE').AsString :=
                    FieldbyName('SERIE').AsString;
                  adoFeriasAquisicao.FieldbyName('NUMERO').AsString :=
                    FieldbyName('NUMERO').AsString;

                  adoFeriasAquisicao.FieldbyName('aquis_fim').Value :=
                    tnovadata;
                  adoFeriasAquisicao.FieldbyName('FALTAS').AsInteger := 0;
                  adoFeriasAquisicao.FieldbyName('FALTAS').AsInteger :=
                    oAtualFolha.FaltasInJustificadas(UmAnoaMenos(tnovadata) + 1,
                    tnovadata, adoFeriasAquisicao.FieldbyName('cod').AsString);
                  adoFeriasAquisicao.FieldbyName('limitedegozo').asDateTime :=
                    UmAnoamais(tnovadata + 1);
                  adoFeriasAquisicao.FieldbyName('limitedegozo').asDateTime :=
                    (adoFeriasAquisicao.FieldbyName('limitedegozo')
                    .asDateTime - 30);
                  adoFeriasAquisicao.Post;

                end;
              next;
            end;

        end;
      PrimeiraVez := false;
    end;
  // oListString.sorted := true;
  adoFeriasAquisicao.Sort := 'AQUIS_FIM';
  for i := 1 to sgFerias.RowCount - 1 do
    sgFerias.Rows[i].Clear;

  for i := 1 to sgFerias.ColCount - 1 do
    sgFerias.Cols[i].Clear;
  sgFerias.RowCount := 3;
  sgFerias.Cells[1, 0] := 'Nome';
  sgFerias.Cells[2, 0] := 'Aquisição';
  sgFerias.Cells[3, 0] := 'Centro';
  sgFerias.Cells[4, 0] := 'Limite Gozo';
  sgFerias.Cells[5, 0] := 'Faltas';

  linhas := 1;

  adoFeriasAquisicao.First;
  with adoFeriasAquisicao do
    while not eof do
      begin
        if (trim(EdSetores.Text) <> '') and
          (not CondicaoValida(trimright(EdSetores.Text),
          FieldbyName('Setor').AsString)) then
          continue;
        obMark := TobjBookMark.Create;
        obMark.bmark := adoFeriasAquisicao.GetBookmark;
        sgFerias.Objects[1, linhas] := obMark;
        sgFerias.Cells[1, linhas] := FieldbyName('NomeCad').AsString;
        // FieldByName('NOMECAD').AsString;
        sgFerias.Cells[2, linhas] := FormatDateTime('DD/MM/YYYY',
          FieldbyName('Aquis_Fim').asDateTime);
        sgFerias.Cells[3, linhas] := FieldbyName('SETOR').AsString;
        sgFerias.Cells[4, linhas] := FormatDateTime('mmmm/YYYY',
          FieldbyName('limitedegozo').asDateTime);
        sgFerias.Cells[5, linhas] := inttostr(FieldbyName('FALTAS').AsInteger);
        INC(linhas, 1);
        if linhas > sgFerias.RowCount then
          sgFerias.RowCount := sgFerias.RowCount + 1;
        next;
      end;

  { for i := 0 to oListString.Count - 1 do
    begin
    if (trim(EdSetores.Text) <> '') and
    (not CondicaoValida(trimright(EdSetores.Text),
    NovoObj(oListString.Objects[i]).setor)) then
    continue;

    sgFerias.Objects[1, linhas] := NovoObj(oListString.Objects[i]);
    sgFerias.Cells[1, linhas] := NovoObj(oListString.Objects[i]).nomecad;
    // FieldByName('NOMECAD').AsString;
    sgFerias.Cells[2, linhas] := FormatDateTime('DD/MM/YYYY',
    NovoObj(oListString.Objects[i]).aquis_fim);
    sgFerias.Cells[3, linhas] := NovoObj(oListString.Objects[i]).centro;
    sgFerias.Cells[4, linhas] := FormatDateTime('mmmm/YYYY',
    NovoObj(oListString.Objects[i]).limitedegozo);
    sgFerias.Cells[5, linhas] :=
    inttostr(NovoObj(oListString.Objects[i]).FALTAS);
    INC(linhas, 1);
    if linhas > sgFerias.RowCount then
    sgFerias.RowCount := sgFerias.RowCount + 1;
    end; }
end;

procedure TfrmFeriasVenc.FormCreate(Sender: TObject);
begin
  PrimeiraVez := true;
  adoFeriasAquisicao := TAdoDataSet.Create(Self);
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftString;
      Size := 4;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'NOMECAD';
      DataType := ftString;
      Size := 40;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'SALBASE';
      DataType := ftBCD;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'ADMI';
      DataType := ftDate;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'CENTRO';
      DataType := ftString;
      Size := 4;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftString;
      Size := 2;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'AQUIS_FIM';
      DataType := ftDate;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'FALTAS';
      DataType := ftInteger;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'LIMITEDEGOZO';
      DataType := ftDate;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'CARTTRAB';
      DataType := ftString;
      Size := 11;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'SERIE';
      DataType := ftString;
      Size := 8;
    end;

  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'NUMERO';
      DataType := ftBCD;
    end;

  adoFeriasAquisicao.CreateDataSet;

  oListString := TstringList.Create;
  with sgFerias do
    begin
      FixedCols := 1;
      FixedRows := 1;
      ColWidths[0] := 5;
      ColWidths[1] := 40 * 6;
      ColWidths[2] := 12 * 6;
      ColWidths[3] := 12 * 6;
      ColWidths[4] := 20 * 6;
      ColWidths[5] := 12 * 6;
      RowCount := 3;
      options := options + [goDrawFocusSelected];
      options := options - [goRangeSelect];
      Align := alClient;
    end;

end;

procedure TfrmFeriasVenc.FormDestroy(Sender: TObject);
begin
  oListString.Free;
end;

procedure TfrmFeriasVenc.SpeedButton1Click(Sender: TObject);
var
  linhas, i: INTEGER;
  obMark: TobjBookMark; // funcoes_trab_servidor

begin
  linhas := 1;

  for i := 1 to sgFerias.RowCount - 1 do
    sgFerias.Rows[i].Clear;

  for i := 1 to sgFerias.ColCount - 1 do
    sgFerias.Cols[i].Clear;
  sgFerias.RowCount := 3;
  sgFerias.Cells[1, 0] := 'Nome';
  sgFerias.Cells[2, 0] := 'Aquisição';
  sgFerias.Cells[3, 0] := 'Centro';
  sgFerias.Cells[4, 0] := 'Limite Gozo';
  sgFerias.Cells[5, 0] := 'Faltas';
  // sgFerias.Objects.Clear;
  linhas := 1;
  adoFeriasAquisicao.First;
  with adoFeriasAquisicao do
    while not eof do
      begin
        if (trim(EdSetores.Text) <> '') and
          (not CondicaoValida(trimright(EdSetores.Text),
          FieldbyName('Setor').AsString)) then
          begin
            next;
            continue;
          end;
        obMark := TobjBookMark.Create;
        obMark.bmark := adoFeriasAquisicao.GetBookmark;
        sgFerias.Objects[1, linhas] := obMark;
        sgFerias.Cells[1, linhas] := FieldbyName('NomeCad').AsString;
        // FieldByName('NOMECAD').AsString;
        sgFerias.Cells[2, linhas] := FormatDateTime('DD/MM/YYYY',
          FieldbyName('Aquis_Fim').asDateTime);
        sgFerias.Cells[3, linhas] := FieldbyName('SETOR').AsString;
        sgFerias.Cells[4, linhas] := FormatDateTime('mmmm/YYYY',
          FieldbyName('limitedegozo').asDateTime);
        sgFerias.Cells[5, linhas] := inttostr(FieldbyName('FALTAS').AsInteger);
        INC(linhas, 1);
        if linhas > sgFerias.RowCount then
          sgFerias.RowCount := sgFerias.RowCount + 1;
        next;
      end;

end;


procedure TfrmFeriasVenc.SpeedButton2Click(Sender: TObject);
const
  Letras: array [1 .. 15] of char = ('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H',
    'I', 'J', 'L', 'M', 'N', 'O', 'P');
var
  NumLinha, NumCol, ContLinha, i: INTEGER;
  LinhaStr, titulorel, teste: String;
  LCID: INTEGER;
  oformat: TFormatSettings;
  velhoCursor: TCursor;
begin
  GetLocaleFormatSettings(LCID, oformat);
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  with OpenDialog1 do
    begin
      FileName := '';
      Filter := 'Documentos do Excel|*.XLS;Todos Arquivos|*.*';
      DefaultExt := 'XLS';
      title := 'Exportação para o Excel';
      if Execute then
        begin
          LCID := GetUserDefaultLCID;
          with ExcelApplication1 do
            begin
              connect;
              try
                titulorel := 'Ferias_Adquiridas';
                visible[LCID] := true;
                Workbooks.Add(EmptyParam, LCID);

                // with ActiveWorkBook.Sheets[1] as _workSheet do
                // begin

                with ActiveWorkBook do
                  begin
                    NumLinha := 1;
                    LinhaStr := inttostr(NumLinha);
                    NumCol := 1;
                    Range[Letras[NumCol] + LinhaStr, Letras[NumCol] + LinhaStr]
                      .ColumnWidth := 39;
                    INC(NumCol);
                    Range[Letras[NumCol] + LinhaStr,
                      Letras[NumCol + 1] + LinhaStr].ColumnWidth := 11;
                    Range[Letras[NumCol] + LinhaStr, Letras[NumCol] + LinhaStr]
                      .EntireColumn.NumberFormat := '@';

                    NumCol := 4;
                    Range[Letras[NumCol] + LinhaStr,
                      Letras[NumCol + 1] + LinhaStr].ColumnWidth := 25;
                    Range[Letras[NumCol] + LinhaStr, Letras[NumCol] + LinhaStr]
                      .EntireColumn.NumberFormat := '@';

                    NumCol := 5;
                    Range[Letras[NumCol] + LinhaStr,
                      Letras[NumCol + 1] + LinhaStr].ColumnWidth := 11;
                    Range[Letras[NumCol] + LinhaStr, Letras[NumCol] + LinhaStr]
                      .EntireColumn.NumberFormat := '0';



                    // Titulo da Empresa

                    LinhaStr := inttostr(NumLinha);
                    NumCol := 1;
                    Range[Letras[NumCol] + LinhaStr, Letras[NumCol] + LinhaStr]
                      .value2 := dmadofinan.UD_NOMEFIRMA;//'M.Libanio Agricola S.A.';
                    with Range[Letras[NumCol] + LinhaStr,
                      Letras[NumCol] + LinhaStr].Font do
                      begin
                        Name := 'Arial';
                        Bold := true;
                        Size := 12;
                      end;

                    // Titulo do Relatorio e Periodo
                    INC(NumLinha);
                    LinhaStr := inttostr(NumLinha);
                    Range[Letras[NumCol] + LinhaStr, Letras[NumCol] + LinhaStr]
                      .value2 := titulorel + '  Data:' + DataExtendida(DataMes);

                    // Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=

                    with Range[Letras[NumCol] + LinhaStr,
                      Letras[NumCol] + LinhaStr].Font do
                      begin
                        Name := 'Arial';
                        Bold := true;
                        Size := 10;
                      end;

                    INC(NumLinha, 2);
                    // cabeçalho
                    LinhaStr := inttostr(NumLinha);
                    for NumCol := 1 to 3 do
                      Range[Letras[NumCol] + LinhaStr,
                        Letras[NumCol] + LinhaStr].value2 :=
                        sgFerias.Cells[NumCol, 0];

                    with Range[Letras[NumCol] + LinhaStr,
                      Letras[NumCol] + LinhaStr].Font do
                      begin
                        Name := 'Arial';
                        Bold := true;
                        Size := 10;
                      end;

                    INC(NumLinha, 1);

                    for i := 1 to (sgFerias.RowCount - 1) do
                      begin
                        if (sgFerias.Objects[1, i] = nil) then
                          break;
                        adoFeriasAquisicao.GotoBookmark
                          (TobjBookMark(sgFerias.Objects[1, i]).bmark);

                        LinhaStr := inttostr(NumLinha);
                        NumCol := 1;
                        Range[Letras[NumCol] + LinhaStr,
                          Letras[NumCol] + LinhaStr].value2 :=
                          adoFeriasAquisicao.FieldbyName('nomecad').AsString;

                        teste := FormatDateTime('dd/mm/yyyy',
                          adoFeriasAquisicao.FieldbyName('aquis_fim')
                          .asDateTime);
                        NumCol := 2;
                        Range[Letras[NumCol] + LinhaStr,
                          Letras[NumCol] + LinhaStr].value2 := teste;
                        NumCol := 3;
                        Range[Letras[NumCol] + LinhaStr,
                          Letras[NumCol] + LinhaStr].value2 :=
                          adoFeriasAquisicao.FieldbyName('CENTRO').AsString;
                        NumCol := 4;
                        teste := FormatDateTime('mmmm/YYYY',
                          adoFeriasAquisicao.FieldbyName('limitedegozo')
                          .asDateTime);
                        Range[Letras[NumCol] + LinhaStr,
                          Letras[NumCol] + LinhaStr].value2 := teste;

                        NumCol := 5;
                        Range[Letras[NumCol] + LinhaStr,
                          Letras[NumCol] + LinhaStr].value2 :=
                          adoFeriasAquisicao.FieldbyName('FALTAS').AsInteger;

                        INC(NumLinha, 1);
                      end;
                  end;

                ActiveWorkBook.SaveAs(FileName, OleVariant(xlNormal), '', '',
                  false, false, xlNochange, xlUserResolution, false, EmptyParam,
                  EmptyParam, EmptyParam, LCID);
                Quit;
              finally
                Screen.Cursor := velhoCursor;
                Disconnect;
              end;
            end;
        end;
    end;

end;

end.
