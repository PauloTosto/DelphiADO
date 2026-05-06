unit SelPartilha;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  SELREL, StdCtrls, Buttons, ExtCtrls, Mask, ADODB, funcoes_server, DBXJSON,
  funcoes_uti, funcoes_conversao, funcoes_Parceria;
// funcoes;

type
  TfrmSelPartilha = class(TfrmSelRel)
    medDataDe: TMaskEdit;
    Label1: TLabel;
    procedure FormKeyPress(Sender: TObject; var Key: Char);
    procedure medDataDeExit(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure btnTelaClick(Sender: TObject);
    private
      { Private declarations }
    protected
      procedure LimitaConsulta; override;
    public
      oPartilha: TStrings;
      AdoProduto: TAdoDataset;
        objParceria: TDadosParceiro;
      { Public declarations }
  end;

function ConvertaUnid(un_orig, un_dest: string; numero: double): double;

var
  frmSelPartilha: TfrmSelPartilha;

implementation

uses u_dmadofinan, ListaPartilha; // dmtrabalho

{$R *.DFM}

procedure TfrmSelPartilha.LimitaConsulta;
type
  TProd = record
    x: double;
    y: double;
    produto: string;
  end;

  TGlebas = record
    tpProdutos: array [0 .. 10] of TProd;
    tgleba: string;
  end;

  TUnid = record
    unid: string;
    unidorig: string;
    converte: boolean;
  end;
var
  data1, data2: TDateTime;
  Ano, Mes, Dia: word;
  ret: boolean;
  ind1, ind2, j, linhas, colunas, indProd: Integer;
  oProdutos, QuaisProd: TStrings;
  tgleba: string;
  // vetsoma : array[0..200] of TFloat;
  vetGlebas: array of TGlebas;
  TotProdutos: array [0 .. 10] of TProd;
  tproduto, tcampo: string;
  tamvet, maiorcoluna: Integer;
  ponto: Tpoint;
  velhoCursor: TCursor;
  vetUnid: array of TUnid;
 // AdoCatProd: TAdoDataset;
  str: string;

  // bMark : TBookMark;
begin
  dmadofinan.AtualQuery('CATPROD');
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  oProdutos := nil;
  QuaisProd := TStringList.Create;
  vetGlebas := nil;
  fillchar(TotProdutos, sizeof(TotProdutos), #0);

  tamvet := 20;
  SetLength(vetGlebas, tamvet);

//  AdoCatProd := TAdoDataset.Create(nil);

  with frmSelPartilha do
    begin

      oPartilha.Clear;
      if medDataDe.Text <> '  /  /  ' then
        data2 := StrToDate(medDataDe.Text)
      else
        exit;
      DecodeDate(data2, Ano, Mes, Dia);
      Dia := 1;
      data1 := EncodeDate(Ano, Mes, Dia);
      AdoProduto := DevolveQuery
        ('SELECT * FROM PRODUTO WHERE (ALLTRIM(DTOS(DATAP)) <> '''') AND ' +
        ' DATAP BETWEEN CTOD(''' + formatdatetime('mm/dd/yyyy', data1) +
        ''') AND  ' + 'CTOD(''' + formatdatetime('mm/dd/yyyy', data2) +
        ''') ORDER BY SETOR,GLEBA,DATAP', dmadofinan.PATH_TRABALHO, '',
        AdoProduto);
      with AdoProduto do
        begin

          while not(Eof = true) do
            begin
              try
                try
                  tproduto := FieldbyName('PROD').AsString;
                  tgleba := funcoes_server.Gleba_pela_data
                    (FieldbyName('QUA').AsString, Date);
                  indProd := QuaisProd.IndexOf(tproduto);
                  if indProd = -1 then
                    begin
                      indProd := QuaisProd.Add(tproduto);
                      TotProdutos[indProd].produto := tproduto;
                      TotProdutos[indProd].x := 0.000;
                      TotProdutos[indProd].y := 0.000;
                    end;
                  ind1 := oPartilha.IndexOf(tgleba);
                  if (ind1 = -1) then
                    begin
                      oProdutos := TStringList.Create;
                      ind1 := oPartilha.AddObject(tgleba, oProdutos);
                      if ind1 > (tamvet - 1) then
                        begin
                          tamvet := tamvet + 20;
                          SetLength(vetGlebas, tamvet);
                        end;
                      vetGlebas[ind1].tgleba := tgleba;
                    end;
                  ind2 := TStringList(oPartilha.Objects[ind1])
                    .IndexOf(tproduto);
                  if ind2 = -1 then
                    begin
                      ind2 := TStringList(oPartilha.Objects[ind1])
                        .Add(tproduto);
                      vetGlebas[ind1].tpProdutos[ind2].produto := tproduto;
                      vetGlebas[ind1].tpProdutos[ind2].x := 0.000;
                      vetGlebas[ind1].tpProdutos[ind2].y := 0.000;
                    end;
                  vetGlebas[ind1].tpProdutos[ind2].x :=
                    vetGlebas[ind1].tpProdutos[ind2].x +
                    FieldbyName('QUANT_FR').AsFloat;
                  vetGlebas[ind1].tpProdutos[ind2].y :=
                    vetGlebas[ind1].tpProdutos[ind2].y + FieldbyName('QUANT_PA')
                    .AsFloat + FieldbyName('QUANT_RI').AsFloat;
                  TotProdutos[indProd].x := TotProdutos[indProd].x +
                    FieldbyName('QUANT_FR').AsFloat;
                  TotProdutos[indProd].y := TotProdutos[indProd].y +
                    FieldbyName('QUANT_PA').AsFloat +
                    FieldbyName('QUANT_RI').AsFloat;

                except

                  Showmessage('Erro de Arquivo');
                  Screen.Cursor := velhoCursor;
                  raise;
                end;

              finally
                Next;
              end;
            end;
        end;

      if QuaisProd.Count > 0 then
        begin

          // montagem da stringGrid
          with frmPartilha.StringGrid1 do
            begin
              ponto := GetAveCharSize(Canvas);

              for ind1 := 0 to RowCount - 1 do
                Rows[ind1].Clear;
              for ind1 := 0 to ColCount - 1 do
                Cols[ind1].Clear;

              ColCount := 3 + (QuaisProd.Count * 2);
              FixedRows := 3;
              FixedCols := 1;
              RowCount := oPartilha.Count + FixedRows + 1;
              // tam da coluna fixa
              ColWidths[0] := ponto.x;
              // Montagem do cabecário de 2 linhas
              // ind2
              colunas := 3;
              linhas := 0;
              SetLength(vetUnid, QuaisProd.Count);
              for ind1 := 0 to QuaisProd.Count - 1 do
                begin
                 // str := 'Select * from CATPROD where (COD = '''
                 //   + QuaisProd[ind1] + ''')';
                  dmadofinan.QrCatProd.Filter := '(COD = '''
                    + QuaisProd[ind1] + ''')';
                  //AdoCatProd := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
                    //AdoCatProd);
                  tproduto := trim(dmadofinan.QrCatProd.FieldbyName('DESCRI').AsString);
                  vetUnid[ind1].unid := '';
                  vetUnid[ind1].unidorig := '';
                  vetUnid[ind1].converte := false;
                  if trim(dmadofinan.QrCatProd.FieldbyName('UNID_PART').AsString) <> ''
                  then
                    begin
                      vetUnid[ind1].unid :=
                        trim(dmadofinan.QrCatProd.FieldbyName('UNID_PART').AsString);
                      vetUnid[ind1].converte := true;
                      vetUnid[ind1].unidorig :=
                        trim(dmadofinan.QrCatProd.FieldbyName('UNID_BENE').AsString);
                    end
                  else
                    begin
                      if trim(dmadofinan.QrCatProd.FieldbyName('UNID_PART').AsString) <> ''
                      then
                        vetUnid[ind1].unid :=
                          trim(dmadofinan.QrCatProd.FieldbyName('UNID_BENE').AsString)
                      else
                        vetUnid[ind1].unid :=
                          trim(dmadofinan.QrCatProd.FieldbyName('NATURA').AsString);
                    end;
                  maiorcoluna := Canvas.TextWidth(tproduto);
                  INC(maiorcoluna, ponto.x);
                  if maiorcoluna < (ponto.x * 11) then
                    maiorcoluna := (ponto.x * 11);
                  ColWidths[colunas] := maiorcoluna; // maiorcoluna;
                  Cells[colunas, linhas] := tproduto;
                  INC(colunas);
                  ColWidths[colunas] := maiorcoluna; // maiorcoluna;
                  Cells[colunas, linhas] := tproduto;
                  INC(colunas);
                end;
              linhas := 1;
              Cells[1, linhas] := 'Glebas';
              ColWidths[1] := Canvas.TextWidth('Glebas') + 4;
              Cells[2, linhas] := 'Parceiros Agrícolas';
              ColWidths[2] := Canvas.TextWidth('Parceiros Agrícolas') +
                (20 * 5);

              colunas := 3;
              linhas := 1;
              for ind1 := 0 to QuaisProd.Count - 1 do
                begin
                  // ColWidths[colunas] := Canvas.TextWidth('(FRVJ)')+4;
                  Cells[colunas, linhas] := '(PROP.)';
                  INC(colunas);
                  // ColWidths[colunas] := Canvas.TextWidth('(PART)')+4;
                  Cells[colunas, linhas] := '(PARC.)';
                  INC(colunas);
                end;
              colunas := 3;
              linhas := 2;
              for ind1 := 0 to QuaisProd.Count - 1 do
                begin

                  // ColWidths[colunas] := Canvas.TextWidth('(FRVJ)')+4;
                  Cells[colunas, linhas] := vetUnid[ind1].unid;
                  INC(colunas);
                  // ColWidths[colunas] := Canvas.TextWidth('(PART)')+4;
                  Cells[colunas, linhas] := vetUnid[ind1].unid;
                  INC(colunas);
                end;
              // realiza as conversoes se necessario

              for j := 0 to (QuaisProd.Count - 1) do
                begin
                  TotProdutos[j].x := 0.000;
                  TotProdutos[j].y := 0.000;
                  for ind1 := 0 to (oPartilha.Count - 1) do
                    begin
                      ind2 := TStringList(oPartilha.Objects[ind1])
                        .IndexOf(QuaisProd[j]);
                      if vetUnid[j].converte = true then
                        begin
                          vetGlebas[ind1].tpProdutos[ind2].x :=
                            ConvertaUnid(vetUnid[j].unidorig, vetUnid[j].unid,
                            vetGlebas[ind1].tpProdutos[ind2].x);
                          vetGlebas[ind1].tpProdutos[ind2].y :=
                            ConvertaUnid(vetUnid[j].unidorig, vetUnid[j].unid,
                            vetGlebas[ind1].tpProdutos[ind2].y);
                        end;

                      tcampo := trim
                        (floattostrf(vetGlebas[ind1].tpProdutos[ind2].x,
                        ffnumber, 12, 3));
                      if copy(tcampo, length(tcampo), 1) = '5' then
                        begin
                          if (tcampo = trim
                            (floattostrf(vetGlebas[ind1].tpProdutos[ind2].y,
                            ffnumber, 12, 3))) then
                            begin
                              vetGlebas[ind1].tpProdutos[ind2].y :=
                                vetGlebas[ind1].tpProdutos[ind2].y + 0.001;
                              vetGlebas[ind1].tpProdutos[ind2].x :=
                                vetGlebas[ind1].tpProdutos[ind2].x - 0.001;
                            end;
                        end;
                      TotProdutos[j].x := TotProdutos[j].x + vetGlebas[ind1]
                        .tpProdutos[ind2].x;
                      TotProdutos[j].y := TotProdutos[j].y + vetGlebas[ind1]
                        .tpProdutos[ind2].y;
                    end;
                end;

              linhas := FixedRows;
              for ind1 := 0 to (oPartilha.Count - 1) do
                begin
                  Rows[linhas].Add('');
                  Rows[linhas].Add(oPartilha.Strings[ind1]);
                  objParceria.VerifiqueParceria('',
                    oPartilha.Strings[ind1], '', StrToDate(medDataDe.Text));
                  Rows[linhas].Add(objParceria.NomeParceiro);

                  // Rows[linhas].Add(EParceiro(oPartilha.Strings[ind1], DmTRab,
                  // StrToDate(medDataDe.Text)));
                  for j := 0 to (QuaisProd.Count - 1) do
                    begin
                      ind2 := TStringList(oPartilha.Objects[ind1])
                        .IndexOf(QuaisProd[j]);
                      if ind2 = -1 then
                        begin
                          Rows[linhas].Add('');
                          Rows[linhas].Add('');
                        end
                      else
                        begin
                          Rows[linhas]
                            .Add(complete(floattostrf(vetGlebas[ind1].tpProdutos
                            [ind2].x, ffnumber, 12, 2), 11));
                          Rows[linhas]
                            .Add(complete(floattostrf(vetGlebas[ind1].tpProdutos
                            [ind2].y, ffnumber, 12, 2), 11));
                        end;
                    end;
                  INC(linhas);
                end;
              // Linha de Totais
              Rows[linhas].Add('');
              Rows[linhas].Add('');
              Rows[linhas].Add('TOTAIS');
              for j := 0 to (QuaisProd.Count - 1) do
                begin
                  Rows[linhas].Add(complete(floattostrf(TotProdutos[j].x,
                    ffnumber, 12, 2), 11));
                  Rows[linhas].Add(complete(floattostrf(TotProdutos[j].y,
                    ffnumber, 12, 2), 11));
                end;

              // DmTrab.tblCatProd.Close;
            end;
          QuaisProd.Free;
          if oProdutos <> nil then
            oProdutos.Free;
          // vetGlebas := nil;
        end
      else
        begin
          with frmPartilha.StringGrid1 do
            begin
              ColCount := 0;
              RowCount := 0;
            end;
        end;
      Screen.Cursor := velhoCursor;
    end;
end;

function ConvertaUnid(un_orig, un_dest: string; numero: double): double;
begin
  result := numero;
  if ((POS('KG', UpperCase(un_orig)) <> 0) and
    (POS('ARR', UpperCase(un_dest)) <> 0)) then
    // begin
    try
      result := strtofloat(floattostrf(numero / 15, ffFixed, 12, 3));
    except
      Showmessage('Erro Conversão');
    end;
end;

procedure TfrmSelPartilha.FormKeyPress(Sender: TObject; var Key: Char);
begin
  if Key = #13 then
    begin
      Key := #0;
      Perform(WM_NextDlgCtl, 0, 0);
    end
  else
    inherited;
end;

procedure TfrmSelPartilha.medDataDeExit(Sender: TObject);
begin
  inherited;
  if medDataDe.Text <> '  /  /  ' then
    begin
      try
        StrToDate(medDataDe.Text);
      except
        on EConvertError do
          begin
            Showmessage('Data Invalida');
            medDataDe.Clear;
            medDataDe.SetFocus;
          end
      end;
    end;

end;

procedure TfrmSelPartilha.FormCreate(Sender: TObject);
begin
  inherited;
  AdoProduto := TAdoDataset.Create(self);
  Application.CreateForm(TfrmPartilha, frmPartilha);
  oPartilha := TStringList.Create;
  objParceria:= TDadosParceiro.create();
end;

procedure TfrmSelPartilha.FormDestroy(Sender: TObject);
begin
  AdoProduto.Destroy;
  // frmPartilha.Close;
  frmPartilha.Destroy;
  oPartilha.Free;
  inherited;

end;

procedure TfrmSelPartilha.btnTelaClick(Sender: TObject);
var
  i: Integer;
  tamanho: Integer;
begin
  inherited;
  LimitaConsulta;
  if (frmPartilha.StringGrid1.ColCount = 1) then
    exit;
  with frmPartilha.StringGrid1 do
    begin
      tamanho := 0;
      for i := 0 to ColCount - 1 do
        tamanho := tamanho + ColWidths[i];
      tamanho := tamanho + 18;
    end;
  frmPartilha.Width := tamanho;
  frmPartilha.DataRelatorio := StrToDate(medDataDe.Text);
  frmPartilha.Show;
end;

end.
