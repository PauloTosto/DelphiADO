unit fBalanco;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.ExtCtrls, nTableAdo, MaskUtils,
  AdoDb,
  Vcl.Buttons, Vcl.StdCtrls, Vcl.ComCtrls, funcoes_server, Data.DB, Vcl.Grids,
  Vcl.DBGrids,
  System.JSON, AdoParsePt;

type

  TobjSoma = class(TObject)
    val1, val2, val3: double;
    oMark: TBytes;
  end;

  TMark = class(TObject)
    oMark: TBytes;
  end;

  TDataCompara = class(TObject)
    odata: TDate;
  end;

  TFrmBalanco = class(TForm)
    Panel1: TPanel;
    pnFiltro: TPanel;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    rgTipoBalanco: TRadioGroup;
    EdGrupoContas: TEdit;
    Label1: TLabel;
    rgAntiBalanco: TRadioGroup;
    EdUltimaPagina: TEdit;
    Label2: TLabel;
    sbConsulta: TSpeedButton;
    DBGrid1: TDBGrid;
    DataSource1: TDataSource;
    procedure sbConsultaClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure PlaconGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

  private
    { Private declarations }
    ultimaAtual_Balanco: TDate;
    Mat_Sint: TStrings;
    Nome_Empresa: string;
   // tabelaFin : TAdoDataSet;
    function Sele_Balanco(): Boolean;
    function Descricao(DataSet: TDAtaSet): String;
    function DescarregaTotais(oLista_Sint: TStrings): Boolean;
    function Verifique_Sdos(tconta: string; data1, data2, ult_data_bal: TDate)
      : TobjSoma;
    function Anti_Verifique(tconta: string; data1, data2, ult_data_bal: TDate)
      : TobjSoma;
    function Check_Conta(campodbf: string): Boolean;

    function AtualizaPlano(): Boolean;
    //function TabelaFinanceira:TadoDataset;

    procedure MonteGrids;
  public
    { Public declarations }
    oFiltro: TAdoFiltroEspecial;
    adoBancos, adoPLacon, adoMovFIn, adoPesqPlacon: TAdoDataSet;
    GrauBalanco: string;
    Grupo_Balanco: string;
  end;
function AdoQuery(diretorio: String; strselect: string;
  indexname: string = ''): TJSONArray;

var
  FrmBalanco: TFrmBalanco;

implementation

uses u_dmadoFinan;

{$R *.dfm}
{ TFrmBalanco }


{
 SELECT        placon.numconta, alltrim(movfin.credito) AS finan, SUM(movfin.valor) AS valor1
FROM            movfin, placon
WHERE        movfin.debito = placon.desc2 AND ((alltrim(movfin.debito) <> '') AND (movfin.data BETWEEN ctod('01/01/2015') AND ctod('12/31/2015')) AND (subs(placon.numconta, 6, 3) <> '000') AND (Val(alltrim(movfin.credito))
                         IN
                             (SELECT        bancos.nbanco
                               FROM            bancos, placon placon3
                               WHERE        bancos.contab = placon3.numconta AND (bancos.contab <> ''))) OR
                         (alltrim(movfin.debito) <> '') AND (movfin.data BETWEEN ctod('01/01/2015') AND ctod('12/31/2015')) AND (subs(placon.numconta, 6, 3) <> '000') AND (movfin.credito IN
                             (SELECT        desc2
                               FROM            placon placon2
                               WHERE        (subs(numconta, 6, 3) <> '000'))) OR
                         (alltrim(movfin.credito) = ''))
GROUP BY placon.numconta, finan
ORDER BY placon.numconta
}
procedure TFrmBalanco.FormCreate(Sender: TObject);
var
  str: string;
begin
  adoMovFIn := TAdoDataSet.Create(self);
  adoBancos := TAdoDataSet.Create(self);
  adoPesqPlacon := TAdoDataSet.Create(self);
  adoPesqPlacon := DEvolveQuery('SELECT numconta,DESC2 FROM placon WHERE ' +
    ' (substr(numconta, 6, 3) <> ''000'')', dmadofinan.PATH_CONTAB, '',
    adoPesqPlacon);

  adoPLacon := TAdoDataSet.Create(self);
  str := 'SELECT * FROM PLACON WHERE numconta = null';
  adoPLacon := DEvolveQuery(str, dmadofinan.PATH_CONTAB, '', adoPLacon);


 str := 'SELECT nbanco, placon.desc2, contab,'+
   ' iif(LEN(alltrim(str(nbanco)))=1,''0''+alltrim(str(nbanco)),alltrim(str(nbanco))) BancoNum '+
   ' FROM bancos ,PLACON '+
   ' where (bancos.contab = placon.numconta)  and contab <> '''' '+
    ' order by banconum';


  adoBancos :=  DEvolveQuery(str,
    dmadofinan.PATH_CONTAB, '',adoBancos);

  oFiltro := TAdoFiltroEspecial.Create(self);
  with oFiltro do
  begin
    oTable := adoPLacon;
    DataSource1.DataSet := oTable;
    DBGrid := DBGrid1;
    DBGrid.DataSource := DataSource1;
  end;
  DBGrid1.Visible := false;
  Mat_Sint := TStringList.Create;

end;






function AdoQuery(diretorio: String; strselect: string;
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
  ADODataSet1.Active := true;

  ojson := ClassAdoParse.Create;
  result := ojson.AdoDataSettoJson(ADODataSet1);

  ADODataSet1.Active := false;
  //ADOConnection1.Connected := false;
  ADODataSet1.Destroy;
  ojson.Free;
end;




procedure TFrmBalanco.FormDestroy(Sender: TObject);
begin
  //
  adoPesqPlacon.Destroy;
  adoBancos.Destroy;
  if ofiltro <> nil then
    oFiltro.Destroy;
  //adoPLacon.Destroy;
  Mat_Sint.Free;
end;

procedure TFrmBalanco.MonteGrids;
var
  campo: TField;
begin
  //
  oFiltro.Campos.Clear;

  with oFiltro do
  begin
    campo := oTable.FindField('NUMCONTA');
    if campo <> nil then
    begin
      campo.onGetText := PlaconGetText;
    end;
    Campos.Add('NUMCONTA');
    Campos.Cabecalho[Campos.Count - 1] := 'Descrição';
    Campos.Tamanho[Campos.Count - 1] := 50;
    Campos.Add('VAL1');
    Campos.Cabecalho[Campos.Count - 1] := 'Sdo Anterior';
    Campos.Tamanho[Campos.Count - 1] := 16;
    Campos.Add('VAL2');
    Campos.Cabecalho[Campos.Count - 1] := 'Credito';
    Campos.Tamanho[Campos.Count - 1] := 16;
    Campos.Add('VAL3');
    Campos.Cabecalho[Campos.Count - 1] := 'Debito';
    Campos.Tamanho[Campos.Count - 1] := 16;
    Campos.Add('SDOVIRTUAL');
    Campos.Cabecalho[Campos.Count - 1] := 'Sdo Atual';
    Campos.Tamanho[Campos.Count - 1] := 16;

  end;

end;

procedure TFrmBalanco.PlaconGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  Text := Descricao((Sender as TField).DataSet);
end;

function TFrmBalanco.Descricao(DataSet: TDAtaSet): String;
var
  lit: string;
  n, n1: integer;
  Descricao: string;
begin
  lit := '';
  Descricao := DataSet.FieldbyName('DESCRICAO').asString;
  if rgTipoBalanco.ItemIndex = 0 then
  begin
    n := 50;
    n1 := 13;
  end
  else
  begin
    n := 40;
    n1 := 4;
  end;
  result := StringofChar(' ', n); // space(n);
  if (Copy(DataSet.FieldbyName('NUMCONTA').asString, 6, 3) <> '000') then
    lit := FormatMaskText('9.9.9.99.999;0', DataSet.FieldbyName('NUMCONTA')
      .asString) + ' ' + Copy(Descricao, 1, n - n1)
  else if (Copy(DataSet.FieldbyName('NUMCONTA').asString, 4, 2) <> '00') then
    lit := FormatMaskText('9.9.9.99;0',
      Copy(DataSet.FieldbyName('NUMCONTA').asString, 1, 5)) + ' ' +
      Copy(Descricao, 1, n - n1)
  else if (Copy(DataSet.FieldbyName('NUMCONTA').asString, 3, 1) <> '0') then
    lit := FormatMaskText('9.9.9;0',
      Copy(DataSet.FieldbyName('NUMCONTA').asString, 1, 3)) + ' ' +
      Copy(Descricao, 1, n - n1)
  else if (Copy(DataSet.FieldbyName('NUMCONTA').asString, 2, 1) <> '0') then
    lit := FormatMaskText('9.9;0',
      Copy(DataSet.FieldbyName('NUMCONTA').asString, 1, 2)) + ' ' +
      Copy(Descricao, 1, n - n1)
  else if (Copy(DataSet.FieldbyName('NUMCONTA').asString, 1, 1) <> '0') then
    lit := FormatMaskText('9;0', Copy(DataSet.FieldbyName('NUMCONTA').asString,
      1, 1)) + ' ' + Copy(Descricao, 1, n - n1);
  result := lit;
end;

procedure TFrmBalanco.sbConsultaClick(Sender: TObject);
var
  str: string;
  AdoMinDataPLacon: TAdoDataSet;
  vCursor : TCursor;
begin

  //
DBGrid1.Visible := false;
  vCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  AdoMinDataPLacon := TAdoDataSet.Create(self);
  AdoMinDataPLacon := DEvolveQuery
    ('SELECT MIN(DATA) as ULT_ATUAL FROM PLACON where (numconta <> '''') and (DATA <> ctod(''''))',
    dmadofinan.PATH_CONTAB, '', AdoMinDataPLacon);
  if (AdoMinDataPLacon.RecordCount > 0) then
  begin
    ultimaAtual_Balanco := AdoMinDataPLacon.FieldbyName('ULT_ATUAL').AsDateTime;
  end;
  AdoMinDataPLacon.Destroy;

  str := 'SELECT PLACON.* , 0 as zerado,(VAL1+VAL2-VAL3) as SDOVIRTUAL FROM PLACON '+
  'WHERE NUMCONTA <> '''' ORDER BY NUMCONTA';
  with oFiltro do
  begin
    oTable.DisableControls;
    oTable := DEvolveQuery(str, dmadofinan.PATH_CONTAB, '', oTable);
  end;

  if oFiltro.oTable.FieldbyName('NUMCONTA').asString = '00000000' then
  begin
    Nome_Empresa := oFiltro.oTable.FieldbyName('DESCRICAO').asString;
    oFiltro.oTable.Edit;
    oFiltro.oTable.FieldbyName('zerado').AsInteger := 1;
    oFiltro.oTable.Post;
    oFiltro.oTable.Next;
  end;
  if EdGrupoContas.Text = '' then
    Grupo_Balanco := Copy(oFiltro.oTable.FieldbyName('NUMCONTA')
      .asString, 1, 1);

//  ultimaAtual_Balanco := strtodate('01/01/2012');
  str := 'SELECT DATA,DEBITO,CREDITO,VALOR,DOC FROM MOVFIN WHERE (DATA > CTOD(''' +
    FormatDateTime('mm/dd/yyyy', ultimaAtual_Balanco) + ''') ) and ' +
    '(DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy', dtData2.Date) + ''') ) '+
   ' AND (subs(debito, 1, 1) <> ''*'') AND (subs(credito, 1, 1) <> ''*'')';

  adoMovFIn := DEvolveQuery(str, dmadofinan.PATH_CONTAB, '', adoMovFIn);

  //
  while not oFiltro.oTable.eof do
  begin
    Sele_Balanco;
    oFiltro.oTable.Next;
  end;
  oFiltro.oTable.Filter := 'Zerado = 0';
  oFiltro.oTable.Filtered := true;
  MonteGrids;
  oFiltro.ConfigureDBGrid;
  with oFiltro do
  begin
    with oTable.FieldbyName('VAL1') as TBCDField do
    begin
      // EditFormat := '####,##0.0000';
      DisplayFormat := '###,###,###,##0.00';
    end;
    with oTable.FieldbyName('VAL2') as TBCDField do
    begin
      DisplayFormat := '###,###,###,##0.00';
    end;
    with oTable.FieldbyName('VAL3') as TBCDField do
    begin
      DisplayFormat := '###,###,###,##0.00';
    end;
    with oTable.FieldbyName('SDOVIRTUAL') as TBCDField do
    begin
      DisplayFormat := '###,###,###,##0.00';
    end;

  end;

  oFiltro.oTable.EnableControls;
  Screen.Cursor := vCursor;
  DBGrid1.Visible := true;
end;

function TFrmBalanco.DescarregaTotais(oLista_Sint: TStrings): Boolean;
var
  i: integer;
  soma: TobjSoma;
  bMark: TBytes;
begin
  for i := 0 TO oLista_Sint.Count - 1 do
  begin
    bMark := oFiltro.oTable.GetBookmark;
    soma := TobjSoma(oLista_Sint.Objects[i]);
    if (soma.val1 = 0.0) and (soma.val2 = 0.0) and (soma.val3 = 0.0) then
    begin
      oFiltro.oTable.GotoBookmark(soma.oMark);
      oFiltro.oTable.Edit;
      oFiltro.oTable.FieldByName('ZERADO').AsInteger := 1;
       oFiltro.oTable.Post;
    end
    else
    begin
      oFiltro.oTable.GotoBookmark(soma.oMark);
      oFiltro.oTable.Edit;
      oFiltro.oTable.FieldbyName('VAL1').asFloat :=
        oFiltro.oTable.FieldbyName('VAL1').asFloat + soma.val1;
      oFiltro.oTable.FieldbyName('VAL2').asFloat :=
        oFiltro.oTable.FieldbyName('VAL2').asFloat + soma.val2;
      oFiltro.oTable.FieldbyName('VAL3').asFloat :=
        oFiltro.oTable.FieldbyName('VAL3').asFloat + soma.val3;
      oFiltro.oTable.FieldbyName('SDOVIRTUAL').asFloat :=
        oFiltro.oTable.FieldbyName('VAL1').asFloat + oFiltro.oTable.FieldbyName
        ('VAL2').asFloat - oFiltro.oTable.FieldbyName('VAL3').asFloat;

      oFiltro.oTable.Post;
    end;

  end;

end;

function TFrmBalanco.Sele_Balanco: Boolean;

var
  numconta, tconta: string;
  // Mat_Sint := [ [], [], [] ]
  Mat_Cop: TStrings;
  soma, outrosoma: TobjSoma;
  i: integer;
  bMark: TBytes;
begin
  result := true;
  Mat_Cop := TStringList.Create;
  /// * Verifica a data da ultima atualizacao do Balanco. Isto para cada registro*/
  // /* Se a data da ultima atualizacao for menor
  // que a data1 do periodo. OK. Realize oPeracao.
  // Caso Contrario, avise: Dados de Balanco ja atualizados,e,encerre*/

  oFiltro.oTable.Edit;
  oFiltro.oTable.FieldbyName('VAL1').asFloat := 0;
  oFiltro.oTable.FieldbyName('VAL2').asFloat := 0;
  oFiltro.oTable.FieldbyName('VAL3').asFloat := 0;
  oFiltro.oTable.FieldbyName('SDOVIRTUAL').asFloat := 0;
  oFiltro.oTable.FieldbyName('INDICE').asString := '';
  oFiltro.oTable.Post;

  numconta := oFiltro.oTable.FieldbyName('NUMCONTA').asString;
  IF Grupo_Balanco <> Copy(numconta, 1, length(Grupo_Balanco)) then
  begin
    Grupo_Balanco := Copy(numconta, 1, length(Grupo_Balanco));
    DescarregaTotais(Mat_Sint);
    Mat_Sint.Clear;
  end;
  { IF inkey() == 27
    KEYBOARD(CHR(27))
    RETURN(.F.)
    ENDIF }
  // guarda as contas_sinteticas
  IF Copy(numconta, 6, 3) = '000' then
  begin
    soma := TobjSoma.Create;
    soma.oMark := oFiltro.oTable.GetBookmark;
    if (Copy(numconta, 2, 7) = '0000000') then
      Mat_Sint.AddObject(Copy(numconta, 1, 1), soma)
    else if Copy(numconta, 3, 6) = '000000' then
      Mat_Sint.AddObject(Copy(numconta, 1, 2), soma)
    else if Copy(numconta, 4, 5) = '00000' then
      Mat_Sint.AddObject(Copy(numconta, 1, 3), soma)
    else
      Mat_Sint.AddObject(Copy(numconta, 1, 5), soma);
    exit;
  end;
  // * Pesquisa se Numconta eh uma conta financeira oficial */
  // * Portanto, DA PRIORIDADE a CONTA FINANCEIRA PELO NUMERO DELA */
  adoBancos.Filter := 'CONTAB = ' + QuotedStr(numconta);
  adoBancos.Filtered := true;
  if adoBancos.RecordCount > 0 then
  begin
    tconta := adoBancos.FieldbyName('NBANCO').asString + StringofChar(' ', 23)
  end
  else
    tconta := oFiltro.oTable.FieldbyName('DESC2').asString;
  { tconta := ASCAN(Fin_Oficial[2],NUMCONTA)
    IF tconta # 0
    tconta := Fin_Oficial[1,tconta] + SPACE(23)  // pega o mnemonico correspondente
    ELSE
    tconta := DESC2;
  }

  IF (trim(tconta) = '') then
  begin
    if (oFiltro.oTable.FieldbyName('SDO').asFloat <> 0) then
    // So opera o saldo, quando a conta nao existe no desc2.
    begin
      Mat_Cop.Clear; // := [[],[],[]]
      FOR i := 0 TO Mat_Sint.Count - 1 do
      begin
        soma := TobjSoma(Mat_Sint.Objects[i]); // LEN(Mat_Sint[2])
        if Mat_Sint[i] = Copy(numconta, 1, length(Mat_Sint[i])) then
        begin
          soma.val1 := soma.val1 + oFiltro.oTable.FieldbyName('SDO').asFloat;
          Mat_Cop.AddObject(Mat_Sint[i], soma);
        end
        else if (soma.val1 = 0) and (soma.val2 = 0) and (soma.val3 = 0) then
        begin
          bMark := oFiltro.oTable.GetBookmark;
          oFiltro.oTable.GotoBookmark(soma.oMark);
          oFiltro.oTable.Edit;
          oFiltro.oTable.FieldbyName('zerado').AsInteger := 1;
          oFiltro.oTable.Post;
          // oFiltro.oTable.Delete;
          oFiltro.oTable.GotoBookmark(bMark);

        end
        else
        begin
          bMark := oFiltro.oTable.GetBookmark;
          oFiltro.oTable.GotoBookmark(soma.oMark);
          oFiltro.oTable.Edit;
          oFiltro.oTable.FieldbyName('VAL1').asFloat :=
            oFiltro.oTable.FieldbyName('VAL1').asFloat + soma.val1;
          oFiltro.oTable.FieldbyName('VAL2').asFloat :=
            oFiltro.oTable.FieldbyName('VAL2').asFloat + soma.val2;
          oFiltro.oTable.FieldbyName('VAL3').asFloat :=
            oFiltro.oTable.FieldbyName('VAL3').asFloat + soma.val3;
          oFiltro.oTable.FieldbyName('SDOVIRTUAL').asFloat :=
            oFiltro.oTable.FieldbyName('VAL1').asFloat +
            oFiltro.oTable.FieldbyName('VAL2').asFloat -
            oFiltro.oTable.FieldbyName('VAL3').asFloat;

          oFiltro.oTable.Post;
          oFiltro.oTable.GotoBookmark(bMark);

        end;

      end;

      // DO WHILE !RLOCK(); ENDDO
      oFiltro.oTable.Edit;
      oFiltro.oTable.FieldbyName('VAL1').asFloat :=
        oFiltro.oTable.FieldbyName('SDO').asFloat;
      oFiltro.oTable.Post;
      Mat_Sint.Clear;
      for i := 0 to Mat_Cop.Count - 1 do
        Mat_Sint.AddObject(Mat_Cop[i], Mat_Cop.Objects[i]);
      result := true;
      exit;
    end
    else
    begin
      result := false;
      exit;
    end;
  end;

  if rgAntiBalanco.ItemIndex = 0 then
  begin
    outrosoma := Verifique_Sdos(tconta, dtData1.Date, dtData2.Date,
      oFiltro.oTable.FieldbyName('DATA').AsDateTime + 1);
  end
  else
  begin
    outrosoma := Anti_Verifique(tconta, dtData1.Date, dtData2.Date,
      oFiltro.oTable.FieldbyName('DATA').AsDateTime + 1);
  end;
  if (outrosoma.val1 = 0) AND (outrosoma.val2 = 0) AND (outrosoma.val3 = 0) AND
    (oFiltro.oTable.FieldbyName('SDO').asFloat = 0.0) then
  begin
    result := false;
    exit;

  end;
  outrosoma.val1 := outrosoma.val1 + oFiltro.oTable.FieldbyName('SDO').asFloat;
  oFiltro.oTable.Edit;
  oFiltro.oTable.FieldbyName('VAL1').asFloat :=
    oFiltro.oTable.FieldbyName('VAL1').asFloat + outrosoma.val1;
  oFiltro.oTable.FieldbyName('VAL2').asFloat :=
    oFiltro.oTable.FieldbyName('VAL2').asFloat + outrosoma.val2;
  oFiltro.oTable.FieldbyName('VAL3').asFloat :=
    oFiltro.oTable.FieldbyName('VAL3').asFloat + outrosoma.val3;
  oFiltro.oTable.FieldbyName('SDOVIRTUAL').asFloat :=
    oFiltro.oTable.FieldbyName('VAL1').asFloat + oFiltro.oTable.FieldbyName
    ('VAL2').asFloat - oFiltro.oTable.FieldbyName('VAL3').asFloat;

  oFiltro.oTable.Post;

  Mat_Cop.Clear;
  for i := 0 to Mat_Sint.Count - 1 do
  begin
    soma := TobjSoma(Mat_Sint.Objects[i]);
    if (Mat_Sint[i] = Copy(oFiltro.oTable.FieldbyName('NUMCONTA').asString, 1,
      length(Mat_Sint[i]))) then
    begin
      soma.val1 := soma.val1 + outrosoma.val1;
      soma.val2 := soma.val2 + outrosoma.val2;
      soma.val3 := soma.val3 + outrosoma.val3;
      Mat_Cop.AddObject(Mat_Sint[i], soma);
    end
    else if (soma.val1 = 0) AND (soma.val2 = 0) AND (soma.val3 = 0) then
    begin
      bMark := oFiltro.oTable.GetBookmark;
      oFiltro.oTable.GotoBookmark(soma.oMark);
      oFiltro.oTable.Edit;
      oFiltro.oTable.FieldbyName('zerado').AsInteger := 1;
      oFiltro.oTable.Post;
      // oFiltro.oTable.Delete;
      oFiltro.oTable.GotoBookmark(bMark);
    end
    else
    begin
      bMark := oFiltro.oTable.GetBookmark;
      oFiltro.oTable.GotoBookmark(soma.oMark);
      oFiltro.oTable.Edit;
      oFiltro.oTable.FieldbyName('VAL1').asFloat :=
        oFiltro.oTable.FieldbyName('VAL1').asFloat + soma.val1;
      oFiltro.oTable.FieldbyName('VAL2').asFloat :=
        oFiltro.oTable.FieldbyName('VAL2').asFloat + soma.val2;
      oFiltro.oTable.FieldbyName('VAL3').asFloat :=
        oFiltro.oTable.FieldbyName('VAL3').asFloat + soma.val3;
      oFiltro.oTable.FieldbyName('SDOVIRTUAL').asFloat :=
        oFiltro.oTable.FieldbyName('VAL1').asFloat + oFiltro.oTable.FieldbyName
        ('VAL2').asFloat - oFiltro.oTable.FieldbyName('VAL3').asFloat;

      oFiltro.oTable.Post;
      oFiltro.oTable.GotoBookmark(bMark);
    end;
  end;
  Mat_Sint.Clear;
  for i := 0 to Mat_Cop.Count - 1 do
    Mat_Sint.AddObject(Mat_Cop[i], Mat_Cop.Objects[i]);
  result := true;
end;


  {    fin_oficial[1] = tbanco)
      fin_oficial[2] = BA->CONTAB)
      fin_oficial[3] := PLA->DESC2)
       contas_fin[1] := tbanco
       contas_fin[2] := DESC2
   }


function TFrmBalanco.AtualizaPlano: Boolean;
begin
  { LOCAL atual_valor := .oBro:Atual, i, tsele := SELECT()
    IF MONTH(.oFil:var[1,1] - 1) ==  MONTH(.oFil:var[1,1])
    Disp_Msg("Tem que Ser o 1. dia do Mes",20)
    RETURN(NIL)
    ENDIF
    IF MONTH(.oFil:var[1,2] + 1) ==  MONTH(.oFil:var[1,2])
    Disp_Msg("Tem que Ser o ultimo dia do Mes",20)
    RETURN(NIL)
    ENDIF
    IF !EMPTY(.oFil:Var[2,1])
    Disp_Msg("Tem que Ser o Plano Inteiro",20)
    RETURN(NIL)
    ENDIF
    IF !Confirmas(20,40,"Atualiza Plano de Contas?")
    RETURN(NIL)
    ENDIF
    .Arquivos[_PLACON]:Inicia_Arq()
    FOR i = 1 TO LEN(.oBro:Buffer)/4
    .oBro:Leia(i)
    // salva valores ultima atualizacao
    DO WHILE !RLOCK(); ENDDO
    FIELD->ANT_SDO   := SDO
    FIELD->DATA_ANT  := DATA
    FIELD->DATA      := .oFil:var[1,2]
    FIELD->SDO     := VAL1 + VAL2 - VAL3
    UNLOCK
    NEXT
    GOTO TOP
    DO WHILE !EOF()
    IF DATA <> .oFil:var[1,2]
    DO WHILE !RLOCK(); ENDDO
    FIELD->DATA_ANT  := DATA
    FIELD->DATA      := .oFil:var[1,2]
    UNLOCK
    ENDIF
    SKIP
    ENDDO
    SELE &tsele
    .oBro:Atual := atual_valor
  }
end;

function TFrmBalanco.Check_Conta(campodbf: string): Boolean;
begin
  result := false;
  if campodbf = '' then
    exit;
  adoBancos.Filter := 'BancoNum = ' + QuotedStr(trim(campodbf));
  adoBancos.Filtered := true;
  if adoBancos.RecordCount > 0 then
     result := true
  else
  begin
    //result := false;
    adoPesqPlacon.Filter := 'DESC2 = ' + QuotedStr(campodbf);
    adoPesqPlacon.Filtered := true;
    if (adoPesqPlacon.RecordCount > 0) then
      If (Copy(adoPesqPlacon.FieldbyName('NUMCONTA').asString, 6, 3) <> '000')
      then
        result := true;
  end;
end;
{
FUNCTION check_conta(campodbf)
LOCAL ret := .F. , tsele, nreg, torder2
   IF EMPTY(campodbf)
      RETURN(.T.)
   ENDIF
    /* Verifica se Registro eh do tipo financeiro */
   IF ASCAN(Fin_Oficial[1],ALLTRIM(campodbf)) # 0
      ret := .T.
   ELSEIF ASCAN(Contas_Fin[1],ALLTRIM(campodbf)) == 0 // nao eh conta financeira
      tsele := SELECT()
      .Arquivos[_PLACON]:Inicia_Arq()
      nreg := RECNO()
      torder2 := INDEXORD()
      SET ORDER TO 2
      SEEK campodbf
      IF !EOF()
         IF SUBS(NUMCONTA,6,3) <> "000"
            ret := .T.
         ENDIF
      ENDIF
      GOTO nreg
      SET ORDER TO torder2
      SELE &tsele
   ENDIF
RETURN(ret)

 }
         {    fin_oficial[1] = tbanco)
      fin_oficial[2] = BA->CONTAB)
      fin_oficial[3] := PLA->DESC2)
       contas_fin[1] := tbanco
       contas_fin[2] := DESC2
   }


function TFrmBalanco.Anti_Verifique(tconta: string;
  data1, data2, ult_data_bal: TDate): TobjSoma;
var
  campo1, campo2: TList;
  oMark: TMark;
  odata: TDataCompara;
  Listdata1, Listdata2: TList;
  num1, num2: integer;
begin
  result := TobjSoma.Create;
  // Rotina p/ debitos
  adoMovFIn.Filter := '(DEBITO = ' + QuotedStr(tconta) + ') and (DATA >= #' +
    FormatDateTime('dd/mm/yyyy', data1) + '#) ';
  adoMovFIn.Filtered := true;
  adoMovFIn.Sort := 'DATA,DOC';

  { campo1 := Tlist.Create;
    campo2 := Tlist.Create;
    ListData1 := Tlist.Create;
    ListData2 := Tlist.Create;
  }
  while not(adoMovFIn.eof) and (adoMovFIn.FieldbyName('DATA').AsDateTime <=
    data2) AND (tconta = adoMovFIn.FieldbyName('DEBITO').asString) do
  begin
    if Check_Conta(adoMovFIn.FieldbyName('CREDITO').asString) then
    begin
      result.val2 := result.val2 + adoMovFIn.FieldbyName('VALOR').asFloat;
      result.val1 := result.val1 - adoMovFIn.FieldbyName('VALOR').asFloat;
      { oMark := TMark.Create;
        oMark.oMark := adoMovFin.GetBookmark;
        campo1.Add(oMark);
        oData := TDataCompara.Create;
        oData.odata := adoMovFIn.FieldbyName('DATA').AsDateTime;
        ListData1.Add(oData); }
    end;
    adoMovFIn.Next;
  end;

  while not(adoMovFIn.eof) and (adoMovFIn.FieldbyName('DATA').AsDateTime <
    ult_data_bal) AND (tconta = adoMovFIn.FieldbyName('DEBITO').asString) do
  begin
    if Check_Conta(adoMovFIn.FieldbyName('CREDITO').asString) then
      result.val1 := result.val1 - adoMovFIn.FieldbyName('VALOR').asFloat;
    adoMovFIn.Next;
  end;

  adoMovFIn.Filter := '(CREDITO = ' + QuotedStr(tconta) + ') and (DATA >= #' +
    FormatDateTime('dd/mm/yyyy', ult_data_bal) + '#) ';
  adoMovFIn.Filtered := true;
  adoMovFIn.Sort := 'DATA';

  while not(adoMovFIn.eof) and (adoMovFIn.FieldbyName('DATA').AsDateTime <=
    data2) AND (tconta = adoMovFIn.FieldbyName('CREDITO').asString) do
  begin
    if Check_Conta(adoMovFIn.FieldbyName('DEBITO').asString) then
    begin
      result.val3 := result.val3 + adoMovFIn.FieldbyName('VALOR').asFloat;
      result.val1 := result.val1 + adoMovFIn.FieldbyName('VALOR').asFloat;
      { oMark := TMark.Create;
        oMark.oMark := adoMovFin.GetBookmark;
        campo2.Add(oMark);
        oData := TDataCompara.Create;
        oData.odata := adoMovFIn.FieldbyName('DATA').AsDateTime;
        ListData2.Add(oData) }
    end;
    adoMovFIn.Next;
  end;

  while not(adoMovFIn.eof) and (adoMovFIn.FieldbyName('DATA').AsDateTime <
    ult_data_bal) AND (tconta = adoMovFIn.FieldbyName('CREDITO').asString) do
  begin
    if Check_Conta(adoMovFIn.FieldbyName('DEBITO').asString) then
      result.val1 := result.val1 + adoMovFIn.FieldbyName('VALOR').asFloat;
    adoMovFIn.Next;
  end;

end;

function TFrmBalanco.Verifique_Sdos(tconta: string;
  data1, data2, ult_data_bal: TDate): TobjSoma;
var
  campo1, campo2: TList;
  oMark: TMark;
  odata: TDataCompara;
  Listdata1, Listdata2: TList;
  num1, num2: integer;
begin
  result := TobjSoma.Create;

  // Rotina p/ debitos
  adoMovFIn.Filter := '(DEBITO = ' + QuotedStr(tconta) + ') and (DATA >= #' +
    FormatDateTime('dd/mm/yyyy', ult_data_bal) + '#) ';
  adoMovFIn.Filtered := true;
  adoMovFIn.Sort := 'DATA';

  { campo1 := Tlist.Create;
    campo2 := Tlist.Create;
    ListData1 := Tlist.Create;
    ListData2 := Tlist.Create; }
  while not(adoMovFIn.eof) and (adoMovFIn.FieldbyName('DATA').AsDateTime <
    data1) AND (tconta = adoMovFIn.FieldbyName('DEBITO').asString) do
  begin
    if Check_Conta(adoMovFIn.FieldbyName('CREDITO').asString) then
      result.val1 := result.val1 + adoMovFIn.FieldbyName('VALOR').asFloat;
    adoMovFIn.Next;
  end;

  while not(adoMovFIn.eof) and (adoMovFIn.FieldbyName('DATA').AsDateTime <=
    data2) AND (tconta = adoMovFIn.FieldbyName('DEBITO').asString) do
  begin
    if Check_Conta(adoMovFIn.FieldbyName('CREDITO').asString) then
    begin
      result.val2 := result.val2 + adoMovFIn.FieldbyName('VALOR').asFloat;
      { oMark := TMark.Create;
        oMark.oMark := adoMovFin.GetBookmark;
        campo1.Add(oMark);
        oData := TDataCompara.Create;
        oData.odata := adoMovFIn.FieldbyName('DATA').AsDateTime;
        ListData1.Add(oData); }
    end;
    adoMovFIn.Next;
  end;

  adoMovFIn.Filter := '(CREDITO = ' + QuotedStr(tconta) + ') and (DATA >= #' +
    FormatDateTime('dd/mm/yyyy', ult_data_bal) + '#) ';
  adoMovFIn.Filtered := true;
  adoMovFIn.Sort := 'DATA';
  while not(adoMovFIn.eof) and (adoMovFIn.FieldbyName('DATA').AsDateTime <
    data1) AND (tconta = adoMovFIn.FieldbyName('CREDITO').asString) do
  begin
    if Check_Conta(adoMovFIn.FieldbyName('DEBITO').asString) then
      result.val1 := result.val1 - adoMovFIn.FieldbyName('VALOR').asFloat;
    adoMovFIn.Next;
  end;

  while not(adoMovFIn.eof) and (adoMovFIn.FieldbyName('DATA').AsDateTime <=
    data2) AND (tconta = adoMovFIn.FieldbyName('CREDITO').asString) do
  begin
    if Check_Conta(adoMovFIn.FieldbyName('DEBITO').asString) then
    begin
      result.val3 := result.val3 + adoMovFIn.FieldbyName('VALOR').asFloat;
      { oMark := TMark.Create;
        oMark.oMark := adoMovFin.GetBookmark;
        campo2.Add(oMark);
        oData := TDataCompara.Create;
        oData.odata := adoMovFIn.FieldbyName('DATA').AsDateTime;
        ListData2.Add(oData) }
    end;
    adoMovFIn.Next;
  end;

  { if (campo1.Count > 0) and (campo2.Count > 0) then
    begin
    num1 := 0;//Campo1.Count-1;
    num2 := 0;//Campo2.Count-1;
    while (num1 < Campo1.Count) and (num2 < Campo2.Count) do
    begin


    end;

    end;
    {

    SET SOFTSEEK OFF
    SELE &tsele
    SET ORDER TO 1
    IF !EMPTY(campo1) .AND. !EMPTY(campo2)

    ///// inicio rotina de memo - Balance line entre deb e cre
    max1 := LEN(campo1)/4
    max2 := LEN(campo2)/4
    IF max1 < 4000 .AND. max2 < 4000
    DO WHILE (num1 <= max1) .AND. (num2 <= max2)
    IF v_data2[num2] < v_data1[num1]
    campo += SUBS(campo2,(num2* 4)-3,4)
    num2++
    ELSE
    campo += SUBS(campo1,(num1* 4)-3,4)
    num1++
    ENDIF
    ENDDO
    IF num1 <= max1
    FOR i = num1 TO max1
    campo += SUBS(campo1,(i* 4)-3,4)
    NEXT
    ELSEIF num2 <= max2
    FOR i = num2 TO max2
    campo += SUBS(campo2,(i* 4)-3,4)
    NEXT
    ENDIF
    ENDIF
    //////////// fim da rotina de memo //////
    ELSEIF !EMPTY(campo1)
    campo := campo1
    ELSEIF !EMPTY(campo2)
    campo := campo2
    ENDIF

    IF !EMPTY(campo)
    IF LEN(tbuffer) + LEN(campo) > 65000
    tarq := "ind"+STR(Nind,1)
    MEMOWRIT(tarq,tbuffer)
    tbuffer := ""
    Nind++
    ENDIF
    tarq := "ind"+STR(Nind,1)
    DO WHILE !PLA->(RLOCK()); ENDDO
    PLA->INDICE := tarq + STR(LEN(tbuffer)+1,5) + STR(LEN(campo),5)
    UNLOCK
    tbuffer += campo
    ENDIF
    RETURN( ACLONE(vet) )
  }
end;

end.

{
  #define LI_SEPH CHR(196)
  #define LI_SEPV CHR(179)

  #include "INKEY.ch"
  #include "GetExit.ch"


  #include "\nclass\Class.ch"
  #include "\nclass\FilClass.ch"
  #include "\nclass\LinClass.ch"
  #include "\nclass\ArqClass.ch"
  #include "\nclass\BroClass.ch"
  #include "\nclass\TekClass.ch"
  #include "\nclass\ImpClass.ch"
  #include "\nclass\PrmClass.ch"
  #include "\nclass\EdiClass.ch"
  #include "NumArq.Ch"



  FUNCTION Cx_balanc()
  LOCAL ofil, oArq, oBro, oImp , cores_filtro, oPrm
  LOCAL  tsele := SELECT(), nreg := RECNO(), firma
  .Arquivos[_PLACON]:Inicia_Arq()
  SEEK "00000000"
  IF !EOF()
  firma := DESCRICAO
  ENDIF
  SELE &tsele
  IF !EMPTY(nreg)
  GOTO nreg
  ENDIF
  IF ISCOLOR()
  cores_filtro := "N/BG,R/BG,B/W,R/W"
  ELSE
  cores_filtro := "N+/W,W+/N,N/N,N/N"
  ENDIF


  ofil := FiltNew({10,20,20,75 } , cores_filtro,
{ |ofil|Ajude_Dbf(ofil) } ,; NIL, { |oFil|Abert(oFil) } , ).oFil: oArq :=
  _PLACON.Arquivos[_PLACON]: Inicia_Arq()

// marg_esq, max_lin, Sep_Lin ,titulos
  oImp := ImpNew(0, 60, LI_SEPH, { |ofil|func_titulos(ofil,firma) } ,
{ |primeira_vez|quebra_linha(primeira_vez) } ).oImp: Impressora := NIL
// este comando eh usado p/ habilitar o sistema a pedir a escolha de uma das impressora
  .oImp: Marg_Esq := 4. oFil: AddImp(oImp)

  Cria_Linhas(oFil)

  Cria_Brow(oFil).oFil: partida()SELE &tsele IF ! EMPTY(nreg) GOTO nreg ENDIF

  RETURN(NIL)

  STATIC FUNCTION quebra_Linha(primeira_vez)LOCAL ret :=
  .F.STATIC que_bra IF primeira_vez que_bra := SUBS(numconta, 1,
  1)ret := .T.ENDIF IF que_bra <> SUBS(numconta, 1, 1)que_bra := SUBS(numconta,
  1, 1)ret := .T.ENDIF RETURN(ret)

  * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * *
  * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * *
  * * * * * Edicao do Filtro com os Campos DE SELECAO * * * * * * * * * * * * *
  * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * *
  * * * * * * * * * * * * * * * * * * * * * * * * * * *

  STATIC FUNCTION Cria_Linhas(oFil)LOCAL olinha, GetLin := { ], oPrm
  // 1. Linha

  GetLin := {]
  // 1.Coluna
  AADD(GetLin,GetNew())
  GetLin[1]:block := { |valor|IF( PCOUNT() >0 ,;
  .ofil:var[1,1] := valor,.ofil:var[1,1] ) ]


  GetLin[1]:postblock := {||Seta_Periodo(oFil) ]

  // 2.Coluna
  AADD(GetLin,GetNew())
  GetLin[2]:block := { |valor|IF( PCOUNT() >0 ,;
  .ofil:var[1,2] := valor,.ofil:var[1,2] ) ]


  GetLin[2]:postblock := {||Seta_2Periodo(oFil)]


  olinha := LinNew("~Periodo.......:",{DATE(),CTOD("  /  /  ")],GetLin,;
  {||.T.],;
  {|ofil|IIF(EMPTY(.ofil:var[1,1]),.F.,.T.)] )
  .ofil:AddLin(olinha)
  // 2.Linha    ** Pesquisa Documento
  GetLin := {]
  AADD(GetLin,GetNew())
  GetLin[1]:block := { |valor|IF( PCOUNT() >0 ,;
  .ofil:var[2,1] := valor,.ofil:var[2,1] ) ]

  GetLin[1]:picture := "@!"
  // um leitor diferente quando o campo for caractere
  GetLin[1]:reader := { |x| leitor(x) ]


  olinha := LinNew("~Grupo Contas..:","", GetLin,;
  {|ofil| Sele_Balanco(oFil)] ,;
  {|ofil|IIF(!EMPTY(.ofil:var[2,1]),.T.,.T.)] )

  .ofil:AddLin(olinha)

  //3.Linha
  GetLin := {]
  // 1.Coluna
  AADD(GetLin,GetNew())

  GetLin[1]:block := { |valor|IF( PCOUNT() >0 ,;
  .ofil:var[3,1] := valor,.ofil:var[3,1] ) ]

  GetLin[1]:picture := "!"

  *** UM oBjeto Prompt sera guardado no Cargo , o Reader (Edita_Prompt)
  *** Fara que este Objeto _get atue como a Pesquisa Prompt

  oPrm := PrmNew( {"5","4"], ;  // prm_VAR (variaveis)
  {] ,;  // janela
  .T.  ) // indica Vertical e Horizontal(.F.)

  ** quando houver necessidade de Mensagem
  .oPrm:Prm_Msg :=   { {"Balanco Analitico",; // prm_MSG, formado de
  "Balanco Sintetico 4.Grau"], ; // e {ln,col,cor]
  { 20, 20+16 , "B+/W"]            ]


  *** poe Objeto/Prompt no Cargo, e Reader adequado
  GetLin[1]:Cargo := oPrm
  GetLin[1]:reader := { |oGet| Edita_Prompt(oGet) ]




  olinha := LinNew("~Grau Balanco..:",{"5"], GetLin,;
  {||Selecao_grau(.oFil:var[3,1])] ,;
  {|ofil|IIF(!EMPTY(.ofil:var[3,1]),.T.,.F.)] )

  .ofil:AddLin(olinha)
  //4.Linha
  GetLin := {]
  // 1.Coluna
  AADD(GetLin,GetNew())

  GetLin[1]:block := { |valor|IF( PCOUNT() >0 ,;
  .ofil:var[4,1] := valor,.ofil:var[4,1] ) ]

  GetLin[1]:picture := "9999"


  olinha := LinNew("~Ult.Pagina....:",{0], GetLin,;
  {||.T.] ,;
  {||.T.] )

  .ofil:AddLin(olinha)

  GetLin := {]
  // 1.Coluna
  AADD(GetLin,GetNew())

  GetLin[1]:block := { |valor|IF( PCOUNT() >0 ,;
  .ofil:var[5,1] := valor,.ofil:var[5,1] ) ]

  GetLin[1]:picture := "!"

  *** UM oBjeto Prompt sera guardado no Cargo , o Reader (Edita_Prompt)
  *** Fara que este Objeto _get atue como a Pesquisa Prompt

  oPrm := PrmNew( {"*","A"], ;  // prm_VAR (variaveis)
  {] ,;  // janela
  .T.  ) // indica Vertical e Horizontal(.F.)

  ** quando houver necessidade de Mensagem
  .oPrm:Prm_Msg :=   { {"Normal    ",; // prm_MSG, formado de
  "Anti_Balanco"], ; // e {ln,col,cor]
  { 20, 20+16 , "B+/W"]            ]


  *** poe Objeto/Prompt no Cargo, e Reader adequado
  GetLin[1]:Cargo := oPrm
  GetLin[1]:reader := { |oGet| Edita_Prompt(oGet) ]




  olinha := LinNew("~Grau Balanco..:",{"*"], GetLin,;
  {||.T.] ,;
  {|ofil|IIF(!EMPTY(.ofil:var[5,1]),.T.,.F.)] )

  .ofil:AddLin(olinha)


  RETURN(NIL)

  STATIC FUNCTION Ajude_Dbf(ofil)
  LOCAL   i := 1, tarq
  LOCAL   Sinal_Verde := .T.
  PUBLIC  Mat_Sint := {  {], {], {]  ]
  PUBLIC  Grupo_Balanco := ""
  PUBLIC  NInd := 1
  PUBLIC tbuffer := ""
  /* Erase os possiveis arquivos provisorios auxiliares do RAzao */
  FOR i = 1 TO 9
  tarq := "ind"+STR(i,1)
  IF FILE(tarq)
  ERASE &tarq
  ELSE
  EXIT
  ENDIF
  NEXT
  IF !EMPTY(.ofil:var[2,1])
  Grupo_Balanco :=  .ofil:var[2,1]
  SET ORDER TO 1
  SEEK ALLTRIM(.ofil:var[2,1])
  .ofil:fim_jet := {|ofil|Fim_Rotina(oFil,Sinal_Verde) ]
  IF .oFil:Var[5,1] == "*"
  IF DATA >= .oFil:var[1,1]
  sinal_verde := .F.
  ENDIF
  ELSE
  IF DATA <= .oFil:var[1,2]   //mudei 12.94
  sinal_verde := .F.
  ENDIF
  ENDIF
  ELSE
  SET ORDER TO 1
  GOTO TOP
  SKIP
  IF .oFil:Var[5,1] == "*"
  IF DATA >= .oFil:var[1,1]
  sinal_verde := .F.
  ENDIF
  ELSE
  IF DATA <= .oFil:var[1,2]   //mudei 12.94
  sinal_verde := .F.
  ENDIF
  ENDIF
  Grupo_Balanco := SUBS(NUMCONTA,1,1)
  .ofil:fim_jet := {|ofil|Fim_Rotina(oFil,Sinal_verde) ]
  ENDIF
  RETURN NIL


  STATIC FUNCTION Fim_Rotina(oFil,Sinal_verde)
  LOCAL ret := .T.
  DO CASE
  CASE !Sinal_Verde
  ret := .F.
  CASE (EMPTY(.oFIl:var[2,1]) .AND. EOF())  .OR. (INKEY() = 27)
  Descarrega_Totais(oFil)
  Mat_Sint := { {], {], {] ,{] ]
  ret := .F.
  CASE !EMPTY(.oFil:var[2,1]) .AND. ( ( SUBS(NUMCONTA,1,LEN(ALLTRIM(.ofil:var[2,1]))) ;
  <> ALLTRIM(.ofil:var[2,1]) ) .OR. EOF() )
  Descarrega_Totais(oFil)
  Mat_Sint := { {], {], {] ]
  ret := .F.
  ENDCASE
  IF !ret
  IF !EMPTY(tbuffer)
  MEMOWRIT("ind"+STR(Nind,1),tbuffer)
  ENDIF
  RELEASE Grupo_Balanco
  RELEASE Mat_Sint
  RELEASE Nind
  RELEASE tbuffer
  ENDIF

  RETURN(ret)

  STATIC FUNCTION Selecao_Grau(grau)
  IF grau == "5"
  RETURN(.T.)
  ENDIF
  IF grau = "4" .AND.  SUBS(NUMCONTA,6,3) <> "000"
  RETURN(.F.)
  ENDIF
  RETURN(.T.)




  FUNCTION Sele_Balanco(oFil)
  LOCAL tconta, vet := { 0, 0 ,0 ], nreg, i, mat_cop
  /* Verifica a data da ultima atualizacao do Balanco. Isto para cada registro*/
  /* Se a data da ultima atualizacao for menor
  que a data1 do periodo. OK. Realize oPeracao.
  Caso Contrario, avise: Dados de Balanco ja atualizados,e,encerre*/

  DO WHILE !RLOCK(); ENDDO
  FIELD->VAL1 := 0
  FIELD->VAL2 := 0
  FIELD->VAL3 := 0
  FIELD->INDICE := ""
  UNLOCK

  IF Grupo_Balanco <> SUBS(NUMCONTA,1,LEN(Grupo_Balanco))
  Grupo_Balanco := SUBS(NUMCONTA,1,LEN(Grupo_Balanco))
  Descarrega_Totais(oFil)
  Mat_Sint := { {], {], {] ]
  ENDIF
  IF inkey() == 27
  KEYBOARD(CHR(27))
  RETURN(.F.)
  ENDIF
  IF SUBS(NUMCONTA,6,3) == "000"
  DO CASE
  CASE SUBS(NUMCONTA,2,7) = "0000000"
  AADD(Mat_Sint[2], SUBS(NUMCONTA,1,1) )
  CASE SUBS(NUMCONTA,3,6) = "000000"
  AADD(Mat_Sint[2], SUBS(NUMCONTA,1,2) )
  CASE SUBS(NUMCONTA,4,5) = "00000"
  AADD(Mat_Sint[2], SUBS(NUMCONTA,1,3) )
  OTHERWISE
  AADD(Mat_Sint[2], SUBS(NUMCONTA,1,5) )
  ENDCASE
  AADD(Mat_Sint[1],  RECNO()  )  // posicao ocupada no buffer
  AADD(Mat_Sint[3], { 0 , 0 , 0 ] )
  // poderia colocar estas contas sinteticas num buffer de espera, para verificar se terao lancamentos no periodo
  RETURN(.T.)
  ENDIF
  /* Pesquisa se Numconta eh uma conta financeira oficial */
  /* Portanto, DA PRIORIDADE a CONTA FINANCEIRA PELO NUMERO DELA */
  tconta := ASCAN(Fin_Oficial[2],NUMCONTA)
  IF tconta # 0
  tconta := Fin_Oficial[1,tconta] + SPACE(23)  // pega o mnemonico correspondente
  ELSE
  tconta := DESC2
  ENDIF
  IF EMPTY(tconta)
  IF !EMPTY(SDO) // So opera o saldo, quando a conta nao existe no desc2.
  mat_cop := {{],{],{]]
  FOR i = 1 TO LEN(Mat_Sint[2])
  IF Mat_Sint[2,i] == SUBS(NUMCONTA,1,LEN(Mat_Sint[2,i]))
  Mat_Sint[3,i,1] += SDO
  AADD(mat_cop[1], Mat_Sint[1,i] )
  AADD(mat_cop[2], Mat_Sint[2,i] )
  AADD(mat_cop[3], ACLONE(Mat_Sint[3,i]) )
  ELSE
  IF EMPTY(Mat_Sint[3,i,1]) .AND. EMPTY(Mat_Sint[3,i,2]) .AND. ;
  EMPTY(Mat_Sint[3,i,3])
  // Retire do .obro:buffer os registro que nao tiveram saldo
  ..oFil:Brow[1]:buffer := Deleta_Buffer(..oFil:Brow[1]:buffer,;
  L2BIN(Mat_Sint[1,i])    )
  ELSE
  nreg := RECNO()
  GOTO Mat_Sint[1,i]
  DO WHILE !RLOCK(); ENDDO
  FIELD->VAL1 += Mat_Sint[3,i,1]
  FIELD->VAL2 += Mat_Sint[3,i,2]
  FIELD->VAL3 += Mat_Sint[3,i,3]
  UNLOCK
  GOTO nreg
  ENDIF
  ENDIF
  NEXT
  DO WHILE !RLOCK(); ENDDO
  FIELD->VAL1 := SDO
  UNLOCK
  Mat_Sint := ACLONE(Mat_cop)
  Mat_Cop := {]
  RETURN(.T.)
  ENDIF
  RETURN(.F.)
  ENDIF
  IF .oFil:Var[5,1] == "*"
  vet := Verifique_Sdos(tconta, .ofil:var[1,1], ;
  IIF(EMPTY(.ofil:var[1,2]),.oFil:var[1,1],.oFil:var[1,2]) ,DATA+1)
  ELSE
  vet := Anti_Verifique(tconta, .ofil:var[1,1], ;
  IIF(EMPTY(.ofil:var[1,2]),.oFil:var[1,1],.oFil:var[1,2]) ,DATA+1)
  ENDIF
  IF EMPTY(vet[1]) .AND. EMPTY(vet[2]) .AND. EMPTY(vet[3]) .AND. EMPTY(SDO)
  RETURN(.F.)
  ENDIF

  vet[1] += SDO
  DO WHILE !RLOCK(); ENDDO
  FIELD->VAL1 := vet[1]
  FIELD->VAL2 := vet[2]
  FIELD->VAL3 := vet[3]
  UNLOCK
  mat_cop := {{],{],{]]
  FOR i = 1 TO LEN(Mat_Sint[2])
  IF Mat_Sint[2,i] == SUBS(NUMCONTA,1,LEN(Mat_Sint[2,i]))
  Mat_Sint[3,i,1] += vet[1]
  Mat_Sint[3,i,2] += vet[2]
  Mat_Sint[3,i,3] += vet[3]
  AADD(mat_cop[1], Mat_Sint[1,i] )
  AADD(mat_cop[2], Mat_Sint[2,i] )
  AADD(mat_cop[3], ACLONE(Mat_Sint[3,i]) )
  ELSE
  IF EMPTY(Mat_Sint[3,i,1]) .AND. EMPTY(Mat_Sint[3,i,2]) .AND. ;
  EMPTY(Mat_Sint[3,i,3])
  // Retire do .obro:buffer os registro que nao tiveram saldo
  ..oFil:Brow[1]:buffer := Deleta_Buffer(..oFil:Brow[1]:buffer,;
  L2BIN(Mat_Sint[1,i])    )
  ELSE
  nreg := RECNO()
  GOTO Mat_Sint[1,i]
  DO WHILE !RLOCK(); ENDDO
  FIELD->VAL1 += Mat_Sint[3,i,1]
  FIELD->VAL2 += Mat_Sint[3,i,2]
  FIELD->VAL3 += Mat_Sint[3,i,3]
  UNLOCK
  GOTO nreg
  ENDIF
  ENDIF
  NEXT
  Mat_Sint := ACLONE(Mat_cop)
  Mat_Cop := {]
  RETURN(.T.)


  STATIC FUNCTION Descarrega_Totais(oFil)
  LOCAL i , nreg
  FOR i = 1 TO LEN(Mat_Sint[1])
  IF EMPTY(Mat_Sint[3,i,1]) .AND. EMPTY(Mat_Sint[3,i,2]) .AND. ;
  EMPTY(Mat_Sint[3,i,3])
  // Retire do .obro:buffer os registro que nao tiveram saldo
  ..oFil:Brow[1]:buffer := Deleta_Buffer(..oFil:Brow[1]:buffer,;
  L2BIN(Mat_Sint[1,i])  )
  ELSE
  nreg := RECNO()
  GOTO Mat_Sint[1,i]
  DO WHILE !RLOCK(); ENDDO
  FIELD->VAL1 += Mat_Sint[3,i,1]
  FIELD->VAL2 += Mat_Sint[3,i,2]
  FIELD->VAL3 += Mat_Sint[3,i,3]
  UNLOCK
  GOTO nreg
  ENDIF
  NEXT

  RETURN NIL



  STATIC FUNCTION Verifique_Sdos(tconta,data1,data2,ult_data_bal)
  LOCAL  tsele
  LOCAL  vet := { 0.00 , 0.00 , 0.00 ]
  LOCAL campo1:= "", campo2 :="", v_data1 := {], v_data2 := {]
  LOCAL  num1 := 1 , num2 := 1, campo := ""
  LOCAL  max1 , max2, i
  LOCAL tarq                      //, tbuffer

  tsele := SELECT()
  .Arquivos[_MOVFIN]:Inicia_Arq()
  // Rotina p/ debitos
  SET ORDER TO 2
  SET SOFTSEEK ON
  SEEK tconta + DTOS(ult_data_bal)

  DO WHILE !EOF() .AND. (DATA < data1) .AND. (tconta == DEBITO)
  IF check_conta(CREDITO)
  vet[1] += VALOR
  ENDIF
  SKIP
  ENDDO
  DO WHILE !EOF() .AND. (DATA <= data2)  .AND. (tconta == DEBITO)
  IF check_conta(CREDITO)
  vet[2] += VALOR
  campo1 +=  L2BIN( RECNO() )
  AADD(v_data1,DATA)
  ENDIF
  SKIP
  ENDDO

  SET ORDER TO 3
  SEEK tconta + DTOS(ult_data_bal)
  DO WHILE !EOF() .AND. (DATA < data1) .AND. (tconta == CREDITO)
  IF check_conta(DEBITO)
  vet[1] -= VALOR
  ENDIF
  SKIP
  ENDDO
  DO WHILE !EOF() .AND. (DATA <= data2) .AND. (tconta == CREDITO)
  IF check_conta(DEBITO)
  vet[3] += VALOR
  campo2 +=  L2BIN( RECNO() )

  IF LEN(v_data2) < 4000
  AADD(v_data2,DATA)       // existe um internal error que esta instrucao provoca.Pesquisar (25/03/94)
  // Disp_Msg("Chegou a 4000",20)
  ENDIF
  ENDIF
  SKIP
  ENDDO

  SET SOFTSEEK OFF
  SELE &tsele
  SET ORDER TO 1
  IF !EMPTY(campo1) .AND. !EMPTY(campo2)

  ///// inicio rotina de memo - Balance line entre deb e cre
  max1 := LEN(campo1)/4
  max2 := LEN(campo2)/4
  IF max1 < 4000 .AND. max2 < 4000
  DO WHILE (num1 <= max1) .AND. (num2 <= max2)
  IF v_data2[num2] < v_data1[num1]
  campo += SUBS(campo2,(num2* 4)-3,4)
  num2++
  ELSE
  campo += SUBS(campo1,(num1* 4)-3,4)
  num1++
  ENDIF
  ENDDO
  IF num1 <= max1
  FOR i = num1 TO max1
  campo += SUBS(campo1,(i* 4)-3,4)
  NEXT
  ELSEIF num2 <= max2
  FOR i = num2 TO max2
  campo += SUBS(campo2,(i* 4)-3,4)
  NEXT
  ENDIF
  ENDIF
  //////////// fim da rotina de memo //////
  ELSEIF !EMPTY(campo1)
  campo := campo1
  ELSEIF !EMPTY(campo2)
  campo := campo2
  ENDIF
  IF !EMPTY(campo)
  IF LEN(tbuffer) + LEN(campo) > 65000
  tarq := "ind"+STR(Nind,1)
  MEMOWRIT(tarq,tbuffer)
  tbuffer := ""
  Nind++
  ENDIF
  tarq := "ind"+STR(Nind,1)
  DO WHILE !PLA->(RLOCK()); ENDDO
  PLA->INDICE := tarq + STR(LEN(tbuffer)+1,5) + STR(LEN(campo),5)
  UNLOCK
  tbuffer += campo
  ENDIF
  RETURN( ACLONE(vet) )

  STATIC FUNCTION Anti_Verifique(tconta,data1,data2,ult_data_bal)
  LOCAL  tsele
  LOCAL  vet := { 0.00 , 0.00 , 0.00 ]
  LOCAL campo1:= "", campo2 :="", v_data1 := {], v_data2 := {]
  LOCAL  num1 := 1 , num2 := 1, campo := ""
  LOCAL  max1 , max2, i
  LOCAL tarq                      //, tbuffer

  tsele := SELECT()
  .Arquivos[_MOVFIN]:Inicia_Arq()
  // Rotina p/ debitos
  SET ORDER TO 2
  SET SOFTSEEK ON
  SEEK tconta + DTOS(data1)
  DO WHILE !EOF() .AND. (DATA <= data2)  .AND. (tconta == DEBITO)
  IF check_conta(CREDITO)
  vet[2] += VALOR
  vet[1] -= VALOR
  campo1 +=  L2BIN( RECNO() )
  AADD(v_data1,DATA)
  ENDIF
  SKIP
  ENDDO
  DO WHILE !EOF() .AND. (DATA < ult_data_bal) .AND. (tconta == DEBITO)
  IF check_conta(CREDITO)
  vet[1] -= VALOR
  ENDIF
  SKIP
  ENDDO

  SET ORDER TO 3
  SEEK tconta + DTOS(data1)
  DO WHILE !EOF() .AND. (DATA <= data2) .AND. (tconta == CREDITO)
  IF check_conta(DEBITO)
  vet[3] += VALOR
  vet[1] += VALOR
  campo2 +=  L2BIN( RECNO() )
  AADD(v_data2,DATA)                // existe um internal error que esta instrucao provoca.Pesquisar (25/03/94)
  ENDIF
  SKIP
  ENDDO
  DO WHILE !EOF() .AND. (DATA < ult_data_bal) .AND. (tconta == CREDITO)
  IF check_conta(DEBITO)
  vet[1] += VALOR
  ENDIF
  SKIP
  ENDDO


  SET SOFTSEEK OFF
  SELE &tsele
  SET ORDER TO 1
  IF !EMPTY(campo1) .AND. !EMPTY(campo2)

  ///// inicio rotina de memo - Balance line entre deb e cre
  max1 := LEN(campo1)/4
  max2 := LEN(campo2)/4
  DO WHILE (num1 <= max1) .AND. (num2 <= max2)
  IF v_data2[num2] < v_data1[num1]
  campo += SUBS(campo2,(num2* 4)-3,4)
  num2++
  ELSE
  campo += SUBS(campo1,(num1* 4)-3,4)
  num1++
  ENDIF
  ENDDO
  IF num1 <= max1
  FOR i = num1 TO max1
  campo += SUBS(campo1,(i* 4)-3,4)
  NEXT
  ELSEIF num2 <= max2
  FOR i = num2 TO max2
  campo += SUBS(campo2,(i* 4)-3,4)
  NEXT
  ENDIF
  //////////// fim da rotina de memo //////
  ELSEIF !EMPTY(campo1)
  campo := campo1
  ELSEIF !EMPTY(campo2)
  campo := campo2
  ENDIF

  IF !EMPTY(campo)
  IF LEN(tbuffer) + LEN(campo) > 65000
  tarq := "ind"+STR(Nind,1)
  MEMOWRIT(tarq,tbuffer)
  tbuffer := ""
  Nind++
  ENDIF
  tarq := "ind"+STR(Nind,1)
  DO WHILE !PLA->(RLOCK()); ENDDO
  PLA->INDICE := tarq + STR(LEN(tbuffer)+1,5) + STR(LEN(campo),5)
  UNLOCK
  tbuffer += campo
  ENDIF
  RETURN( ACLONE(vet) )













  FUNCTION check_conta(campodbf)
  LOCAL ret := .F. , tsele, nreg, torder2
  IF EMPTY(campodbf)
  RETURN(.T.)
  ENDIF
  /* Verifica se Registro eh do tipo financeiro */
  IF ASCAN(Fin_Oficial[1],ALLTRIM(campodbf)) # 0
  ret := .T.
  ELSEIF ASCAN(Contas_Fin[1],ALLTRIM(campodbf)) == 0 // nao eh conta financeira
  tsele := SELECT()
  .Arquivos[_PLACON]:Inicia_Arq()
  nreg := RECNO()
  torder2 := INDEXORD()
  SET ORDER TO 2
  SEEK campodbf
  IF !EOF()
  IF SUBS(NUMCONTA,6,3) <> "000"
  ret := .T.
  ENDIF
  ENDIF
  GOTO nreg
  SET ORDER TO torder2
  SELE &tsele
  ENDIF
  RETURN(ret)

  STATIC FUNCTION Deleta_Buffer(buffer,reg)
  LOCAL tcampo := "", i
  FOR i = 1 TO LEN(buffer)/4
  IF SUBS(buffer,(i*4)-3,4) <> reg
  tcampo +=  SUBS(buffer,(i*4)-3,4)
  ENDIF
  NEXT
  RETURN(tcampo)

  *******************************************************************************
  ***********  Criacao do Tbrowse_Especial com Filtro e Campo de Edicao e
  ***********  Totalizacao Automatica.
  *******************************************************************************


  STATIC FUNCTION Cria_Brow(oFil)

  LOCAL  oBro, oTek, i


  oBro := BroNew( , {03,,18,], "B/W,W+/B" )
  /*
  nome
  cab
  pict
  colPos      vetor c/ posicoes das colunas que serao totalizadas
  */
  .oBro:Bro_Nome := {{||Descricao(oFil)],"VAL1","VAL2","VAL3",{||VAL1+VAL2-VAL3] ]
  .oBro:Bro_Pict := { "@!",;
  "@E 9999999,999,999.99", "@E 999999,999,999.99","@E 999999,999,999.99",;
  "@E 9999999,999,999.99"]
  .oBro:Bro_Cab  := {"Descricao  ", "     Sdo Anterior", "          Debito" ,;
  "         Credito",   "         Sdo Atual"]

  .oBro:Cria_Obj()
  .oBro:Alinha_Brow()
  .oBro:Bro_Obj:Freeze := 1
  ***
  ***      Para a Edicao Do Browse Especial
  ***

  // Teclas Especiais e Comuns
  otek := TekNew( ,,,,,)

  .otek:tek_divs :=  {  { K_F4 ,K_F5, K_F6, K_F8 ,K_F7,K_F9    ] ,; //vetor c/ teclas
  { {|| Razao()] ,{|| Raz_Ger(.oFil:var[1,1],.oFil:var[1,2])], {|| Absorcao_Custo(" ")],;
  {|| Atualiz_Pla(oFil)] , {||AProp_Custo(.oFil:var[1,1],.oFil:var[1,2],.oFil:var[2,1])],;
  {||Encerra_balanco(oFil)],;
  ]     ] // vetor com blocos correspondentes aas teclas



  .obro:bro_tek := otek

  .oFil:AddBro(oBro)

  RETURN(NIL)


  STATIC FUNCTION Descricao(oFil)
  LOCAL n, n1
  n := IIF(.oFil:var[3,1] == "5",50,40)
  n1 := IIF(.oFil:var[3,1] == "5",13,4)
  lit := SPACE(n)

  DO CASE
  CASE SUBS(NUMCONTA,6,3) <> "000"
  lit := TRANSFORM(NUMCONTA,"@R X.X.X.XX.XXX") + " " + SUBS(DESCRICAO,1,n - n1)
  CASE SUBS(NUMCONTA,4,2) <> "00"
  lit := IIF(.oFil:var[3,1] == "5",TRANSFORM(SUBS(NUMCONTA,1,5),"@R X.X.X.XX"),SPACE(4));
  + " " + SUBS(DESCRICAO,1,n - n1)
  CASE SUBS(NUMCONTA,3,1) <> "0"
  lit := IIF(.oFil:var[3,1] == "5",TRANSFORM(SUBS(NUMCONTA,1,3),"@R X.X.X"),"   ");
  + " " + SUBS(DESCRICAO,1,n - n1)
  CASE SUBS(NUMCONTA,2,1) <> "0"
  lit := IIF(.oFil:var[3,1] == "5",TRANSFORM(SUBS(NUMCONTA,1,2),"@R X.X")," ");
  + " " + SUBS(DESCRICAO,1,n - n1)
  CASE SUBS(NUMCONTA,1,1) <> "0"
  lit := IIF(.oFil:var[3,1] == "5",TRANSFORM(SUBS(NUMCONTA,1,1),"@R X"),"");
  + SPACE(1) + SUBS(DESCRICAO,1,n - n1)
  ENDCASE

  IF LEN(lit) < n
  lit := lit + SPACE(n - LEN(lit) )
  ELSEIF LEN(lit) > n
  lit := SUBS(lit,1,n)
  ENDIF

  RETURN(lit)

  STATIC FUNCTION Conta_Mne()
  LOCAL tvalor := SPACE(35)
  tvalor := SPACE(5)+NUMCONTA
  IF NUMCONTA <> ALLTRIM(DESC2)
  tvalor += "/ "+SUBS(DESC2,1,20)
  ELSE
  tvalor += SPACE(22)
  ENDIF
  RETURN(tvalor)


  STATIC FUNCTION Atualiz_Pla(oFil)
  LOCAL atual_valor := .oBro:Atual, i, tsele := SELECT()
  IF MONTH(.oFil:var[1,1] - 1) ==  MONTH(.oFil:var[1,1])
  Disp_Msg("Tem que Ser o 1. dia do Mes",20)
  RETURN(NIL)
  ENDIF
  IF MONTH(.oFil:var[1,2] + 1) ==  MONTH(.oFil:var[1,2])
  Disp_Msg("Tem que Ser o ultimo dia do Mes",20)
  RETURN(NIL)
  ENDIF
  IF !EMPTY(.oFil:Var[2,1])
  Disp_Msg("Tem que Ser o Plano Inteiro",20)
  RETURN(NIL)
  ENDIF
  IF !Confirmas(20,40,"Atualiza Plano de Contas?")
  RETURN(NIL)
  ENDIF
  .Arquivos[_PLACON]:Inicia_Arq()
  FOR i = 1 TO LEN(.oBro:Buffer)/4
  .oBro:Leia(i)
  // salva valores ultima atualizacao
  DO WHILE !RLOCK(); ENDDO
  FIELD->ANT_SDO   := SDO
  FIELD->DATA_ANT  := DATA
  FIELD->DATA      := .oFil:var[1,2]
  FIELD->SDO     := VAL1 + VAL2 - VAL3
  UNLOCK
  NEXT
  GOTO TOP
  DO WHILE !EOF()
  IF DATA <> .oFil:var[1,2]
  DO WHILE !RLOCK(); ENDDO
  FIELD->DATA_ANT  := DATA
  FIELD->DATA      := .oFil:var[1,2]
  UNLOCK
  ENDIF
  SKIP
  ENDDO
  SELE &tsele
  .oBro:Atual := atual_valor
  RETURN(NIL)

  ** Rotina do Usuario Criada com a Finalidade Especifica de Abrir este Browse
  STATIC FUNCTION Abert(oFil)
  LOCAL cor, oBro, brilho
  cor := SETCOLOR()
  obro := .oFil:Brow[1]
  SETCOLOR(.oBro:Bro_Cor)
  Cab_Padrao("Balancete "+IF(EMPTY(.oFil:var[1,2]),;
  "em "+ DTOC(.oFil:var[1,1]),;
  "de "+DTOC(.oFil:var[1,1])+" a "+DTOC(.oFil:var[1,2])),oBro )
  Limpe_Padrao(oBro)
  Box_Padrao(.oFil:brow[1])
  SETCOLOR(.oFil:Cor)
  @24,00 SAY SPACE(80)
  @24,00 SAY "F4"+;    // maximo de 50 caracteres
  "->Razao F5->Raz_Ger F6->Absorc F7->APropria F8->Atualiza F9->Encerra_Balanc"

  SETCOLOR(cor)
  RETURN NIL






  /** Informacoes p/ a Impressao de Titulos de um Relatorio **/
  STATIC FUNCTION Func_Titulos(oFil,firma)
  LOCAL i, ln:= 2, vet:={,], oImp, mes := {"JANEIRO","FEVEREIRO","MARCO",;
  "ABRIL","MAIO","JUNHO","JULHO","AGOSTO","SETEMBRO","OUTUBRO","NOVEMBRO","DEZEMBRO"]
  .oFil:var[4,1]++
  vet[1] :=  firma
  vet[1] += space(59-LEN(vet[1]))+"BALANCETE "+IIF(.oFil:var[3,1]=="5","ANALITICO ","SINTETICO ")

  vet[2] := mes[MONTH(.oFil:var[1,2])] + "/" +;
  ALLTRIM(STR(YEAR(.oFil:var[1,2])))
  vet[2] += space(125-LEN(vet[2])-12) + "folha N.:"+STR(.oFil:var[4,1],3)
  oImp := .oFIl:Imp[1]

  IF .oImp:Impressora = "EPSON"
  ?? CHR(27) + "E"  && enfatizado
  //     ?? CHR(27) + "W" + "1" && expandido
  ENDIF
  FOR i = 1 TO LEN(vet) //imprime titulos
  @ ln , .oImp:Marg_Esq  SAY vet[i]
  ln++
  NEXT
  IF .oImp:Impressora = "EPSON"
  ?? CHR(27) + "F" && desativa enfatizado
  //      ?? CHR(27) + "W" + "0" && desativa expandido
  ENDIF
  RETURN(ln)






  FUNCTION Encerra_balanco(oFil)
  LOCAL oBro := .oFil:Brow[1], nreg := RECNO(), nreg2
  LOCAL atual_valor := .oBro:Atual, tvalor, i, tsele := SELECT()
  LOCAL tconta, valor_conta := 0 , tc
  IF !Confirmas(20,40,"Gera Lancamentos p/Zerar Contas de Resultado?")
  RETURN(NIL)
  ENDIF
  FOR i = 1 TO LEN(.oBro:Buffer)/4
  SELE &tsele
  .oBro:Leia(i)
  IF SUBS(NUMCONTA,1,1) == "3"
  IF SUBS(NUMCONTA,6,3) <> "000"
  IF  (VAL1 + VAL2 - VAL3) # 0
  tvalor :=  (VAL1 + VAL2 - VAL3)
  tconta := DESC2
  IF (SUBS(NUMCONTA,1,5) < "31340") .OR. (SUBS(NUMCONTA,1,5) > "31400")
  .Arquivos[_MOVFIN]:Inicia_Arq()
  APPEND BLANK
  //  DO WHILE !RLOCK(); ENDDO
  FIELD->DATA  := .oFil:var[1,2]
  IF tvalor < 0
  tvalor := tvalor * -1
  FIELD->DEBITO := tconta
  FIELD->CREDITO := "23398001"
  ELSE
  FIELD->CREDITO := tconta
  FIELD->DEBITO := "23398001"
  ENDIF
  FIELD->VALOR := tvalor
  FIELD->HIST := "TRANSF ENCERRAMENTO BALANCO"
  FIELD->DOC := "SIST_BAL"
  // UNLOCK
  ELSE
  nreg2 := RECNO()
  tc := NUMCONTA
  SEEK SUBS(tc,1,5)+"090"
  IF EOF()
  tc := "Falta Informar Conta"
  ELSE
  tc := DESC2
  ENDIF
  GOTO nreg2
  IF SUBS(NUMCONTA,6,3) <> "090"
  .Arquivos[_MOVFIN]:Inicia_Arq()
  APPEND BLANK
  //  DO WHILE !RLOCK(); ENDDO
  FIELD->DATA  := .oFil:var[1,2]
  IF tvalor < 0
  tvalor := tvalor * -1
  FIELD->DEBITO := tconta
  FIELD->CREDITO := SUBS(tc,1,5)+"090"
  ELSE
  FIELD->CREDITO := tconta
  FIELD->DEBITO  := SUBS(tc,1,5)+"090"
  ENDIF
  FIELD->VALOR := tvalor
  FIELD->HIST := "TRANSF ENCERRAMENTO BALANCO"
  FIELD->DOC := "SIST_BAL"
  //UNLOCK
  ENDIF
  ENDIF
  ENDIF
  ENDIF
  ENDIF

  NEXT

  SELE &tsele
  .oBro:Atual := atual_valor
  GOTO nreg
  RETURN(NIL)



}
