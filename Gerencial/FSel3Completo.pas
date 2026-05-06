unit FSel3Completo;

interface

uses
  Windows, Messages, SysUtils,

  Classes, Graphics, Controls, Forms, Dialogs,
  Buttons, OleServer, StdCtrls, Mask, ExtCtrls, // funcoesFiltro,
  Db, ADODB, variants, funcoes_aprop, Excelxp,
  NumEdit, funcoes_server, funcoes_conversao, funcoes_parceria,
  Vcl.Grids, Vcl.DBGrids, nTableAdo, ClassPMedio, Vcl.ComCtrls, OleAuto ;

type

  TFrm3SelCompleto = class(TForm)
    Panel1: TPanel;
    Label1: TLabel;
    medDataDe: TMaskEdit;
    sbExcel2: TSpeedButton;
    medDataAte: TMaskEdit;
    Label2: TLabel;
    cbSetores: TComboBox;
    rgRelatorio: TRadioGroup;
    Panel2: TPanel;
    Label3: TLabel;
    Button1: TButton;
    lbQuant: TLabel;
    LbValor: TLabel;
    LbQuant_: TLabel;
    lbVendas_: TLabel;
    Edit1: TEdit;
    Label4: TLabel;
    RadioGroup1: TRadioGroup;
    rgAnalitico: TRadioGroup;
    DataSource1: TDataSource;
    rbPrecoTipoContrato: TRadioButton;
    pgPrecos: TPageControl;
    TabSheet1: TTabSheet;
    DBGrid1: TDBGrid;
    SaveDialog1: TSaveDialog;

    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    // procedure sbExcel2Click(Sender: TObject);
    procedure cbSetoresEnter(Sender: TObject);
    procedure sbExcel2Click(Sender: TObject);
    procedure Button1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
  private
    oFiltroShowCacau: TAdoFiltroEspecial;
    EDValor : TEditNum;

    { Private declarations }
    Function Previsto: Boolean;
    // Function Prev_Real:Boolean;
    //function Relatorio_Geral: Boolean;
    function NovoRelatorio_Geral: Boolean;
    // function PreenchaPrecMedio(data1, data2: Tdate; tprod: string): TStrings;

    function Tabelas_Relatorio(oQuery, QrMov, QrSetores: TadoDataSet): Boolean;
    function GlebasdeProducao(produto: string): TadoDataSet;
    // function CrieTabelaPreco(): Boolean;

  public
    { Public declarations }
    ExcelApplication1: TExcelApplication;
    oRelGerencial: TGerencialRelat;
    oClassPrecos: TClassPMedio;

    // oListapreco: TStrings;
    // TabPrecoCacau: TadoDataSet;
  end;

  NovoObj = class(TObject)
    cod: string;
  end;

  TTotais = class(TObject)
    VLRR_A: double;
    VLRR: double;
    QUANTR_A: double;
    QUANTR: double;
    VLRP_A: double;
    VLRP: double;
    QUANTP_A: double;
    QUANTP: double;
  end;

  TMarcaLinha = class(TObject)
    descricao: string;
    fluxo: integer;
    economico: integer;
    investimento: integer;
    constructor Create;
  end;

  // function CargaTrabalho(Data2:TDateTime;IncluiServ:Boolean):TGeral;

var
  Frm3SelCompleto: TFrm3SelCompleto;

implementation

uses u_dmadofinan, class_funcoes_excel; // DmTrabalho;

{$R *.DFM}

procedure TFrm3SelCompleto.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := CaFree;
end;

procedure TFrm3SelCompleto.sbExcel2Click(Sender: TObject);
begin
  Previsto;

end;

Function TFrm3SelCompleto.Previsto: Boolean;
var
  data1, data2, dataparc: TDateTime;
  velhoCursor: TCursor;
  opreco: TPrecoMedio;
begin

  result := false;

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

  // tsetor := '';
  // if (cbSetores.ItemIndex > -1) then
  // tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;

  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;


  try

  // if rgRelatorio.ItemIndex = 0 then
  // begin
  if not((oRelGerencial.Data1Fin = data1) and (oRelGerencial.Data2Fin = data2)
    and (oRelGerencial.CrieReceitaCacau = true) and
    (oRelGerencial.PrecoMedio = ptround(EDValor.NumVal / 15, 4))) then

  begin
    oRelGerencial.Data1Fin := data1;
    oRelGerencial.Data2Fin := data2;
    oRelGerencial.CrieReceitaCacau := true;
    oRelGerencial.PrecoTipoContrato := rbPrecoTipoContrato.Checked;
    oClassPrecos.PreenchaPrecMedio(data1, data2, '  1');

    oRelGerencial.oClassPrecos := oClassPrecos;
    oRelGerencial.AbreGerencialRelatorio;
    oRelGerencial.TableProv.Filter := '';
    oRelGerencial.TableProv.Filtered := false;
    if oRelGerencial.TableProv.RecordCount > 0 then
      oRelGerencial.TableProv.First;
  end;

  NovoRelatorio_Geral;

  finally
    Screen.Cursor := velhoCursor;
  end;


  
end;


procedure TFrm3SelCompleto.cbSetoresEnter(Sender: TObject);
var
  guarde: NovoObj;
begin
  with Sender as TComboBox do
  begin
    if (Items.Count > 0) then
      exit;
    dmadofinan.AtualQuery('SETORES');
    with dmadofinan.QrSetores do
    begin
      First;
      while not Eof do
      begin
        guarde := NovoObj.Create;
        guarde.cod := FieldbyName('COD').asString;
        Items.AddObject(FieldbyName('COD').asString + ' ' + FieldbyName('DESCRI')
          .asString, guarde);
        Next;
      end;
    end;
  end;

end;

{ function TFrm3SelCompleto.PreenchaPrecMedio(data1, data2: Tdate; tprod: string)
  : TStrings;
  var
  // qrVendas: TadoDataSet;
  str: string;
  opreco, oPrecogeral: TPrecoMedio;
  begin
  result := TStringList.Create;
  // qrVendas := TadoDataSet.Create(self);
  str := 'SELECT vendas.prod_tp , tipoprod.descricao, vendas.certif, SPACE(25) as CERTIFICACAO, '
  + 'sum(valor) as VALOR,' +
  '(sum(quant)) as QUANT, 0.0000 as PMEDIO from VENDAS,TIPOPROD ' + ' where '
  + '(vendas.prod_tp = tipoprod.cod) and (vendas.prod = tipoprod.PROD) and ' +
  '  (VENDAS.DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy', data1) +
  ''') ' + 'AND CTOD(''' + FormatDateTime('mm/dd/yyyy', data2) + ''') ) ' +
  ' and (VENDAS.PROD = ''' + tprod + ''' )' +
  ' GROUP BY vendas.prod_tp, tipoprod.descricao, vendas.certif,certificacao ';


  TabPrecoCacau := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
  TabPrecoCacau);

  oPrecogeral := TPrecoMedio.Create;
  oPrecogeral.tipocacau := -1;
  oPrecogeral.certificado := -1;
  oPrecogeral.QUANT := 0;
  oPrecogeral.VALOR := 0;
  result.AddObject('Geral', oPrecogeral);
  with TabPrecoCacau do
  begin
  while not TabPrecoCacau.Eof do
  begin
  oPrecogeral.QUANT := oPrecogeral.QUANT + FieldbyName('QUANT').Value;
  oPrecogeral.VALOR := oPrecogeral.VALOR + FieldbyName('VALOR').Value;
  opreco := TPrecoMedio.Create;

  opreco.QUANT := FieldbyName('quant').Value;
  opreco.VALOR := FieldbyName('valor').Value;
  if opreco.QUANT <> 0 then
  begin
  opreco.PMEDIO := opreco.VALOR / opreco.QUANT;
  edit;
  if FieldbyName('certif').asInteger = 0 then
  FieldbyName('certificacao').asString := 'S/CERTIFICACAO'

  else if FieldbyName('certif').asInteger = 1 then
  FieldbyName('certificacao').asString := 'RAIN FORREST'

  else if FieldbyName('certif').asInteger = 2 then
  FieldbyName('certificacao').asString := 'UTZ'

  else if FieldbyName('certif').asInteger = 3 then
  FieldbyName('certificacao').asString := 'RAIN FORREST/UTZ'
  else if FieldbyName('certif').asInteger = 99 then
  FieldbyName('certificacao').asString := 'INDIFERENTE'

  else
  FieldbyName('certificacao').asString := FieldbyName('certif')
  .asString;

  FieldbyName('PMEDIO').asFloat := (opreco.PMEDIO * 15);
  Post;
  end;
  opreco.tipocacau := FieldbyName('prod_tp').asInteger;
  opreco.certificado := FieldbyName('certif').asInteger;

  result.AddObject(FieldbyName('DESCRICAO').asString, opreco);

  TabPrecoCacau.Next;
  end;
  if oPrecogeral.QUANT <> 0 then
  oPrecogeral.PMEDIO := oPrecogeral.VALOR / oPrecogeral.QUANT;
  end;

  end;
}
procedure TFrm3SelCompleto.Button1Click(Sender: TObject);
var
  data1, data2: TDateTime;
  opreco: TPrecoMedio;

begin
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
  // CrieTabelaPreco;

  oClassPrecos.PreenchaPrecMedio(data1, data2, '  1');

  opreco := TPrecoMedio(oClassPrecos.oListapreco.Objects[0]);

  EDValor.NumVal := (opreco.PMEDIO * 15);
  lbVendas_.Caption := floattostrf(opreco.VALOR, ffnumber, 10, 2);
  LbQuant_.Caption := floattostrf(opreco.QUANT / 15, ffnumber, 10, 2);
  lbVendas_.Visible := true;
  LbQuant_.Visible := true;
  LbValor.Visible := true;
  lbQuant.Visible := true;
  if oRelGerencial <> nil then
    oRelGerencial.PrecoMedio := EDValor.NumVal / 15;

  with oFiltroShowCacau do
  begin
    //oTable := oClassPrecos.TabPrecoCacau;
    oTable := oClassPrecos.TabPrecoPorTipo;
    oClassPrecos.TabPrecoPorTipo.Filter := '(CERTIF = -1)';
    oClassPrecos.TabPrecoPorTipo.Filtered := true;
    DataSource1.DataSet := oTable;
  end;
  // MonteGrids;
  with oFiltroShowCacau do
  begin
    Campos.Clear;
    {Campos.AddValores('DESCRICAO', 'Tipo', 25, false, 0);
    Campos.AddValores('CERTIFICACAO', 'Certificado', 25, false, 0);
    Campos.AddValores('VALOR', 'Valor Venda', 12, false, 0);
    Campos.AddValores('QUANT', 'Quant(Kg)', 12, false, 0);
    Campos.AddValores('PMedioKG', 'Preco(Kg)', 10, false, 0);
    Campos.AddValores('PMedio', 'Preco(@)', 10, false, 0);}
    Campos.AddValores('DESC_TIPO', 'Tipo', 25, false, 0);
   // Campos.AddValores('CERTIFICACAO', 'Certificado', 25, false, 0);
    Campos.AddValores('VLR', 'Valor Venda', 12, false, 0);
    Campos.AddValores('QUANT', 'Quant(Kg)', 12, false, 0);
    Campos.AddValores('PMedio', 'Preco(Kg)', 10, false, 0);
    Campos.AddValores('PMedioARR', 'Preco(@)', 10, false, 0);




  end;
  oFiltroShowCacau.DbGrid := DBGrid1;
  oFiltroShowCacau.DbGrid.DataSource := DataSource1;

  oFiltroShowCacau.ConfigureDBGrid;


  // DataSource1.DataSet := oClassPrecos.TabPrecoCacau;
  // DBGrid1.DataSource := DataSource1;

  pgPrecos.Visible := true;
end;

procedure TFrm3SelCompleto.FormCreate(Sender: TObject);
begin
  ExcelApplication1 := TExcelApplication.Create(self);
  EDValor := TEditNum.Create(self);
  oRelGerencial := TGerencialRelat.Create(self);
  pgPrecos.Visible := false;
  oClassPrecos := TClassPMedio.Create;
  oFiltroShowCacau := TAdoFiltroEspecial.Create(self);

end;

procedure TFrm3SelCompleto.FormDestroy(Sender: TObject);
begin
  if oRelGerencial <> nil then
    oRelGerencial.Destroy;
  if ExcelApplication1 <> nil then
    ExcelApplication1.Destroy;
  oClassPrecos.Destroy;
  oFiltroShowCacau.Destroy;
end;

/// ////////////////NOVO RELATORIO GERAL (COM CUSTO E INVESTIMENTO SEPARADOS no mesmo relatorio)

function TFrm3SelCompleto.NovoRelatorio_Geral: Boolean;
var
  Excel: OleVariant;
  //myAPP: OleVariant;
  //thisSheet: _Worksheet;
  NumLinha, NumCol: integer;
  LinhaMod, LinhaSet, LinhaCentro, linhaSomaCusteio, linhaSomaInvest,
    tdescCentro, tdescSetor, tsetor: String;
  data1, data2, dataparc: TDateTime;

  LCID: integer;
  pFileName: OleVAriant;
  NumSheet: IDispatch;
  txls: string;
  // velhoCursor: TCursor;
  i, j, tamSet, indCentro, indNum, indCod: integer;
  tnomeplan, tliteral: string;

  ListaSoma, LSomaCentro, Servicos, LSomaCusteio, LSomaInvest: TStrings;

  Ano, Mes, Dia: word;
  contServ: integer;
  tcampo, tsetatual, tcentro, tnummod, tcodser, ticodser, tprod: string;

  totInsumos, totsaldo: double;
  oQuery, QrMov, QrSetores: TadoDataSet;
  tabelaRelatorio: string;
  prefixoexcel, titulorel: string;
  tipoprod: Boolean;
  str: string;
  ind, linhaini: integer;
  tfiltro_Exp: string;
  // orrayfiltro: TStrings;
  oaux: TExcel_RelatorioGerencial;
  cor_invest: System.OleVAriant;
  tfilter_absoluto: string;
  ListaPlanilha, ListaTipoRel: TStrings;
  oMarcaLinha: TMarcaLinha;
  sizefont : integer;
begin

  { tipos do modelo....
    'I' == 'INVESTIMENTO '
    'M' == 'MANUT.INVEST.'
    'C' == 'CUSTEIO      '
    'R' == 'RECEITA      '
    'T' == 'TRANSFERENCIA'
    'P' ==  'CUST.PARCEIRO'
    'O' ==  'CUST.OUTORGAN'
  }

  cor_invest := clBlue;
  tfiltro_Exp := '';
  if (medDataDe.Text <> '  /  /    ') and (medDataAte.Text <> '  /  /    ') then
  begin

    data1 := StrToDate(medDataDe.Text);
    data2 := StrToDate(medDataAte.Text);
  end;
  dataparc := data2;
  tsetor := '';
  if (cbSetores.ItemIndex > -1) then
    tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;

  // tabelaRelatorio := 'PROVREL2';
  prefixoexcel := 'CI_DIRETO';
  titulorel := 'Relatório Custos e Investimentos';

  // orrayfiltro := TStringList.Create;
  // orrayfiltro := descomprime(Edit1.Text);

  oQuery := TadoDataSet.Create(self);
  QrMov := TadoDataSet.Create(self);
  QrSetores := TadoDataSet.Create(self);
  oQuery.Clone(oRelGerencial.TableProv);
  oQuery.Recordset := nil;
  oQuery.CreateDataSet;
  QrMov.Clone(oQuery);
  QrMov.Recordset := nil;
  QrMov.Fields.Clear;
  with QrMov.FieldDefs.AddFieldDef do
  begin
    Name := 'DESCRICAO_GERAL';
    DataType := ftString;
    Size := 25;
  end;
  with QrMov.FieldDefs.AddFieldDef do
  begin
    Name := 'CENTRO_GER';
    DataType := ftString;
    Size := 4;
  end;

  QrMov.CreateDataSet;

  QrSetores.Clone(oQuery);
  QrSetores.Recordset := nil;
  QrSetores.CreateDataSet;

  Tabelas_Relatorio(oQuery, QrMov, QrSetores);



  // SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER

  if tsetor <> '' then
    prefixoexcel := prefixoexcel + '_Setor' + tsetor + '_';



  oaux := TExcel_RelatorioGerencial.Create(ExcelApplication1);
  oaux.ColInicio := 1;
  oaux.ColFim := 10;
  // if (rgRelatorio.ItemIndex <> 2) then
  // oaux.fatorincremento := 31
  // else
  oaux.fatorincremento := 49; // 37
  oaux.incremento := oaux.fatorincremento;
  ListaPlanilha := TStringList.Create;
  {
  ExcelApp := CreateOleObject('Excel.application');
ExcelApp.WorkBooks.add;
ExcelApp.WorkBooks[1].WorkSheets[1].name:= 'Minha Planilha';
  }

  //Excel :=  CreateOleObject('Excel.application');


  with ExcelApplication1 do
  begin

    ListaSoma := TStringList.Create;
    LSomaCusteio := TStringList.Create;
    LSomaCentro := TStringList.Create;
    LSomaInvest := TStringList.Create;

    // LSomaCusteio.Clear;
    // LSomaCentro.Clear;

    connect;
    Disconnect;
    connect;
    try


      LCID := GetUserDefaultLCID;

 {      if not Assigned(oExcel) then
  begin
    myAPP := CreateOleObject('Excel.Application');
    oExcel := IDispatch(myAPP) as ExcelApplication;

    oExcel.Visible[LOCALE_USER_DEFAULT] := True;
    oExcel.ScreenUpdating[LOCALE_USER_DEFAULT] := True;

    // THIS IS THE PROBLEM LINE BELOW
     oExcel.Worksheets.Add(EmptyParam, EmptyParam,1, xlWorksheet, LOCALE_USER_DEFAULT );

     // Get a handle to the new sheet and set the Sheet Name
     thisSheet := oExcel.ActiveSheet as _Worksheet;
     thisSheet.Name := 'New Sheet1';
     result := glib_SUCCESS;
  end;
  }
      //TExcelWorkbook.Create(ExcelApplication1).ConnectTo(ExcelApplication1.ActiveWorkbook);
     // myxlBook := TExcelWorkbook.Create(myxlApp);
     // myxlBook.ConnectTo(myxlApp.ActiveWorkbook);

      try
        WorkBooks.Add(EmptyParam, LCID);
      except
        Disconnect;
        quit;
        ShowMessage('Excel Ativo! Não é possivel Processo');
        exit;
      end;

      with QrMov do
      begin

        Filter := '(ICODSER <> 99)'; // 99 = produção cacau

        if tsetor <> '' then
        begin
          Filter := Filter + ' and ( SETOR = ''' + tsetor + ''')';
        end;
        Filtered := true;
        Sort := 'SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER';
        oaux.indset := 0;
        while not Eof do
        begin
          tsetatual := FieldbyName('SETOR').asString;
          QrSetores.Append;
          QrSetores.FieldbyName('SETOR').asString :=
            FieldbyName('SETOR').asString;
          QrSetores.Post;
          if Sheets.Get_Count < (oaux.indset + 1) then
            Sheets.Add(EmptyParam, EmptyParam, 1, EmptyParam, LCID);
          while not Eof and (tsetatual = FieldbyName('SETOR').asString) do
            QrMov.Next;
          Inc(oaux.indset, 1);
        end;
      end;

      tfilter_absoluto := '(ICODSER <> 99) ';

      QrSetores.First;
      oaux.indset := 1;
      while not QrSetores.Eof do
      begin
        // inicio de cada setor
        tdescSetor := SetorDesc(QrSetores.FieldbyName('Setor').asString);
          if tdescSetor = '' then
          begin
            tdescSetor := 'Falta_Setor_' +
              trim(QrSetores.FieldbyName('Setor').asString);
            QrSetores.Next;
            continue;
          end;

        with ActiveWorkBook.Sheets[oaux.indset] as _workSheet do
        begin
          PageSetUp.Orientation := xlPortrait;
         // PageSetUp.LeftMargin := InchesToPoints((0.393700787401575) / 2);
         // PageSetUp.RightMargin := InchesToPoints((0.393700787401575) / 2);
          // PageSetUp.LeftMargin := InchesToPoints((0.2) / 2);
          //PageSetUp.RightMargin := InchesToPoints((0.2) / 2);

          PageSetUp.LeftMargin := CentimetersToPoints(0.3);
                // padrão é 1.3
          PageSetUp.RightMargin := CentimetersToPoints(0.3);


          PageSetUp.TopMargin := InchesToPoints(0.511811023622047);
          PageSetUp.BottomMargin := InchesToPoints(0.511811023622047);

          oaux.ColInicio := 1;
          oaux.ColFim := 10;
          oaux.fatorincremento := 49;

          oaux.incremento := oaux.fatorincremento;

          oaux.linhas := 2;
          // tamanho da 1.coluna
          NumCol := 1;
          Range[Letras[NumCol] + oaux.LinhaStr(),
            Letras[NumCol] + oaux.LinhaStr()].ColumnWidth := 28;

          // tamanho das colunas numericas
          Inc(NumCol);
          Range[Letras[NumCol] + oaux.LinhaStr(), Letras[NumCol + 11] +
            oaux.LinhaStr()].ColumnWidth := 11;

        //  reduz o tamanho datas fontes
          with Range[Letras[1] + oaux.LinhaStr(),
            Letras[13] + oaux.LinhaStr()].Font do
          begin
            //Name := 'Arial';
            //Bold := true;
              Size := 8;
          end;


          {Range[Letras[NumCol] + oaux.LinhaStr(), Letras[NumCol+1 ] +
            oaux.LinhaStr()].ColumnWidth := 12;
          numcol := 9;
          Range[Letras[NumCol] + oaux.LinhaStr(), Letras[NumCol+1 ] +
            oaux.LinhaStr()].ColumnWidth := 12;
           }


          for NumCol := 2 to 4 do
            Range[Letras[NumCol] + oaux.LinhaStr(),
              Letras[NumCol] + oaux.LinhaStr()].EntireColumn.NumberFormat :=
              '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';
          NumCol := 5;
          Range[Letras[NumCol] + oaux.LinhaStr(),
            Letras[NumCol] + oaux.LinhaStr()].EntireColumn.NumberFormat :=
            '_(* #.##0,00000_);_(* (#.##0,00000);_(* ""-""??_);_(@_)';
          for NumCol := 6 to 10 do
            Range[Letras[NumCol] + oaux.LinhaStr(),
              Letras[NumCol] + oaux.LinhaStr()].EntireColumn.NumberFormat :=
              '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';

          // Titulo da Empresa
          oaux.linhas := 1;

          NumCol := 1;
          Range[Letras[NumCol] + oaux.LinhaStr(),
            Letras[NumCol] + oaux.LinhaStr()].Value2 := dmadofinan.UD_NOMEFIRMA;
          // 'M.Libanio Agricola S.A.';
          with Range[Letras[NumCol] + oaux.LinhaStr(),
            Letras[NumCol] + oaux.LinhaStr()].Font do
          begin
            Name := 'Arial';
            Bold := true;
            Size := 12;
          end;

          // Titulo do Relatorio e Periodo
          Inc(oaux.linhas);
          Range[Letras[NumCol] + oaux.LinhaStr(),
            Letras[NumCol] + oaux.LinhaStr()].Value2 := titulorel;

          NumCol := 4;

          Range[Letras[NumCol] + oaux.LinhaStr(),
            Letras[NumCol] + oaux.LinhaStr()].Value2 := 'Periodo:' +
            DataExtendida(data1) + '  a  ' + DataExtendida(data2);
          with Range[Letras[1] + oaux.LinhaStr(),
            Letras[NumCol] + oaux.LinhaStr()].Font do
          begin
            Name := 'Arial';
            Bold := true;
            Size := 10;
          end;

          oaux.linhas := 2;
          oaux.InicioPagina := oaux.linhas + 1;

          // fim do
          /// ///////////////////////////////////
       {   tdescSetor := SetorDesc(QrSetores.FieldbyName('Setor').asString);
          if tdescSetor = '' then
          begin
            tdescSetor := 'Falta_Setor_' +
              trim(QrSetores.FieldbyName('Setor').asString);
            QrSetores.Next;
            continue;
          end;}
          oaux.SubTitulo := tdescSetor + ' (MLSA) ';
          oaux.NumPagina := 1;
          oaux.NomeRelatorio := titulorel;
          // nome da planilha excel
          Name := tdescSetor;

          ListaPlanilha.AddObject(tdescSetor, TMarcaLinha.Create);

          oaux.Setor := tdescSetor;
          oaux.Cabecalho();
          oaux.LocalLinha := 0;

          NumCol := 1;
          with Range[Letras[NumCol] + oaux.LinhaStr(),
            Letras[NumCol + 11] + oaux.LinhaStr()].Font do
          begin
            Name := 'Arial';
            Bold := true;
            Size := 8;
          end;

          // Linha da Totalização Geral ()
          Range[Letras[NumCol] + oaux.LinhaStr(),
            Letras[NumCol] + oaux.LinhaStr()].Value2 :=
            'RESULTADO FLUXO DE CAIXA   ';
          LinhaSet := oaux.LinhaStr();
          TMarcaLinha(ListaPlanilha.Objects[ListaPlanilha.Count - 1]).fluxo :=
            oaux.linhas;

          oaux.FormateLinhaCorrente;

          ListaSoma.Clear;

          /// LINHA PRODUÇão
          // Coloca os valores da producao para o setor
          oQuery.Filter := ' ( SETOR = ''' + QrSetores.FieldbyName('SETOR')
            .asString + ''') AND ' + ' (PROD <> '''') ';
          oQuery.Filtered := true;
          oQuery.Sort := 'Setor,PROD';

          if oQuery.RecordCount > 0 then
          begin
            oQuery.First;
            while not oQuery.Eof do
            begin

              oaux.IncLocalLinha();
              // oaux.PinteLinha( 3);
              NumCol := 1;
              with Range[Letras[NumCol] + oaux.LinhaStr(),
                Letras[NumCol + 2] + oaux.LinhaStr()].Font do
              begin
                Name := 'Arial';
                Bold := true;
                Size := 8;
                // colorIndex := 32;
              end;
              Range[Letras[NumCol] + oaux.LinhaStr(),
                Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                oaux.LinhaProduto(oQuery.FieldbyName('PROD').asString, 0);

              oaux.IncLocalLinha();
              // oaux.PinteLinha( 0);
              NumCol := 1;
              with Range[Letras[NumCol] + oaux.LinhaStr(),
                Letras[NumCol + 2] + oaux.LinhaStr()].Font do
              begin
                Name := 'Arial';
                Bold := true;
                Size := 8;
                // colorIndex := 32;
              end;
              if oQuery.FieldbyName('PROD').asString <> '  1' then
              begin
                Range[Letras[NumCol] + oaux.LinhaStr(),
                  Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                  oaux.LinhaProducao
                  ((oQuery.FieldbyName('Saida').asFloat +
                  oQuery.FieldbyName('QUANT').asFloat),
                  oQuery.FieldbyName('AREA').asFloat);
              end
              else
              begin
                Range[Letras[NumCol] + oaux.LinhaStr(),
                  Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                   oaux.LinhaProducao
                  ((oQuery.FieldbyName('Saida').asFloat +
                  oQuery.FieldbyName('QUANT').asFloat),
                  oQuery.FieldbyName('AREA').asFloat);
              //    oaux.LinhaProducao
               //   (TransfUnid((oQuery.FieldbyName('Saida').asFloat +
                //  oQuery.FieldbyName('QUANT').asFloat), true),
                 // oQuery.FieldbyName('AREA').asFloat);
              end;

              if (oQuery.FieldbyName('QUANT').asFloat <> 0) then
              begin

                oaux.IncLocalLinha();

                // oaux.PinteLinha( 0);
                NumCol := 1;
                with Range[Letras[NumCol] + oaux.LinhaStr(),
                  Letras[NumCol + 2] + oaux.LinhaStr()].Font do
                begin
                  Name := 'Arial';
                  Bold := true;
                  Size := 8;

                end;
                if oQuery.FieldbyName('PROD').asString <> '  1' then
                begin
                  Range[Letras[NumCol] + oaux.LinhaStr(),
                    Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                    oaux.LinhaParceria(oQuery.FieldbyName('Saida').asFloat,
                    oQuery.FieldbyName('QUANT').asFloat);
                end
                else
                begin
                  Range[Letras[NumCol] + oaux.LinhaStr(),
                    Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                    oaux.LinhaParceria
                    (oQuery.FieldbyName('Saida').asFloat,
                    oQuery.FieldbyName('QUANT').asFloat);
                end;
              end;

              tliteral := oaux.LinhaProdutividade(oQuery.FieldbyName('PROD')
                .asString, oQuery.FieldbyName('Saida').asFloat +
                oQuery.FieldbyName('Quant').asFloat, oQuery.FieldbyName('Area')
                .asFloat, oQuery.FieldbyName('PROD_ANT1').asFloat,
                oQuery.FieldbyName('Area_Ant1').asFloat);
              if tliteral <> '' then
              begin
                oaux.IncLocalLinha();
                // oaux.PinteLinha( 12);
                NumCol := 1;
                Range[Letras[NumCol] + oaux.LinhaStr(),
                  Letras[NumCol] + oaux.LinhaStr()].Value2 := tliteral;
                with Range[Letras[NumCol] + oaux.LinhaStr(),
                  Letras[NumCol + 1] + oaux.LinhaStr()].Font do
                begin
                  Name := 'Arial';
                  Size := 8;
                end;
              end;


              tliteral := oaux.LinhaTipoProduto(oQuery.FieldbyName('PROD')

                .asString, oQuery.FieldbyName('Bulk_KG').asFloat,
                oQuery.FieldbyName('Fino').asFloat, oQuery.FieldbyName('Dalton')
                .asFloat, oQuery.FieldbyName('Po').asFloat);
              if tliteral <> '' then
              begin
                oaux.IncLocalLinha();
                // oaux.PinteLinha( 12);
                NumCol := 1;
                Range[Letras[NumCol] + oaux.LinhaStr(),
                  Letras[NumCol] + oaux.LinhaStr()].Value2 := tliteral;
                with Range[Letras[NumCol] + oaux.LinhaStr(),
                  Letras[NumCol + 1] + oaux.LinhaStr()].Font do
                begin
                  Name := 'Arial';
                  Size := 8;
                end;
              end;





              oQuery.Next;
            end;
          end;
        end;
        // Imprime custeio dos Centros....
        // tfilter_absoluto :=
        with ActiveWorkBook.Sheets[oaux.indset] as _workSheet do
        begin
          LSomaCusteio.Clear;
          LSomaInvest.Clear;

          QrMov.Filter := tfilter_absoluto +
            ' AND (Natureza <> ''I'' ) and (Setor = ''' +
            QrSetores.FieldbyName('SETOR').asString + ''') ';
          QrMov.Filtered := true;

          if QrMov.RecordCount > 0 then
          begin
            oaux.IncLocalLinha();
            oaux.IncLocalLinha();
            NumCol := 1;
            with Range[Letras[oaux.ColInicio] + oaux.LinhaStr(),
              Letras[oaux.ColFim] + oaux.LinhaStr()].Font do
            begin
              Name := 'Arial';
              Bold := true;
              Size := 8;
            end;

            Range[Letras[NumCol] + oaux.LinhaStr(),
              Letras[NumCol] + oaux.LinhaStr()].Value2 :=
              'RESULTADOS ECONÔMICO DIRETO';
            linhaSomaCusteio := oaux.LinhaStr();
            TMarcaLinha(ListaPlanilha.Objects[ListaPlanilha.Count - 1])
              .economico := oaux.linhas;

            //
            oaux.FormateLinhaCorrente;

            with QrMov do
            begin
              First;

              while Not Eof do
              begin
                oaux.IncLocalLinha();

                LSomaCentro.Clear;

                tsetatual := FieldbyName('SETOR').asString;

                NumCol := 1;
                oaux.IncLocalLinha();
                LinhaCentro := oaux.LinhaStr();

                with Range[Letras[NumCol] + oaux.LinhaStr(),
                  Letras[NumCol + 12] + oaux.LinhaStr()].Font do
                begin
                  Name := 'Arial';
                  Bold := true;
                  Size := 8;
                end;
                if (FieldbyName('DESCRICAO_GERAL').asString <> '') then
                begin
                  Range[Letras[NumCol] + oaux.LinhaStr(),
                    Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                    FieldbyName('CENTRO').asString + ' - ' +
                    FieldbyName('DESCRICAO_GERAL').asString;
                end
                else

                  Range[Letras[NumCol] + oaux.LinhaStr(),
                    Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                    FieldbyName('CENTRO').asString + ' - ' +
                    GlebaDesc(FieldbyName('CENTRO').asString);

                tcentro := FieldbyName('CENTRO').asString;

                while Not Eof and (tcentro = FieldbyName('CENTRO').asString) do
                begin
                  NumCol := 1;
                  oaux.IncLocalLinha();

                  NumCol := 1;
                  if trim(FieldbyName('NUM_MOD').asString) <> '' then
                  begin
                    LinhaMod := oaux.LinhaStr();
                    with Range[Letras[NumCol] + oaux.LinhaStr(),
                      Letras[NumCol + 11] + oaux.LinhaStr()].Font do
                    begin
                      Name := 'Arial';
                      Bold := true;
                      Size := 8;
                    end;
                    Range[Letras[NumCol] + oaux.LinhaStr(),
                      Letras[NumCol] + oaux.LinhaStr()].Value2 := '     ' +
                      '   ' + ModeloDesc(FieldbyName('NUM_MOD').asString)
                  end
                  else
                  /// Cabeçalho producao Centro
                  begin
                    with Range[Letras[NumCol] + oaux.LinhaStr(),
                      Letras[NumCol + 2] + oaux.LinhaStr()].Font do
                    begin
                      Name := 'Arial';
                      Bold := true;
                      Size := 8;
                    end;
                    Range[Letras[NumCol] + oaux.LinhaStr(),
                      Letras[NumCol] + oaux.LinhaStr()].Value2 := '        ' +
                      oaux.LinhaProduto(FieldbyName('PROD').asString,
                      FieldbyName('AREA').asFloat);

                    oaux.IncLocalLinha();
                    NumCol := 1;
                    with Range[Letras[NumCol] + oaux.LinhaStr(),
                      Letras[NumCol + 2] + oaux.LinhaStr()].Font do
                    begin
                      Name := 'Arial';
                      Bold := true;
                      Size := 8;
                    end;
                    if FieldbyName('PROD').asString <> '  1' then
                    begin
                      Range[Letras[NumCol] + oaux.LinhaStr(),
                        Letras[NumCol] + oaux.LinhaStr()].Value2 := '        ' +
                        oaux.LinhaProducao
                        ((FieldbyName('Saida').asFloat + FieldbyName('QUANT')
                        .asFloat), FieldbyName('AREA').asFloat);
                    end
                    else
                    begin
                      Range[Letras[NumCol] + oaux.LinhaStr(),
                        Letras[NumCol] + oaux.LinhaStr()].Value2 := '        ' +
                        oaux.LinhaProducao
                        ((FieldbyName('Saida').asFloat +
                        FieldbyName('QUANT').asFloat),
                        FieldbyName('AREA').asFloat);
                    end;
                    if FieldbyName('QUANT').asFloat <> 0 then
                    begin
                      oaux.IncLocalLinha();
                      NumCol := 1;
                      with Range[Letras[NumCol] + oaux.LinhaStr(),
                        Letras[NumCol + 2] + oaux.LinhaStr()].Font do
                      begin
                        Name := 'Arial';
                        Bold := true;
                        Size := 8;
                      end;
                      if FieldbyName('PROD').asString <> '  1' then
                      begin
                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 := '        '
                          + oaux.LinhaParceria(FieldbyName('Saida').asFloat,
                          FieldbyName('QUANT').asFloat);
                      end
                      else
                      begin
                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 := '        '
                          + oaux.LinhaParceria
                          (FieldbyName('Saida').asFloat,
                          FieldbyName('QUANT').asFloat);
                      end;
                    end;

                    NumCol := 2;
                    LinhaMod := oaux.LinhaStr();
                  end;

                  tipoprod := false;
                  tnummod := FieldbyName('NUM_MOD').asString +
                    FieldbyName('PROD').asString;
                  while (tsetatual = FieldbyName('SETOR').asString) and
                    Not Eof and (tcentro = FieldbyName('CENTRO').asString) and
                    (tnummod = FieldbyName('NUM_MOD').asString +
                    FieldbyName('PROD').asString) do
                  begin

                    if (trim(FieldbyName('NUM_MOD').asString) <> '') then
                    begin
                      oaux.IncLocalLinha();
                      NumCol := 1;
                      with Range[Letras[NumCol] + oaux.LinhaStr(),
                        Letras[NumCol + 12] + oaux.LinhaStr()].Font do
                      begin
                        Name := 'Arial';
                        Size := 8;
                      end;
                      NumCol := 1;

                      Range[Letras[NumCol] + oaux.LinhaStr(),
                        Letras[NumCol] + oaux.LinhaStr()].Value2 := '       ' +
                        '        ' +
                        ServicoDesc(FieldbyName('CodSer').asString);
                      tcodser := FieldbyName('CODSER').asString;
                      totInsumos := 0;
                      totsaldo := 0;
                      while ((not Eof) and (tsetatual = FieldbyName('SETOR')
                        .asString) and (tcentro = FieldbyName('CENTRO')
                        .asString) and (tnummod = FieldbyName('NUM_MOD')
                        .asString +  FieldbyName('PROD').asString)
                         and (tcodser = FieldbyName('CODSER')
                        .asString)) do
                      begin
                        totsaldo := totsaldo + FieldbyName('saida').asFloat;
                        if FieldbyName('ICODSER').asInteger = 1 then
                        begin
                          NumCol := 3;
                          Range[Letras[NumCol] + oaux.LinhaStr(),
                            Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                            FieldbyName('Quant').asFloat;
                          NumCol := 4;
                          Range[Letras[NumCol] + oaux.LinhaStr(),
                            Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                            FieldbyName('saida').asFloat;

                          if FieldbyName('Quant').asFloat > 1 then
                          begin
                            NumCol := 5;
                            Range[Letras[NumCol] + oaux.LinhaStr(),
                              Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                              checkstrtofloat
                              (floattostrf((FieldbyName('sAIDA').asFloat /
                              FieldbyName('Quant').asFloat), ffnumber, 13, 5));
                          end;
                        end
                        else if (FieldbyName('ICODSER').asInteger = 2) or
                          (FieldbyName('ICODSER').asInteger = 3) then
                        begin
                          totInsumos := totInsumos +
                            FieldbyName('saida').asFloat;
                        end
                        else if FieldbyName('ICODSER').asInteger = 4 then
                        begin
                          NumCol := 7;
                          Range[Letras[NumCol] + oaux.LinhaStr(),
                            Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                            FieldbyName('saida').asFloat;
                        end
                        else if FieldbyName('ICODSER').asInteger = 5 then
                        begin
                          NumCol := 8;
                          Range[Letras[NumCol] + oaux.LinhaStr(),
                            Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                            FieldbyName('saida').asFloat;
                        end
                        else if FieldbyName('ICODSER').asInteger = 11 then
                        // valores rateio db e cr
                        begin
                          NumCol := 9;
                          Range[Letras[NumCol] + oaux.LinhaStr(),
                            Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                            FieldbyName('saida').asFloat;
                        end
                        else if FieldbyName('ICODSER').asInteger = 21 then
                        // valores receitas
                        begin
                          NumCol := 2;
                          Range[Letras[NumCol] + oaux.LinhaStr(),
                            Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                            FieldbyName('saida').asFloat;
                        end;
                        QrMov.Next;
                      end;

                      if totInsumos <> 0 then
                      begin
                        NumCol := 6;
                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                          totInsumos;
                        totInsumos := 0;
                      end;
                      if totsaldo <> 0 then
                      begin
                        NumCol := 10;
                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 := totsaldo;
                        totsaldo := 0;
                      end;
                    end
                    else
                    begin

                      tliteral := oaux.LinhaProdutividade
                        (QrMov.FieldbyName('PROD').asString,
                        QrMov.FieldbyName('Saida').asFloat +
                        QrMov.FieldbyName('Quant').asFloat,
                        QrMov.FieldbyName('Area').asFloat,
                        QrMov.FieldbyName('PROD_ANT1').asFloat,
                        QrMov.FieldbyName('Area_Ant1').asFloat);
                      if tliteral <> '' then
                      begin
                        oaux.IncLocalLinha();
                        NumCol := 1;
                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 := '        '
                          + tliteral;
                        with Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol + 1] + oaux.LinhaStr()].Font do
                        begin
                          Name := 'Arial';
                          Size := 8;
                        end;
                      end;
                      tliteral := oaux.LinhaTipoProduto
                        (QrMov.FieldbyName('PROD').asString,
                        QrMov.FieldbyName('Bulk_KG').asFloat,
                        QrMov.FieldbyName('Fino').asFloat,
                        QrMov.FieldbyName('Dalton').asFloat,
                          QrMov.FieldbyName('Po').asFloat );
                      if tliteral <> '' then
                      begin
                        oaux.IncLocalLinha();
                        NumCol := 1;
                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 := '        '
                          + tliteral;
                        with Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol + 1] + oaux.LinhaStr()].Font do
                        begin
                          Name := 'Arial';
                          Size := 8;
                        end;
                      end;

                      if QrMov.FieldbyName('QUANT').asFloat <> 0 then
                      begin
                        oaux.IncLocalLinha();

                        NumCol := 1;

                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 := '        '
                          + 'Parceiro:' + ParceiroPelaGleba
                          (FieldbyName('Centro').asString, (dataparc - 5));

                        with Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol + 2] + oaux.LinhaStr()].Font do
                        begin
                          Name := 'Arial';
                          Size := 8;
                        end;
                      end;
                      QrMov.Next;
                      LinhaMod := oaux.LinhaStr();
                    end;
                  end;
                  NumCol := 2;
                  contServ := strtoint(LinhaMod) - strtoint(LinhaCentro);
                  if LinhaMod <> oaux.LinhaStr() then
                  begin
                    NumCol := 2;
                    Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
                      .FormulaR1C1 := '=SUM(R[1]C:R[' +
                      inttostr(contServ) + ']C)';

                    NumCol := 4;
                    Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
                      .FormulaR1C1 := '=SUM(R[1]C:R[' +
                      inttostr(contServ) + ']C)';

                    for NumCol := 6 to 10 do
                      Range[Letras[NumCol] + LinhaMod,
                        Letras[NumCol] + LinhaMod].FormulaR1C1 :=
                        '=SUM(R[1]C:R[' + inttostr(contServ) + ']C)';

                    LSomaCentro.Add('R[' + inttostr(contServ) + ']C');

                    contServ := oaux.linhas - strtoint(LinhaMod);
                    NumCol := 2;
                    Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
                      .FormulaR1C1 := '=SUM(R[1]C:R[' +
                      inttostr(contServ) + ']C)';
                    NumCol := 4;
                    Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
                      .FormulaR1C1 := '=SUM(R[1]C:R[' +
                      inttostr(contServ) + ']C)';

                    for NumCol := 6 to 10 do
                      Range[Letras[NumCol] + LinhaMod,
                        Letras[NumCol] + LinhaMod].FormulaR1C1 :=
                        '=SUM(R[1]C:R[' + inttostr(contServ) + ']C)';

                  end;
                end;
                NumCol := 2;
                // contServ := strtoint(LinhaCentro) - strtoint(LinhaSet);
                if (LinhaCentro <> oaux.LinhaStr()) and (LSomaCentro.Count > 0)
                then
                begin
                  tcampo := '=SUM(';
                  for i := 0 to (LSomaCentro.Count - 1) do
                  begin
                    if i <> 0 then
                      tcampo := tcampo + '+';
                    tcampo := tcampo + LSomaCentro.Strings[i];
                  end;
                  tcampo := tcampo + ')';
                  NumCol := 2;
                  Range[Letras[NumCol] + LinhaCentro,
                    Letras[NumCol] + LinhaCentro].FormulaR1C1 := tcampo;
                  NumCol := 4;
                  Range[Letras[NumCol] + LinhaCentro,
                    Letras[NumCol] + LinhaCentro].FormulaR1C1 := tcampo;
                  for NumCol := 6 to 10 do
                    Range[Letras[NumCol] + LinhaCentro,
                      Letras[NumCol] + LinhaCentro].FormulaR1C1 := tcampo;

                  contServ := strtoint(LinhaCentro) - strtoint(LinhaSet);
                  ListaSoma.Add('R[' + inttostr(contServ) + ']C');
                  contServ := strtoint(LinhaCentro) -
                    strtoint(linhaSomaCusteio);
                  LSomaCusteio.Add('R[' + inttostr(contServ) + ']C');

                  LSomaCentro.Clear;
                  oaux.IncLocalLinha();

                end;
              end;

              if LSomaCentro.Count > 0 then
              begin
                tcampo := '=SUM(';
                for i := 0 to (LSomaCentro.Count - 1) do
                begin
                  if i <> 0 then
                    tcampo := tcampo + '+';
                  tcampo := tcampo + LSomaCentro.Strings[i];
                end;
                tcampo := tcampo + ')';
                NumCol := 2;
                Range[Letras[NumCol] + LinhaCentro,
                  Letras[NumCol] + LinhaCentro].FormulaR1C1 := tcampo;

                NumCol := 4;
                Range[Letras[NumCol] + LinhaCentro,
                  Letras[NumCol] + LinhaCentro].FormulaR1C1 := tcampo;
                for NumCol := 6 to 10 do
                  Range[Letras[NumCol] + LinhaCentro,
                    Letras[NumCol] + LinhaCentro].FormulaR1C1 := tcampo;
                contServ := strtoint(LinhaCentro) - strtoint(LinhaSet);
                ListaSoma.Add('R[' + inttostr(contServ) + ']C');
                contServ := strtoint(LinhaCentro) - strtoint(linhaSomaCusteio);
                LSomaCusteio.Add('R[' + inttostr(contServ) + ']C');
                LSomaCentro.Clear;
                tcampo := '';
              end;
            end;
            if LSomaCusteio.Count > 0 then
            begin
              tcampo := '=SUM(';
              for i := 0 to (LSomaCusteio.Count - 1) do
              begin
                if i <> 0 then
                  tcampo := tcampo + '+';
                tcampo := tcampo + LSomaCusteio.Strings[i];
              end;
              tcampo := tcampo + ')';
              NumCol := 2;
              Range[Letras[NumCol] + linhaSomaCusteio,
                Letras[NumCol] + linhaSomaCusteio].FormulaR1C1 := tcampo;

              NumCol := 4;
              Range[Letras[NumCol] + linhaSomaCusteio,
                Letras[NumCol] + linhaSomaCusteio].FormulaR1C1 := tcampo;
              for NumCol := 6 to 10 do
                Range[Letras[NumCol] + linhaSomaCusteio,
                  Letras[NumCol] + linhaSomaCusteio].FormulaR1C1 := tcampo;

              LSomaCusteio.Clear;
              tcampo := '';
            end;

          end;

          /// Relatorio de Investimento ....
          QrMov.Filter := tfilter_absoluto +
            ' AND (Natureza = ''I'' ) and (Setor = ''' +
            QrSetores.FieldbyName('SETOR').asString + ''') ';
          QrMov.Filtered := true;
          if QrMov.RecordCount > 0 then
          begin
            oaux.IncLocalLinha();
            oaux.IncLocalLinha();
            NumCol := 1;

            // INVESTIMENTOS
            with Range[Letras[oaux.ColInicio] + oaux.LinhaStr(),
              Letras[oaux.ColFim] + oaux.LinhaStr()].Font do
            begin
              Name := 'Arial';
              Bold := true;
              Size := 8;
              Color := cor_invest;
            end;
            Range[Letras[NumCol] + oaux.LinhaStr(),
              Letras[NumCol] + oaux.LinhaStr()].Value2 := 'INVESTIMENTOS  ';
            TMarcaLinha(ListaPlanilha.Objects[ListaPlanilha.Count - 1])
              .investimento := oaux.linhas;
            oaux.FormateLinhaCorrente;
            linhaSomaInvest := oaux.LinhaStr();

            with QrMov do
            begin
              First;

              while Not Eof do
              begin
                oaux.IncLocalLinha();

                LSomaCentro.Clear;

                tsetatual := FieldbyName('SETOR').asString;

                NumCol := 1;
                oaux.IncLocalLinha();
                // oaux.Mudança_Pagina();
                // oaux.PinteLinha( 12);
                LinhaCentro := oaux.LinhaStr();

                with Range[Letras[NumCol] + oaux.LinhaStr(),
                  Letras[NumCol + 12] + oaux.LinhaStr()].Font do
                begin
                  Name := 'Arial';
                  Bold := true;
                  Size := 8;
                  Color := cor_invest;
                end;

                if (FieldbyName('DESCRICAO_GERAL').asString <> '') then
                begin
                  Range[Letras[NumCol] + oaux.LinhaStr(),
                    Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                    FieldbyName('CENTRO').asString + ' - ' +
                    FieldbyName('DESCRICAO_GERAL').asString;
                end
                else
                  Range[Letras[NumCol] + oaux.LinhaStr(),
                    Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                    FieldbyName('CENTRO').asString + ' - ' +
                    GlebaDesc(FieldbyName('CENTRO').asString);

                tcentro := FieldbyName('CENTRO').asString;

                while Not Eof and (tcentro = FieldbyName('CENTRO').asString) do
                begin
                  NumCol := 1;
                  oaux.IncLocalLinha();

                  NumCol := 1;
                  if trim(FieldbyName('NUM_MOD').asString) <> '' then
                  begin
                    LinhaMod := oaux.LinhaStr();
                    with Range[Letras[NumCol] + oaux.LinhaStr(),
                      Letras[NumCol + 11] + oaux.LinhaStr()].Font do
                    begin
                      Name := 'Arial';
                      Bold := true;
                      Size := 8;
                      Color := cor_invest;
                      // ThemeColor := xlThemeColorAccent5;
                      // TintAndShade := -0.249977111117893;

                    end;
                    Range[Letras[NumCol] + oaux.LinhaStr(),
                      Letras[NumCol] + oaux.LinhaStr()].Value2 := '     ' +
                      '   ' + ModeloDesc(FieldbyName('NUM_MOD').asString)
                  end
                  else

                  begin
                    with Range[Letras[NumCol] + oaux.LinhaStr(),
                      Letras[NumCol + 2] + oaux.LinhaStr()].Font do
                    begin
                      Name := 'Arial';
                      Bold := true;
                      Size := 8;
                      Color := cor_invest;
                    end;
                    Range[Letras[NumCol] + oaux.LinhaStr(),
                      Letras[NumCol] + oaux.LinhaStr()].Value2 := '        ' +
                      oaux.LinhaProduto(FieldbyName('PROD').asString,
                      FieldbyName('AREA').asFloat);

                    oaux.IncLocalLinha();
                    NumCol := 1;
                    with Range[Letras[NumCol] + oaux.LinhaStr(),
                      Letras[NumCol + 2] + oaux.LinhaStr()].Font do
                    begin
                      Name := 'Arial';
                      Bold := true;
                      Size := 8;
                      Color := cor_invest;
                    end;
                    if FieldbyName('PROD').asString <> '  1' then
                    begin
                      Range[Letras[NumCol] + oaux.LinhaStr(),
                        Letras[NumCol] + oaux.LinhaStr()].Value2 := '        ' +
                        oaux.LinhaProducao
                        ((FieldbyName('Saida').asFloat + FieldbyName('QUANT')
                        .asFloat), FieldbyName('AREA').asFloat);
                    end
                    else
                    begin
                      Range[Letras[NumCol] + oaux.LinhaStr(),
                        Letras[NumCol] + oaux.LinhaStr()].Value2 := '        ' +
                        oaux.LinhaProducao
                        ((FieldbyName('Saida').asFloat +
                        FieldbyName('QUANT').asFloat),
                        FieldbyName('AREA').asFloat);
                    end;
                    if FieldbyName('QUANT').asFloat <> 0 then
                    begin
                      oaux.IncLocalLinha();
                      NumCol := 1;
                      with Range[Letras[NumCol] + oaux.LinhaStr(),
                        Letras[NumCol + 2] + oaux.LinhaStr()].Font do
                      begin
                        Name := 'Arial';
                        Bold := true;
                        Size := 8;
                        Color := cor_invest;
                      end;
                      if FieldbyName('PROD').asString <> '  1' then
                      begin
                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 := '        '
                          + oaux.LinhaParceria(FieldbyName('Saida').asFloat,
                          FieldbyName('QUANT').asFloat);
                      end
                      else
                      begin
                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 := '        '
                          + oaux.LinhaParceria
                          (FieldbyName('Saida').asFloat,
                          FieldbyName('QUANT').asFloat);
                      end;
                    end;
                    NumCol := 2;
                    LinhaMod := oaux.LinhaStr();
                  end;
                  tipoprod := false;
                  tnummod := FieldbyName('NUM_MOD').asString +
                    FieldbyName('PROD').asString;
                  while (tsetatual = FieldbyName('SETOR').asString) and
                    Not Eof and (tcentro = FieldbyName('CENTRO').asString) and
                    (tnummod = FieldbyName('NUM_MOD').asString +
                    FieldbyName('PROD').asString) do
                  begin

                    if (trim(FieldbyName('NUM_MOD').asString) <> '') then
                    begin
                      oaux.IncLocalLinha();
                      NumCol := 1;
                      with Range[Letras[NumCol] + oaux.LinhaStr(),
                        Letras[NumCol + 12] + oaux.LinhaStr()].Font do
                      begin
                        Name := 'Arial';
                        Size := 8;
                        Color := cor_invest;
                      end;
                      NumCol := 1;

                      Range[Letras[NumCol] + oaux.LinhaStr(),
                        Letras[NumCol] + oaux.LinhaStr()].Value2 := '       ' +
                        '        ' +
                        ServicoDesc(FieldbyName('CodSer').asString);
                      tcodser := FieldbyName('CODSER').asString;
                      totInsumos := 0;
                      totsaldo := 0;
                      while ((not Eof) and (tsetatual = FieldbyName('SETOR')
                        .asString) and (tcentro = FieldbyName('CENTRO')
                        .asString) and (tnummod = FieldbyName('NUM_MOD')
                        .asString + FieldbyName('PROD')
                        .asString) and (tcodser = FieldbyName('CODSER')
                        .asString)) do
                      begin
                        totsaldo := totsaldo + FieldbyName('saida').asFloat;
                        if FieldbyName('ICODSER').asInteger = 1 then
                        begin
                          NumCol := 3;
                          Range[Letras[NumCol] + oaux.LinhaStr(),
                            Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                            FieldbyName('Quant').asFloat;
                          NumCol := 4;
                          Range[Letras[NumCol] + oaux.LinhaStr(),
                            Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                            FieldbyName('saida').asFloat;

                          if FieldbyName('Quant').asFloat > 1 then
                          begin
                            NumCol := 5;
                            Range[Letras[NumCol] + oaux.LinhaStr(),
                              Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                              checkstrtofloat
                              (floattostrf((FieldbyName('sAIDA').asFloat /
                              FieldbyName('Quant').asFloat), ffnumber, 13, 5));
                          end;
                        end
                        else if (FieldbyName('ICODSER').asInteger = 2) or
                          (FieldbyName('ICODSER').asInteger = 3) then
                        begin
                          totInsumos := totInsumos +
                            FieldbyName('saida').asFloat;
                        end
                        else if FieldbyName('ICODSER').asInteger = 4 then
                        begin
                          NumCol := 7;
                          Range[Letras[NumCol] + oaux.LinhaStr(),
                            Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                            FieldbyName('saida').asFloat;
                        end
                        else if FieldbyName('ICODSER').asInteger = 5 then
                        begin
                          NumCol := 8;
                          Range[Letras[NumCol] + oaux.LinhaStr(),
                            Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                            FieldbyName('saida').asFloat;
                        end
                        else if FieldbyName('ICODSER').asInteger = 11 then
                        // valores rateio db e cr
                        begin
                          NumCol := 9;
                          Range[Letras[NumCol] + oaux.LinhaStr(),
                            Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                            FieldbyName('saida').asFloat;
                        end
                        else if FieldbyName('ICODSER').asInteger = 21 then
                        // valores receitas
                        begin
                          NumCol := 2;
                          Range[Letras[NumCol] + oaux.LinhaStr(),
                            Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                            FieldbyName('saida').asFloat;
                        end;
                        QrMov.Next;
                      end;
                      if totInsumos <> 0 then
                      begin
                        NumCol := 6;
                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                          totInsumos;
                        totInsumos := 0;
                      end;
                      if totsaldo <> 0 then
                      begin
                        NumCol := 10;
                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 := totsaldo;
                        totsaldo := 0;
                      end;
                    end
                    else
                    begin

                      tliteral := oaux.LinhaProdutividade
                        (QrMov.FieldbyName('PROD').asString,
                        QrMov.FieldbyName('Saida').asFloat +
                        QrMov.FieldbyName('Quant').asFloat,
                        QrMov.FieldbyName('Area').asFloat,
                        QrMov.FieldbyName('PROD_ANT1').asFloat,
                        QrMov.FieldbyName('Area_Ant1').asFloat);
                      if tliteral <> '' then
                      begin
                        oaux.IncLocalLinha();
                        NumCol := 1;
                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 := '        '
                          + tliteral;
                        with Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol + 1] + oaux.LinhaStr()].Font do
                        begin
                          Name := 'Arial';
                          Size := 8;
                          Color := cor_invest;
                        end;
                      end;
                      tliteral := oaux.LinhaTipoProduto
                        (QrMov.FieldbyName('PROD').asString,
                        QrMov.FieldbyName('BULK_KG').asFloat,
                        QrMov.FieldbyName('FINO').asFloat,
                        QrMov.FieldbyName('DALTON').asFloat,
                        QrMov.FieldbyName('PO').asFloat);
                      if tliteral <> '' then
                      begin
                        oaux.IncLocalLinha();
                        NumCol := 1;
                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 := '        '
                          + tliteral;
                        with Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol + 1] + oaux.LinhaStr()].Font do
                        begin
                          Name := 'Arial';
                          Size := 8;
                          Color := cor_invest;
                        end;
                      end;


                      if QrMov.FieldbyName('QUANT').asFloat <> 0 then
                      begin
                        oaux.IncLocalLinha();

                        NumCol := 1;

                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 := '        '
                          + 'Parceiro:' + ParceiroPelaGleba
                          (FieldbyName('Centro').asString, (dataparc - 5));

                        with Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol + 2] + oaux.LinhaStr()].Font do
                        begin
                          Name := 'Arial';
                          Size := 8;
                          Color := cor_invest;
                        end;
                      end;
                      QrMov.Next;
                      LinhaMod := oaux.LinhaStr();
                    end;

                  end;
                  NumCol := 2;
                  contServ := strtoint(LinhaMod) - strtoint(LinhaCentro);
                  if LinhaMod <> oaux.LinhaStr() then
                  begin
                    NumCol := 2;
                    Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
                      .FormulaR1C1 := '=SUM(R[1]C:R[' +
                      inttostr(contServ) + ']C)';

                    NumCol := 4;
                    Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
                      .FormulaR1C1 := '=SUM(R[1]C:R[' +
                      inttostr(contServ) + ']C)';

                    for NumCol := 6 to 10 do
                      Range[Letras[NumCol] + LinhaMod,
                        Letras[NumCol] + LinhaMod].FormulaR1C1 :=
                        '=SUM(R[1]C:R[' + inttostr(contServ) + ']C)';

                    LSomaCentro.Add('R[' + inttostr(contServ) + ']C');

                    contServ := oaux.linhas - strtoint(LinhaMod);
                    NumCol := 2;
                    Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
                      .FormulaR1C1 := '=SUM(R[1]C:R[' +
                      inttostr(contServ) + ']C)';
                    NumCol := 4;
                    Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
                      .FormulaR1C1 := '=SUM(R[1]C:R[' +
                      inttostr(contServ) + ']C)';

                    for NumCol := 6 to 10 do
                      Range[Letras[NumCol] + LinhaMod,
                        Letras[NumCol] + LinhaMod].FormulaR1C1 :=
                        '=SUM(R[1]C:R[' + inttostr(contServ) + ']C)';

                  end;
                end;
                NumCol := 2;
                // contServ := strtoint(LinhaCentro) - strtoint(LinhaSet);
                if (LinhaCentro <> oaux.LinhaStr()) and (LSomaCentro.Count > 0)
                then
                begin
                  tcampo := '=SUM(';
                  for i := 0 to (LSomaCentro.Count - 1) do
                  begin
                    if i <> 0 then
                      tcampo := tcampo + '+';
                    tcampo := tcampo + LSomaCentro.Strings[i];
                  end;
                  tcampo := tcampo + ')';
                  NumCol := 2;
                  Range[Letras[NumCol] + LinhaCentro,
                    Letras[NumCol] + LinhaCentro].FormulaR1C1 := tcampo;
                  NumCol := 4;
                  Range[Letras[NumCol] + LinhaCentro,
                    Letras[NumCol] + LinhaCentro].FormulaR1C1 := tcampo;
                  for NumCol := 6 to 10 do
                    Range[Letras[NumCol] + LinhaCentro,
                      Letras[NumCol] + LinhaCentro].FormulaR1C1 := tcampo;

                  contServ := strtoint(LinhaCentro) - strtoint(LinhaSet);
                  ListaSoma.Add('R[' + inttostr(contServ) + ']C');
                  contServ := strtoint(LinhaCentro) - strtoint(linhaSomaInvest);
                  LSomaInvest.Add('R[' + inttostr(contServ) + ']C');

                  LSomaCentro.Clear;
                  oaux.IncLocalLinha();

                end;
              end;

              if LSomaCentro.Count > 0 then
              begin
                tcampo := '=SUM(';
                for i := 0 to (LSomaCentro.Count - 1) do
                begin
                  if i <> 0 then
                    tcampo := tcampo + '+';
                  tcampo := tcampo + LSomaCentro.Strings[i];
                end;
                tcampo := tcampo + ')';
                NumCol := 2;
                Range[Letras[NumCol] + LinhaCentro,
                  Letras[NumCol] + LinhaCentro].FormulaR1C1 := tcampo;

                NumCol := 4;
                Range[Letras[NumCol] + LinhaCentro,
                  Letras[NumCol] + LinhaCentro].FormulaR1C1 := tcampo;
                for NumCol := 6 to 10 do
                  Range[Letras[NumCol] + LinhaCentro,
                    Letras[NumCol] + LinhaCentro].FormulaR1C1 := tcampo;
                contServ := strtoint(LinhaCentro) - strtoint(LinhaSet);
                ListaSoma.Add('R[' + inttostr(contServ) + ']C');
                contServ := strtoint(LinhaCentro) - strtoint(linhaSomaInvest);
                LSomaInvest.Add('R[' + inttostr(contServ) + ']C');
                LSomaCentro.Clear;
                tcampo := '';
              end;
            end;
            if LSomaInvest.Count > 0 then
            begin
              tcampo := '=SUM(';
              for i := 0 to (LSomaInvest.Count - 1) do
              begin
                if i <> 0 then
                  tcampo := tcampo + '+';
                tcampo := tcampo + LSomaInvest.Strings[i];
              end;
              tcampo := tcampo + ')';
              NumCol := 2;
              Range[Letras[NumCol] + linhaSomaInvest,
                Letras[NumCol] + linhaSomaInvest].FormulaR1C1 := tcampo;
              NumCol := 4;
              Range[Letras[NumCol] + linhaSomaInvest,
                Letras[NumCol] + linhaSomaInvest].FormulaR1C1 := tcampo;
              for NumCol := 6 to 10 do
                Range[Letras[NumCol] + linhaSomaInvest,
                  Letras[NumCol] + linhaSomaInvest].FormulaR1C1 := tcampo;

              LSomaInvest.Clear;
              tcampo := '';
            end;

          end;

          if ListaSoma.Count > 0 then
          begin
            tcampo := '=SUM(';
            for i := 0 to (ListaSoma.Count - 1) do
            begin
              if i <> 0 then
                tcampo := tcampo + '+';
              tcampo := tcampo + ListaSoma.Strings[i];
            end;
            tcampo := tcampo + ')';
            NumCol := 2;
            Range[Letras[NumCol] + LinhaSet, Letras[NumCol] + LinhaSet]
              .FormulaR1C1 := tcampo;

            NumCol := 4;
            Range[Letras[NumCol] + LinhaSet, Letras[NumCol] + LinhaSet]
              .FormulaR1C1 := tcampo;
            for NumCol := 6 to 10 do
              Range[Letras[NumCol] + LinhaSet, Letras[NumCol] + LinhaSet]
                .FormulaR1C1 := tcampo;

            ListaSoma.Clear;
            tcampo := '';
          end;

        end;
        // Next;

        if oaux.LocalLinha > 0 then
        begin
          Inc(oaux.LocalLinha, 1);
          oaux.Formate();
        end;

        // esconda a coluna com os dados dos serviços...
        with ActiveWorkBook.Sheets[oaux.indset] as _workSheet do
        begin
          // ocultar as colunas de detalhe
          // NumCol := 3;
          with Range[Letras[3] + '1', Letras[3] + '1'] do
            EntireColumn.Hidden := true;
          // NumCol := 5;
          with Range[Letras[5] + '1', Letras[5] + '1'] do
            EntireColumn.Hidden := true;
          // coluna de rateios
          with Range[Letras[9] + '1', Letras[9] + '1'] do
            EntireColumn.Delete(ssLeft);

          if (rgRelatorio.ItemIndex = 2) then // só investimento
          begin // deletar coluna rateio
            // receitas
            with Range[Letras[2] + '1', Letras[2] + '1'] do
              EntireColumn.Delete(ssLeft);
          end;

        end;

        Inc(oaux.indset, 1);
        QrSetores.Next;
      end;

      /// Lancamento do resumo das fazendas
      if (ListaPlanilha.Count > 0) then
      begin
        // acrescenta planilha antes da primeira
        Sheets.Add(Sheets[1] as _workSheet, NULL, 1, EmptyParam, LCID);
        with ActiveWorkBook.Sheets[1] as _workSheet do
        begin
          PageSetUp.Orientation := xlPortrait;

          PageSetUp.LeftMargin := CentimetersToPoints(0.3);
                // padrão é 1.3
          PageSetUp.RightMargin := CentimetersToPoints(0.3);


          PageSetUp.TopMargin := InchesToPoints(0.511811023622047);
          PageSetUp.BottomMargin := InchesToPoints(0.511811023622047);

          oaux.ColInicio := 1;
          oaux.ColFim := 10;
          oaux.fatorincremento := 49;

          oaux.incremento := oaux.fatorincremento;

          oaux.linhas := 2;
          // tamanho da 1.coluna
          NumCol := 1;
          Range[Letras[NumCol] + oaux.LinhaStr(),
            Letras[NumCol] + oaux.LinhaStr()].ColumnWidth := 28;

          // tamanho das colunas numericas
          Inc(NumCol);
          Range[Letras[NumCol] + oaux.LinhaStr(), Letras[NumCol + 11] +
            oaux.LinhaStr()].ColumnWidth := 11;

        //  reduz o tamanho datas fontes
          with Range[Letras[1] + oaux.LinhaStr(),
            Letras[13] + oaux.LinhaStr()].Font do
          begin
            //Name := 'Arial';
            //Bold := true;
              Size := 8;
          end;


          for NumCol := 2 to 4 do
            Range[Letras[NumCol] + oaux.LinhaStr(),
              Letras[NumCol] + oaux.LinhaStr()].EntireColumn.NumberFormat :=
              '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';
          NumCol := 5;
          Range[Letras[NumCol] + oaux.LinhaStr(),
            Letras[NumCol] + oaux.LinhaStr()].EntireColumn.NumberFormat :=
            '_(* #.##0,00000_);_(* (#.##0,00000);_(* ""-""??_);_(@_)';
          for NumCol := 6 to 10 do
            Range[Letras[NumCol] + oaux.LinhaStr(),
              Letras[NumCol] + oaux.LinhaStr()].EntireColumn.NumberFormat :=
              '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';

          // Titulo da Empresa
          oaux.linhas := 1;

          NumCol := 1;
          Range[Letras[NumCol] + oaux.LinhaStr(),
            Letras[NumCol] + oaux.LinhaStr()].Value2 := dmadofinan.UD_NOMEFIRMA;

          with Range[Letras[NumCol] + oaux.LinhaStr(),
            Letras[NumCol] + oaux.LinhaStr()].Font do
          begin
            Name := 'Arial';
            Bold := true;
            Size := 12;
          end;

          // Titulo do Relatorio e Periodo
          Inc(oaux.linhas);
          Range[Letras[NumCol] + oaux.LinhaStr(),
            Letras[NumCol] + oaux.LinhaStr()].Value2 := titulorel;

          NumCol := 4;

          Range[Letras[NumCol] + oaux.LinhaStr(),
            Letras[NumCol] + oaux.LinhaStr()].Value2 := 'Periodo:' +
            DataExtendida(data1) + '  a  ' + DataExtendida(data2);
          with Range[Letras[1] + oaux.LinhaStr(),
            Letras[NumCol] + oaux.LinhaStr()].Font do
          begin
            Name := 'Arial';
            Bold := true;
            Size := 10;
          end;

          // oaux.linhas := 3;
          // oaux.InicioPagina := oaux.linhas + 1;

          tdescSetor := 'EMPRESA ';
          oaux.SubTitulo := tdescSetor + ' (MLSA) ';
          oaux.NumPagina := 1;
          oaux.NomeRelatorio := titulorel;
          // nome da planilha excel

          oaux.Setor := tdescSetor;
          // numero da planilha
          oaux.indset := 1;
          // linha do cabecallho

          oaux.Cabecalho();
          oaux.FormateLinhaCorrente;
          oaux.LocalLinha := 0;

          Name := 'Resumo';

          ListaTipoRel := TStringList.Create;
          ListaTipoRel.Add('RESULTADO FLUXO DE CAIXA   ');
          ListaTipoRel.Add('RESULTADOS ECONOMICOS DIRETOS');
          ListaTipoRel.Add('INVESTIMENTOS   ');

          for j := 0 to ListaTipoRel.Count - 1 do
          begin

            NumCol := 1;
            if j = 2 then
            begin
              with Range[Letras[oaux.ColInicio] + oaux.LinhaStr(),
                Letras[oaux.ColFim] + oaux.LinhaStr()].Font do
              begin
                Name := 'Arial';
                Bold := true;
                Size := 8;
                Color := cor_invest;
              end;
            end
            else
              with Range[Letras[NumCol] + oaux.LinhaStr(),
                Letras[NumCol + 11] + oaux.LinhaStr()].Font do
              begin
                Name := 'Arial';
                Bold := true;
                Size := 8;
              end;

            // Linha da Totalização Geral ()
            Range[Letras[NumCol] + oaux.LinhaStr(),
              Letras[NumCol] + oaux.LinhaStr()].Value2 := ListaTipoRel[j];

            oaux.FormateLinhaCorrente;

            linhaini := oaux.linhas;
            oaux.IncLocalLinha();
            // Inc(oaux.linhas);

            ind := 0;
            contServ := 0;
            for i := 0 to ListaPlanilha.Count - 1 do
            begin
              // Linha da Totalização Geral ()
              NumCol := 1;
              if j = 0 then
              begin
                if (TMarcaLinha(ListaPlanilha.Objects[i]).fluxo = -1) then
                  continue;
                ind := TMarcaLinha(ListaPlanilha.Objects[i]).fluxo -
                  oaux.linhas;
              end
              else if j = 1 then
              begin
                if (TMarcaLinha(ListaPlanilha.Objects[i]).economico = -1) then
                  continue;
                ind := TMarcaLinha(ListaPlanilha.Objects[i]).economico -
                  oaux.linhas;
              end
              else if j = 2 then
              begin
                if (TMarcaLinha(ListaPlanilha.Objects[i]).investimento = -1)
                then
                  continue;
                ind := TMarcaLinha(ListaPlanilha.Objects[i]).investimento -
                  oaux.linhas;
                with Range[Letras[oaux.ColInicio] + oaux.LinhaStr(),
                  Letras[oaux.ColFim] + oaux.LinhaStr()].Font do
                begin
                  //Name := 'Arial';
                  //Size := 8;
                  Color := cor_invest;
                end;
              end
              else
                continue;

              with Range[Letras[oaux.ColInicio] + oaux.LinhaStr(),
                  Letras[oaux.ColFim] + oaux.LinhaStr()].Font do
                begin
                  Name := 'Arial';
                  Size := 8;
                  //Color := cor_invest;
                end;


              Range[Letras[NumCol] + oaux.LinhaStr(),
                Letras[NumCol] + oaux.LinhaStr()].Value2 := ListaPlanilha[i];

              NumCol := 2;
              Range[Letras[NumCol] + oaux.LinhaStr(),
                Letras[NumCol] + oaux.LinhaStr()].FormulaR1C1 := '=' + '''' +
                CompleteDireita(ListaPlanilha[i], 25) + '''!R[' +
                inttostr(ind) + ']C';
              NumCol := 4;
              Range[Letras[NumCol] + oaux.LinhaStr(),
                Letras[NumCol] + oaux.LinhaStr()].FormulaR1C1 := '=' + '''' +
                CompleteDireita(ListaPlanilha[i], 25) + '''!R[' +
                inttostr(ind) + ']C';
              NumCol := 6;
              Range[Letras[NumCol] + oaux.LinhaStr(),
                Letras[NumCol] + oaux.LinhaStr()].FormulaR1C1 := '=' + '''' +
                CompleteDireita(ListaPlanilha[i], 25) + '''!R[' +
                inttostr(ind) + ']C';
              NumCol := 7;
              Range[Letras[NumCol] + oaux.LinhaStr(),
                Letras[NumCol] + oaux.LinhaStr()].FormulaR1C1 := '=' + '''' +
                CompleteDireita(ListaPlanilha[i], 25) + '''!R[' +
                inttostr(ind) + ']C';
              NumCol := 8;
              Range[Letras[NumCol] + oaux.LinhaStr(),
                Letras[NumCol] + oaux.LinhaStr()].FormulaR1C1 := '=' + '''' +
                CompleteDireita(ListaPlanilha[i], 25) + '''!R[' +
                inttostr(ind) + ']C';
              NumCol := 9;
              Range[Letras[NumCol] + oaux.LinhaStr(),
                Letras[NumCol] + oaux.LinhaStr()].FormulaR1C1 := '=' + '''' +
                CompleteDireita(ListaPlanilha[i], 25) + '''!R[' +
                inttostr(ind) + ']C';
              NumCol := 10;
              Range[Letras[NumCol] + oaux.LinhaStr(),
                Letras[NumCol] + oaux.LinhaStr()].FormulaR1C1 := '=' + '''' +
                CompleteDireita(ListaPlanilha[i], 25) + '''!R[' + inttostr(ind)
                + ']C[-1]';

              Inc(contServ, 1);

              // para efeito de acertar o numero guia da soma, se houver mudança de pagina devo acrestar +
              // 2 linhas;
              if (oaux.IncLocalLinha()) then
                 Inc(contServ, 2);
            end;


            // totais
            LinhaMod := inttostr(linhaini);
            NumCol := 2;
            Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
              .FormulaR1C1 := '=SUM(R[1]C:R[' + inttostr(contServ) + ']C)';
            NumCol := 4;
            Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
              .FormulaR1C1 := '=SUM(R[1]C:R[' + inttostr(contServ) + ']C)';

            NumCol := 6;
            Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
              .FormulaR1C1 := '=SUM(R[1]C:R[' + inttostr(contServ) + ']C)';

            NumCol := 7;
            Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
              .FormulaR1C1 := '=SUM(R[1]C:R[' + inttostr(contServ) + ']C)';
            NumCol := 8;
            Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
              .FormulaR1C1 := '=SUM(R[1]C:R[' + inttostr(contServ) + ']C)';
            NumCol := 9;
            Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
              .FormulaR1C1 := '=SUM(R[1]C:R[' + inttostr(contServ) + ']C)';

            NumCol := 10;
            Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
              .FormulaR1C1 := '=SUM(R[1]C:R[' + inttostr(contServ) + ']C)';
            if (j < ListaTipoRel.Count - 1) then
                oaux.IncLocalLinha();

          end;
          // oaux.IncLocalLinha();
        end;

        oaux.Formate;
        with ActiveWorkBook.Sheets[oaux.indset] as _workSheet do
        begin
          with Range[Letras[3] + '1', Letras[3] + '1'] do
            EntireColumn.Hidden := true;
          with Range[Letras[5] + '1', Letras[5] + '1'] do
            EntireColumn.Hidden := true;
          with Range[Letras[9] + '1', Letras[9] + '1'] do
            EntireColumn.Delete(ssLeft);

        end;

      end;
      // Visible[LCID] := false;
      if (cbSetores.ItemIndex > -1) then
      begin
        tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;
        prefixoexcel := 'Faz_' + tsetor + '_' + prefixoexcel;
      end;

      if (rgAnalitico.ItemIndex = 0) then
        prefixoexcel := 'ANA_' + prefixoexcel
      else
        prefixoexcel := 'SINT_' + prefixoexcel;

      txls := ExtractFilePAth(ParamStr(0)) + prefixoexcel +
        copy(formatDataArquivo(StrToDate(medDataDe.Text)), 1, 7) + '_a_' +
        copy(formatDataArquivo(StrToDate(medDataAte.Text)), 1, 7) + '.xls';
      SaveDialog1.FileName := txls;
      if saveDialog1.Execute then
      begin
        txls := saveDialog1.FileName;
        if FileExists(txls) = true then
          DeleteFile(txls);
        pFileName := txls;
        ActiveWorkBook.SaveAs(pFileName, xlNormal, EmptyParam, EmptyParam,
          false, false, xlExclusive, EmptyParam, true, EmptyParam, EmptyParam,
          EmptyParam, LCID);
      end
      else
        ActiveWorkBook.Close(false, EmptyParam, EmptyParam, LCID);
      Quit;

    except
      ListaSoma.Free;
      LSomaCentro.Free;
      Quit;
      Disconnect;
      ShowMessage('Erro ln 2215');
      result := false;
      exit;
    end;
    ListaSoma.Free;
    LSomaCentro.Free;
    Disconnect;

  end;
  result := true;

end;

function TFrm3SelCompleto.Tabelas_Relatorio(oQuery, QrMov,
  QrSetores: TadoDataSet): Boolean;
var
  tfiltro_Exp, tsetor: string;
  data1, data2, dataparc: TDateTime;
  orrayfiltro: TStrings;
  ind: integer;
  adosintetico: TadoDataSet;
  centrovelho, centronovo: string;
begin
  tfiltro_Exp := '';
  if (medDataDe.Text <> '  /  /    ') and (medDataAte.Text <> '  /  /    ') then
  begin

    data1 := StrToDate(medDataDe.Text);
    data2 := StrToDate(medDataAte.Text);
  end;
  dataparc := data2;

  tsetor := '';
  if (cbSetores.ItemIndex > -1) then
    tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;

  orrayfiltro := TStringList.Create;
  orrayfiltro := descomprime(Edit1.Text);

  if RadioGroup1.ItemIndex = 0 then
  begin
    for ind := 0 to orrayfiltro.Count - 1 do
    begin
      tfiltro_Exp := tfiltro_Exp + ' (CODSER = ''' + orrayfiltro[ind] + ''' ) ';
      if (ind < orrayfiltro.Count - 1) then
        tfiltro_Exp := tfiltro_Exp + ' OR ';
    end;
  end
  else if RadioGroup1.ItemIndex = 1 then
  begin
    for ind := 0 to orrayfiltro.Count - 1 do
    begin

      tfiltro_Exp := tfiltro_Exp + ' (NUM_MOD = ''' + orrayfiltro[ind]
        + ''' ) ';
      if (ind < orrayfiltro.Count - 1) then
        tfiltro_Exp := tfiltro_Exp + ' OR ';
    end;
  end
  else if RadioGroup1.ItemIndex = 2 then
  begin
    for ind := 0 to orrayfiltro.Count - 1 do
    begin
      if Length(orrayfiltro[ind]) = 5 then
      begin
        tfiltro_Exp := tfiltro_Exp + '( (NUM_MOD = ''' + copy(orrayfiltro[ind],
          1, 2) + '''   ) AND ' + ' (CODSER = ''' + copy(orrayfiltro[ind], 3, 3)
          + ''' )) ';
      end
      else if Length(orrayfiltro[ind]) = 3 then
      begin
        tfiltro_Exp := tfiltro_Exp + ' (CODSER = ''' + orrayfiltro[ind]
          + ''' ) ';
      end
      else if Length(orrayfiltro[ind]) = 2 then
      begin
        tfiltro_Exp := tfiltro_Exp + ' (NUM_MOD = ''' + orrayfiltro[ind]
          + ''' ) ';
      end
      else
        continue;

      if (ind < orrayfiltro.Count - 1) then
        tfiltro_Exp := tfiltro_Exp + ' OR ';
    end;
  end;

  if tfiltro_Exp <> '' then
  begin
    if oRelGerencial.TableProv.Filter <> '' then
      oRelGerencial.TableProv.Filter := oRelGerencial.TableProv.Filter + ' AND '
        + tfiltro_Exp
    else
      oRelGerencial.TableProv.Filter := tfiltro_Exp;
  end;

  if (oRelGerencial.TableProv.Filter <> '') then
    oRelGerencial.TableProv.Filtered := true;

  if (rgAnalitico.ItemIndex = 0) then
  begin
    oRelGerencial.TableProv.Sort :=
      'SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER';
    with oRelGerencial.TableProv do
    begin
      First;
      while not Eof do
      begin
        QrMov.Append;
        QrMov.FieldbyName('SETOR').asString := FieldbyName('SETOR').asString;
        QrMov.FieldbyName('CENTRO').asString := FieldbyName('CENTRO').asString;
        QrMov.FieldbyName('NUM_MOD').asString := FieldbyName('NUM_MOD')
          .asString;
        QrMov.FieldbyName('CODSER').asString := FieldbyName('CODSER').asString;
        QrMov.FieldbyName('PROD').asString := FieldbyName('PROD').asString;
        QrMov.FieldbyName('ICODSER').asInteger := FieldbyName('ICODSER')
          .asInteger;
        QrMov.FieldbyName('NATUREZA').asString :=
          FieldbyName('Natureza').asString;
        while not Eof and
          (QrMov.FieldbyName('SETOR').asString = FieldbyName('SETOR').asString)
          and (QrMov.FieldbyName('CENTRO').asString = FieldbyName('CENTRO')
          .asString) and (QrMov.FieldbyName('NUM_MOD').asString = FieldbyName
          ('NUM_MOD').asString) and
          (QrMov.FieldbyName('CODSER').asString = FieldbyName('CODSER')
          .asString) and
          (QrMov.FieldbyName('PROD').asString = FieldbyName('PROD').asString)
          and (QrMov.FieldbyName('ICODSER').asInteger = FieldbyName('ICODSER')
          .asInteger) and
          (QrMov.FieldbyName('NATUREZA').asString = FieldbyName
          ('Natureza').asString)

          do
        begin
          QrMov.FieldbyName('SAIDA').asFloat := QrMov.FieldbyName('SAIDA')
            .asFloat + FieldbyName('SAIDA').asFloat;
          QrMov.FieldbyName('QUANT').asFloat := QrMov.FieldbyName('QUANT')
            .asFloat + FieldbyName('QUANT').asFloat;
          QrMov.FieldbyName('AREA').asFloat := QrMov.FieldbyName('AREA').asFloat
            + FieldbyName('AREA').asFloat;

          QrMov.FieldbyName('PROD_ANT1').asFloat :=
            QrMov.FieldbyName('PROD_ANT1').asFloat +
            FieldbyName('PROD_ANT1').asFloat;
          QrMov.FieldbyName('AREA_ANT1').asFloat :=
            QrMov.FieldbyName('AREA_ANT1').asFloat +
            FieldbyName('AREA_ANT1').asFloat;

          QrMov.FieldbyName('BULK_KG').asFloat :=
            QrMov.FieldbyName('BULK_KG').asFloat +
            FieldbyName('BULK_KG').asFloat;

          QrMov.FieldbyName('FINO').asFloat :=
            QrMov.FieldbyName('FINO').asFloat +
            FieldbyName('FINO').asFloat;

           QrMov.FieldbyName('DALTON').asFloat :=
            QrMov.FieldbyName('DALTON').asFloat +
            FieldbyName('DALTON').asFloat;

          QrMov.FieldbyName('PO').asFloat :=
            QrMov.FieldbyName('PO').asFloat +
            FieldbyName('PO').asFloat;



          Next;
        end;
        QrMov.Post;
      end;

    end;

  end
  else
  begin // no agrupar os centros

    adosintetico := GlebasdeProducao('  1');
    oRelGerencial.TableProv.Sort :=
      'SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER,NATUREZA';
    with oRelGerencial.TableProv do
    begin
      First;
      // relatorio Sintético...
      //
      while not Eof do
      begin
        centrovelho := FieldbyName('CENTRO').asString;
        centronovo := FieldbyName('CENTRO').asString;
        adosintetico.Filter := '(CENTRO = ''' + FieldbyName('CENTRO')
          .asString + ''')';
        adosintetico.Filtered := true;
        if adosintetico.RecordCount > 0 then
        begin
          centronovo := copy(FieldbyName('SETOR').asString, 1, 2) + '00';
          QrMov.Filter := '(CENTRO = ''' + centronovo + ''' ) ' +
            ' and (SETOR = ''' + FieldbyName('SETOR').asString + ''' )  ' +
            ' and (NUM_MOD = ''' + FieldbyName('NUM_MOD').asString + ''')  ' +
            ' and (CODSER = ''' + FieldbyName('CODSER').asString + ''')  ' +
            ' and (PROD = ''' + FieldbyName('PROD').asString + ''' )  ' +
            ' and (ICODSER = ' + FieldbyName('ICODSER').asString + ' )  ' +
            ' and (NATUREZA = ''' + FieldbyName('NATUREZA').asString + ''' )  ';
          QrMov.Filtered := true;
          if (QrMov.RecordCount = 0) then
          begin

            QrMov.Append;
            QrMov.FieldbyName('DESCRICAO_GERAL').asString :=
              'CENTROS PRODUÇÃO CACAU';
          end
          else
          begin
            QrMov.edit;
          end;
        end
        else
          QrMov.Append;

        if QrMov.State in [dsInsert] then
        begin
          QrMov.FieldbyName('SETOR').asString := FieldbyName('SETOR').asString;
          QrMov.FieldbyName('CENTRO').asString := centronovo;
          QrMov.FieldbyName('NUM_MOD').asString :=
            FieldbyName('NUM_MOD').asString;
          QrMov.FieldbyName('CODSER').asString := FieldbyName('CODSER')
            .asString;
          QrMov.FieldbyName('PROD').asString := FieldbyName('PROD').asString;
          QrMov.FieldbyName('ICODSER').asInteger := FieldbyName('ICODSER')
            .asInteger;
          QrMov.FieldbyName('NATUREZA').asString :=
            FieldbyName('Natureza').asString;

        end;
        while not Eof and
          (QrMov.FieldbyName('SETOR').asString = FieldbyName('SETOR').asString)
          and (centrovelho = FieldbyName('CENTRO').asString) and
          (QrMov.FieldbyName('NUM_MOD').asString = FieldbyName('NUM_MOD')
          .asString) and
          (QrMov.FieldbyName('CODSER').asString = FieldbyName('CODSER')
          .asString) and
          (QrMov.FieldbyName('PROD').asString = FieldbyName('PROD').asString)
          and (QrMov.FieldbyName('ICODSER').asInteger = FieldbyName('ICODSER')
          .asInteger) and
          (QrMov.FieldbyName('NATUREZA').asString = FieldbyName
          ('Natureza').asString)

          do
        begin
          QrMov.FieldbyName('SAIDA').asFloat := QrMov.FieldbyName('SAIDA')
            .asFloat + FieldbyName('SAIDA').asFloat;
          QrMov.FieldbyName('QUANT').asFloat := QrMov.FieldbyName('QUANT')
            .asFloat + FieldbyName('QUANT').asFloat;
          QrMov.FieldbyName('AREA').asFloat := QrMov.FieldbyName('AREA').asFloat
            + FieldbyName('AREA').asFloat;
          QrMov.FieldbyName('PROD_ANT1').asFloat :=
            QrMov.FieldbyName('PROD_ANT1').asFloat +
            FieldbyName('PROD_ANT1').asFloat;
          QrMov.FieldbyName('AREA_ANT1').asFloat :=
            QrMov.FieldbyName('AREA_ANT1').asFloat +
            FieldbyName('AREA_ANT1').asFloat;

          QrMov.FieldbyName('BULK_KG').asFloat :=
            QrMov.FieldbyName('BULK_KG').asFloat +
            FieldbyName('BULK_KG').asFloat;

          QrMov.FieldbyName('FINO').asFloat :=
            QrMov.FieldbyName('FINO').asFloat +
            FieldbyName('FINO').asFloat;

           QrMov.FieldbyName('DALTON').asFloat :=
            QrMov.FieldbyName('DALTON').asFloat +
            FieldbyName('DALTON').asFloat;

          QrMov.FieldbyName('PO').asFloat :=
            QrMov.FieldbyName('PO').asFloat +
            FieldbyName('PO').asFloat;



          Next;

        end;
        QrMov.Post;
      end;

    end;

  end;
  oRelGerencial.TableProv.Filtered := false;
  oRelGerencial.TableProv.Filter := '';
  oRelGerencial.TableProv.Sort := 'SETOR,  PROD';
  with oRelGerencial.TableProv do
  begin
    First;
    while not Eof do
    begin
      oQuery.Append;
      oQuery.FieldbyName('SETOR').asString := FieldbyName('SETOR').asString;
      oQuery.FieldbyName('PROD').asString := FieldbyName('PROD').asString;
      while not Eof and (oQuery.FieldbyName('SETOR').asString = FieldbyName
        ('SETOR').asString) and
        (oQuery.FieldbyName('PROD').asString = FieldbyName('PROD').asString) do
      begin
        oQuery.FieldbyName('SAIDA').asFloat := oQuery.FieldbyName('SAIDA')
          .asFloat + FieldbyName('SAIDA').asFloat;
        oQuery.FieldbyName('QUANT').asFloat := oQuery.FieldbyName('QUANT')
          .asFloat + FieldbyName('QUANT').asFloat;
        oQuery.FieldbyName('AREA').asFloat := oQuery.FieldbyName('AREA').asFloat
          + FieldbyName('AREA').asFloat;
        oQuery.FieldbyName('PROD_ANT1').asFloat :=
          oQuery.FieldbyName('PROD_ANT1').asFloat +
          FieldbyName('PROD_ANT1').asFloat;
        oQuery.FieldbyName('AREA_ANT1').asFloat :=
          oQuery.FieldbyName('AREA_ANT1').asFloat +
          FieldbyName('AREA_ANT1').asFloat;

          oQuery.FieldbyName('BULK_KG').asFloat :=
            oQuery.FieldbyName('BULK_KG').asFloat +
            FieldbyName('BULK_KG').asFloat;

          oQuery.FieldbyName('FINO').asFloat :=
            oQuery.FieldbyName('FINO').asFloat +
            FieldbyName('FINO').asFloat;

           oQuery.FieldbyName('DALTON').asFloat :=
            oQuery.FieldbyName('DALTON').asFloat +
            FieldbyName('DALTON').asFloat;

          oQuery.FieldbyName('PO').asFloat :=
            oQuery.FieldbyName('PO').asFloat +
            FieldbyName('PO').asFloat;



        Next;
      end;
      oQuery.Post;
    end;
  end;

end;

function TFrm3SelCompleto.GlebasdeProducao(produto: string): TadoDataSet;
var
  filtroanterior, sortanterior: widestring;
  filtronovo: string;
  filtrado: Boolean;
begin

  filtroanterior := oRelGerencial.TableProv.Filter;
  sortanterior := oRelGerencial.TableProv.Sort;
  filtrado := oRelGerencial.TableProv.Filtered;

  result := TadoDataSet.Create(self);
  result.Recordset := nil;
  result.Fields.Clear;
  with result.FieldDefs.AddFieldDef do
  begin
    Name := 'DESCRICAO_GERAL';
    DataType := ftString;
    Size := 25;
  end;
  with result.FieldDefs.AddFieldDef do
  begin
    Name := 'CENTRO';
    DataType := ftString;
    Size := 4;
  end;

  result.CreateDataSet;

  filtronovo := '(NUM_MOD = '''') AND (CODSER = '''') AND (PROD = ''' + produto
    + ''') ' + ' AND (ICODSER = 8) AND (ORIGEM = 2) ';
  if filtroanterior <> '' then
    oRelGerencial.TableProv.Filter := oRelGerencial.TableProv.Filter + ' AND ' +
      filtronovo
  else
    oRelGerencial.TableProv.Filter := filtronovo;

  oRelGerencial.TableProv.Sort := 'CENTRO';
  oRelGerencial.TableProv.Filtered := true;
  while (not oRelGerencial.TableProv.Eof) do
  begin
    result.Append;
    result.FieldbyName('CENTRO').asString := oRelGerencial.TableProv.FieldbyName
      ('CENTRO').asString;
    result.Post;
    while (result.FieldbyName('CENTRO').asString = oRelGerencial.TableProv.
      FieldbyName('CENTRO').asString) and (not oRelGerencial.TableProv.Eof) do
      oRelGerencial.TableProv.Next;
  end;

  oRelGerencial.TableProv.Filtered := false;
  if filtroanterior <> '' then
    oRelGerencial.TableProv.Filter := filtroanterior;
  if sortanterior <> '' then
    oRelGerencial.TableProv.Sort := sortanterior;
  if filtrado then
    oRelGerencial.TableProv.Filtered := true;

end;

{ TMarcaLinha }

constructor TMarcaLinha.Create;
begin
  self.fluxo := -1;
  self.economico := -1;
  self.investimento := -1;
end;

end.


{
// Isolei em 04/02/2017
function TFrm3SelCompleto.Relatorio_Geral: Boolean;
var
  NumLinha, NumCol: integer;
  LinhaMod, LinhaSet, LinhaCentro, tdescCentro, tdescSetor, tsetor: String;
  data1, data2, dataparc: TDateTime;

  LCID: integer;
  pFileName: OleVAriant;
  NumSheet: IDispatch;
  txls: string;
  // velhoCursor: TCursor;
  i, tamSet, indCentro, indNum, indCod: integer;
  tnomeplan, tliteral: string;
  ListaSoma, LSomaCentro, Servicos: TStrings;
  Ano, Mes, Dia: word;
  contServ: integer;
  tcampo, tsetatual, tcentro, tnummod, tcodser, ticodser, tprod: string;

  totInsumos, totsaldo: double;
  oQuery, QrMov: TadoDataSet;
  tabelaRelatorio: string;
  prefixoexcel, titulorel: string;
  tipoprod: Boolean;
  str: string;
  ind: integer;
  tfiltro_Exp: string;
  orrayfiltro: TStrings;
  oaux: TExcel_RelatorioGerencial;
  // ListaPlanilha: TStrings;
begin

  /* tipos do modelo....
    'I' == 'INVESTIMENTO '
    'M' == 'MANUT.INVEST.'
    'C' == 'CUSTEIO      '
    'R' == 'RECEITA      '
    'T' == 'TRANSFERENCIA'
    'P' ==  'CUST.PARCEIRO'
    'O' ==  'CUST.OUTORGAN'
  */

  if (rgRelatorio.ItemIndex = 0) then
  begin

    NovoRelatorio_Geral;
    exit;
  end;
  tfiltro_Exp := '';
  if (medDataDe.Text <> '  /  /    ') and (medDataAte.Text <> '  /  /    ') then
  begin

    data1 := StrToDate(medDataDe.Text);
    data2 := StrToDate(medDataAte.Text);
  end;
  dataparc := data2;
  tsetor := '';
  if (cbSetores.ItemIndex > -1) then
    tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;

  // tabelaRelatorio := 'PROVREL2';
  prefixoexcel := 'CI_DIRETO';
  titulorel := 'Relatório Custos e Investimentos';

  orrayfiltro := TStringList.Create;
  orrayfiltro := descomprime(Edit1.Text);

  oQuery := TadoDataSet.Create(self);
  QrMov := TadoDataSet.Create(self);

  oQuery.Clone(oRelGerencial.TableProv);
  oQuery.Recordset := nil;
  oQuery.CreateDataSet;
  QrMov.Clone(oQuery);
  QrMov.Recordset := nil;
  QrMov.CreateDataSet;

  if RadioGroup1.ItemIndex = 0 then
  begin
    for ind := 0 to orrayfiltro.Count - 1 do
    begin
      tfiltro_Exp := tfiltro_Exp + ' (CODSER = ''' + orrayfiltro[ind] + ''' ) ';
      if (ind < orrayfiltro.Count - 1) then
        tfiltro_Exp := tfiltro_Exp + ' OR ';
    end;
  end
  else if RadioGroup1.ItemIndex = 1 then
  begin
    for ind := 0 to orrayfiltro.Count - 1 do
    begin

      tfiltro_Exp := tfiltro_Exp + ' (NUM_MOD = ''' + orrayfiltro[ind]
        + ''' ) ';
      if (ind < orrayfiltro.Count - 1) then
        tfiltro_Exp := tfiltro_Exp + ' OR ';
    end;
  end
  else if RadioGroup1.ItemIndex = 2 then
  begin
    for ind := 0 to orrayfiltro.Count - 1 do
    begin
      if Length(orrayfiltro[ind]) = 5 then
      begin
        tfiltro_Exp := tfiltro_Exp + '( (NUM_MOD = ''' + copy(orrayfiltro[ind],
          1, 2) + '''   ) AND ' + ' (CODSER = ''' + copy(orrayfiltro[ind], 3, 3)
          + ''' )) ';
      end
      else if Length(orrayfiltro[ind]) = 3 then
      begin
        tfiltro_Exp := tfiltro_Exp + ' (CODSER = ''' + orrayfiltro[ind]
          + ''' ) ';
      end
      else if Length(orrayfiltro[ind]) = 2 then
      begin
        tfiltro_Exp := tfiltro_Exp + ' (NUM_MOD = ''' + orrayfiltro[ind]
          + ''' ) ';
      end
      else
        continue;

      if (ind < orrayfiltro.Count - 1) then
        tfiltro_Exp := tfiltro_Exp + ' OR ';
    end;
  end;

  if tfiltro_Exp <> '' then
  begin
    if oRelGerencial.TableProv.Filter <> '' then
      oRelGerencial.TableProv.Filter := oRelGerencial.TableProv.Filter + ' AND '
        + tfiltro_Exp
    else
      oRelGerencial.TableProv.Filter := tfiltro_Exp;
  end;

  if (rgRelatorio.ItemIndex = 1) then
  begin
    prefixoexcel := 'CDIRETO';
    titulorel := 'Relatório Custos (excluido investimentos)';

    if (oRelGerencial.TableProv.Filter <> '') then
      oRelGerencial.TableProv.Filter := oRelGerencial.TableProv.Filter +
        ' AND (NATUREZA <> ''I'') '
    else
      oRelGerencial.TableProv.Filter := ' (NATUREZA <> ''I'') ';
  end
  else if (rgRelatorio.ItemIndex = 2) then
  begin
    prefixoexcel := 'IDIRETO';
    titulorel := 'Relatório Investimentos';

    if (oRelGerencial.TableProv.Filter <> '') then
      oRelGerencial.TableProv.Filter := oRelGerencial.TableProv.Filter +
        ' AND (NATUREZA = ''I'') '
    else
      oRelGerencial.TableProv.Filter := ' (NATUREZA = ''I'') ';
  end;

  if (oRelGerencial.TableProv.Filter <> '') then
    oRelGerencial.TableProv.Filtered := true;
  oRelGerencial.TableProv.Sort :=
    'SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER';
  with oRelGerencial.TableProv do
  begin
    First;
    while not Eof do
    begin
      QrMov.Append;
      QrMov.FieldbyName('SETOR').asString := FieldbyName('SETOR').asString;
      QrMov.FieldbyName('CENTRO').asString := FieldbyName('CENTRO').asString;
      QrMov.FieldbyName('NUM_MOD').asString := FieldbyName('NUM_MOD').asString;
      QrMov.FieldbyName('CODSER').asString := FieldbyName('CODSER').asString;
      QrMov.FieldbyName('PROD').asString := FieldbyName('PROD').asString;
      QrMov.FieldbyName('ICODSER').asInteger := FieldbyName('ICODSER')
        .asInteger;
      while not Eof and (QrMov.FieldbyName('SETOR').asString = FieldbyName
        ('SETOR').asString) and
        (QrMov.FieldbyName('CENTRO').asString = FieldbyName('CENTRO').asString)
        and (QrMov.FieldbyName('NUM_MOD').asString = FieldbyName('NUM_MOD')
        .asString) and (QrMov.FieldbyName('CODSER').asString = FieldbyName
        ('CODSER').asString) and
        (QrMov.FieldbyName('PROD').asString = FieldbyName('PROD').asString) and
        (QrMov.FieldbyName('ICODSER').asInteger = FieldbyName('ICODSER')
        .asInteger) do
      begin
        QrMov.FieldbyName('SAIDA').asFloat := QrMov.FieldbyName('SAIDA').asFloat
          + FieldbyName('SAIDA').asFloat;
        QrMov.FieldbyName('QUANT').asFloat := QrMov.FieldbyName('QUANT').asFloat
          + FieldbyName('QUANT').asFloat;
        QrMov.FieldbyName('AREA').asFloat := QrMov.FieldbyName('AREA').asFloat +
          FieldbyName('AREA').asFloat;
        QrMov.FieldbyName('PROD_ANT1').asFloat := QrMov.FieldbyName('PROD_ANT1')
          .asFloat + FieldbyName('PROD_ANT1').asFloat;
        QrMov.FieldbyName('AREA_ANT1').asFloat := QrMov.FieldbyName('AREA_ANT1')
          .asFloat + FieldbyName('AREA_ANT1').asFloat;
        Next;
      end;
      QrMov.Post;
    end;
  end;
  oRelGerencial.TableProv.Filtered := false;
  oRelGerencial.TableProv.Filter := '';
  oRelGerencial.TableProv.Sort := 'SETOR,  PROD';
  with oRelGerencial.TableProv do
  begin
    First;
    while not Eof do
    begin
      oQuery.Append;
      oQuery.FieldbyName('SETOR').asString := FieldbyName('SETOR').asString;
      oQuery.FieldbyName('PROD').asString := FieldbyName('PROD').asString;
      while not Eof and (oQuery.FieldbyName('SETOR').asString = FieldbyName
        ('SETOR').asString) and
        (oQuery.FieldbyName('PROD').asString = FieldbyName('PROD').asString) do
      begin
        oQuery.FieldbyName('SAIDA').asFloat := oQuery.FieldbyName('SAIDA')
          .asFloat + FieldbyName('SAIDA').asFloat;
        oQuery.FieldbyName('QUANT').asFloat := oQuery.FieldbyName('QUANT')
          .asFloat + FieldbyName('QUANT').asFloat;
        oQuery.FieldbyName('AREA').asFloat := oQuery.FieldbyName('AREA').asFloat
          + FieldbyName('AREA').asFloat;
        oQuery.FieldbyName('PROD_ANT1').asFloat :=
          oQuery.FieldbyName('PROD_ANT1').asFloat +
          FieldbyName('PROD_ANT1').asFloat;
        oQuery.FieldbyName('AREA_ANT1').asFloat :=
          oQuery.FieldbyName('AREA_ANT1').asFloat +
          FieldbyName('AREA_ANT1').asFloat;
        Next;
      end;
      oQuery.Post;
    end;
  end;

  // SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER

  if tsetor <> '' then
    prefixoexcel := prefixoexcel + '_Setor' + tsetor + '_';

  oaux := TExcel_RelatorioGerencial.Create(ExcelApplication1);
  oaux.ColInicio := 1;
  oaux.ColFim := 10;
  // if (rgRelatorio.ItemIndex <> 2) then
  // oaux.fatorincremento := 31
  // else
  oaux.fatorincremento := 49; // 37
  oaux.incremento := oaux.fatorincremento;
  with ExcelApplication1 do
  begin
    ListaSoma := TStringList.Create;
    LSomaCentro := TStringList.Create;
    LSomaCentro.Clear;
    connect;
    try

      LCID := GetUserDefaultLCID;

      WorkBooks.Add(EmptyParam, LCID);

      with QrMov do
      begin

        Filter := '(ICODSER <> 99)'; // 99 = produção cacau
        if tsetor <> '' then
        begin
          Filter := Filter + ' and ( SETOR = ''' + tsetor + ''')';
        end;
        Filtered := true;
        Sort := 'SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER';
        oaux.indset := 0;
        while not Eof do
        begin
          tsetatual := FieldbyName('SETOR').asString;
          if Sheets.Get_Count < (oaux.indset + 1) then
            Sheets.Add(EmptyParam, EmptyParam, 1, EmptyParam, LCID);
          while not Eof and (tsetatual = FieldbyName('SETOR').asString) do
            QrMov.Next;
          Inc(oaux.indset, 1);
        end;
      end;

      with QrMov do
      begin
        First;
        oaux.indset := 1;
        while not Eof do
        begin
          with ActiveWorkBook.Sheets[oaux.indset] as _workSheet do
          begin
            // if (rgRelatorio.ItemIndex <> 0) then
            PageSetUp.Orientation := xlPortrait;
            // else
            // PageSetUp.Orientation := xlLandscape;

            PageSetUp.LeftMargin := InchesToPoints((0.393700787401575) / 2);
            PageSetUp.RightMargin := InchesToPoints((0.393700787401575) / 2);
            PageSetUp.TopMargin := InchesToPoints(0.511811023622047);
            PageSetUp.BottomMargin := InchesToPoints(0.511811023622047);

            ListaSoma.Clear;

            oaux.ColInicio := 1;
            oaux.ColFim := 10;
            // if (rgRelatorio.ItemIndex = 2) then
            oaux.fatorincremento := 49;
            // else
            // oaux.fatorincremento := 31; // 37

            oaux.incremento := oaux.fatorincremento;

            oaux.linhas := 2;
            // tamanho da 1.coluna
            NumCol := 1;
            Range[Letras[NumCol] + oaux.LinhaStr(),
              Letras[NumCol] + oaux.LinhaStr()].ColumnWidth := 34;

            // tamanho das colunas numericas
            Inc(NumCol);
            Range[Letras[NumCol] + oaux.LinhaStr(), Letras[NumCol + 11] +
              oaux.LinhaStr()].ColumnWidth := 10;

            for NumCol := 2 to 4 do
              Range[Letras[NumCol] + oaux.LinhaStr(),
                Letras[NumCol] + oaux.LinhaStr()].EntireColumn.NumberFormat :=
                '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';
            NumCol := 5;
            Range[Letras[NumCol] + oaux.LinhaStr(),
              Letras[NumCol] + oaux.LinhaStr()].EntireColumn.NumberFormat :=
              '_(* #.##0,00000_);_(* (#.##0,00000);_(* ""-""??_);_(@_)';
            for NumCol := 6 to 10 do
              Range[Letras[NumCol] + oaux.LinhaStr(),
                Letras[NumCol] + oaux.LinhaStr()].EntireColumn.NumberFormat :=
                '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';

            // Titulo da Empresa
            oaux.linhas := 1;

            NumCol := 1;
            Range[Letras[NumCol] + oaux.LinhaStr(),
              Letras[NumCol] + oaux.LinhaStr()].Value2 :=
              dmadofinan.UD_NOMEFIRMA;
            // 'M.Libanio Agricola S.A.';
            with Range[Letras[NumCol] + oaux.LinhaStr(),
              Letras[NumCol] + oaux.LinhaStr()].Font do
            begin
              Name := 'Arial';
              Bold := true;
              Size := 12;
            end;

            // Titulo do Relatorio e Periodo
            Inc(oaux.linhas);
            Range[Letras[NumCol] + oaux.LinhaStr(),
              Letras[NumCol] + oaux.LinhaStr()].Value2 := titulorel;

            NumCol := 4;

            Range[Letras[NumCol] + oaux.LinhaStr(),
              Letras[NumCol] + oaux.LinhaStr()].Value2 := 'Periodo:' +
              DataExtendida(data1) + '  a  ' + DataExtendida(data2);
            with Range[Letras[1] + oaux.LinhaStr(),
              Letras[NumCol] + oaux.LinhaStr()].Font do
            begin
              Name := 'Arial';
              Bold := true;
              Size := 10;
            end;

            oaux.linhas := 2;
            oaux.InicioPagina := oaux.linhas + 1;

            oaux.Cabecalho();
            oaux.LocalLinha := 0;

            // fim do
            /// ///////////////////////////////////
            tdescSetor := SetorDesc(FieldbyName('Setor').asString);
            if tdescSetor = '' then
              tdescSetor := 'Falta_Setor_' +
                trim(FieldbyName('Setor').asString);
            oaux.SubTitulo := tdescSetor + ' (MLSA) ';
            oaux.NumPagina := 1;
            oaux.NomeRelatorio := titulorel;

            NumCol := 1;
            with Range[Letras[NumCol] + oaux.LinhaStr(),
              Letras[NumCol + 11] + oaux.LinhaStr()].Font do
            begin
              Name := 'Arial';
              Bold := true;
              Size := 8;
            end;
            Name := tdescSetor;
            Range[Letras[NumCol] + oaux.LinhaStr(),
              Letras[NumCol] + oaux.LinhaStr()].Value2 := tdescSetor +
              ' (Resumo em R$)';
            // Name := Range[Letras[numcol]+oaux.LinhaStr(),Letras[numcol]+oaux.LinhaStr()].Value2;
            LinhaSet := oaux.LinhaStr();

            /// LINHA PRODUÇão
            // Coloca os valores da producao para o setor
            oQuery.Filter := ' ( SETOR = ''' + FieldbyName('SETOR').asString +
              ''') AND ' + ' (PROD <> '''') ';
            oQuery.Filtered := true;
            oQuery.Sort := 'Setor,PROD';

            if oQuery.RecordCount > 0 then
            begin
              oQuery.First;
              while not oQuery.Eof do
              begin

                oaux.IncLocalLinha();
                // oaux.PinteLinha( 3);
                NumCol := 1;
                with Range[Letras[NumCol] + oaux.LinhaStr(),
                  Letras[NumCol + 2] + oaux.LinhaStr()].Font do
                begin
                  Name := 'Arial';
                  Bold := true;
                  Size := 8;
                  // colorIndex := 32;
                end;
                Range[Letras[NumCol] + oaux.LinhaStr(),
                  Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                  oaux.LinhaProduto(oQuery.FieldbyName('PROD').asString, 0);

                oaux.IncLocalLinha();
                // oaux.PinteLinha( 0);
                NumCol := 1;
                with Range[Letras[NumCol] + oaux.LinhaStr(),
                  Letras[NumCol + 2] + oaux.LinhaStr()].Font do
                begin
                  Name := 'Arial';
                  Bold := true;
                  Size := 8;
                  // colorIndex := 32;
                end;
                if oQuery.FieldbyName('PROD').asString <> '  1' then
                begin
                  Range[Letras[NumCol] + oaux.LinhaStr(),
                    Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                    oaux.LinhaProducao
                    ((oQuery.FieldbyName('Saida').asFloat +
                    oQuery.FieldbyName('QUANT').asFloat),
                    oQuery.FieldbyName('AREA').asFloat);
                end
                else
                begin
                  Range[Letras[NumCol] + oaux.LinhaStr(),
                    Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                    oaux.LinhaProducao
                    (TransfUnid((oQuery.FieldbyName('Saida').asFloat +
                    oQuery.FieldbyName('QUANT').asFloat), true),
                    oQuery.FieldbyName('AREA').asFloat);
                end;

                if (oQuery.FieldbyName('QUANT').asFloat <> 0) then
                begin

                  oaux.IncLocalLinha();

                  // oaux.PinteLinha( 0);
                  NumCol := 1;
                  with Range[Letras[NumCol] + oaux.LinhaStr(),
                    Letras[NumCol + 2] + oaux.LinhaStr()].Font do
                  begin
                    Name := 'Arial';
                    Bold := true;
                    Size := 8;

                  end;
                  if oQuery.FieldbyName('PROD').asString <> '  1' then
                  begin
                    Range[Letras[NumCol] + oaux.LinhaStr(),
                      Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                      oaux.LinhaParceria(oQuery.FieldbyName('Saida').asFloat,
                      oQuery.FieldbyName('QUANT').asFloat);
                  end
                  else
                  begin
                    Range[Letras[NumCol] + oaux.LinhaStr(),
                      Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                      oaux.LinhaParceria
                      (TransfUnid(oQuery.FieldbyName('Saida').asFloat, true),
                      TransfUnid(oQuery.FieldbyName('QUANT').asFloat, true));
                  end;
                end;

                tliteral := oaux.LinhaProdutividade(oQuery.FieldbyName('PROD')
                  .asString, oQuery.FieldbyName('Saida').asFloat +
                  oQuery.FieldbyName('Quant').asFloat,
                  oQuery.FieldbyName('Area').asFloat,
                  oQuery.FieldbyName('PROD_ANT1').asFloat,
                  oQuery.FieldbyName('Area_Ant1').asFloat);
                if tliteral <> '' then
                begin
                  oaux.IncLocalLinha();
                  // oaux.PinteLinha( 12);
                  NumCol := 1;
                  Range[Letras[NumCol] + oaux.LinhaStr(),
                    Letras[NumCol] + oaux.LinhaStr()].Value2 := tliteral;
                  with Range[Letras[NumCol] + oaux.LinhaStr(),
                    Letras[NumCol + 1] + oaux.LinhaStr()].Font do
                  begin
                    Name := 'Arial';
                    Size := 8;
                  end;
                end;

                oQuery.Next;
              end;
            end;

            oaux.IncLocalLinha();
            // oaux.PinteLinha( 12);

            LSomaCentro.Clear;
            tsetatual := FieldbyName('SETOR').asString;

            while (tsetatual = FieldbyName('SETOR').asString) and Not Eof do
            begin
              NumCol := 1;
              oaux.IncLocalLinha();
              // oaux.Mudança_Pagina();
              // oaux.PinteLinha( 12);
              LinhaCentro := oaux.LinhaStr();

              with Range[Letras[NumCol] + oaux.LinhaStr(),
                Letras[NumCol + 12] + oaux.LinhaStr()].Font do
              begin
                Name := 'Arial';
                Bold := true;
                Size := 8;
              end;

              Range[Letras[NumCol] + oaux.LinhaStr(),
                Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                FieldbyName('CENTRO').asString + ' - ' +
                GlebaDesc(FieldbyName('CENTRO').asString);

              tcentro := FieldbyName('CENTRO').asString;
              while (tsetatual = FieldbyName('SETOR').asString) and Not Eof and
                (tcentro = FieldbyName('CENTRO').asString) do
              begin
                NumCol := 1;
                oaux.IncLocalLinha();
                // oaux.Mudança_Pagina();
                // oaux.PinteLinha( 12);

                NumCol := 1;
                if trim(FieldbyName('NUM_MOD').asString) <> '' then
                begin
                  LinhaMod := oaux.LinhaStr();
                  with Range[Letras[NumCol] + oaux.LinhaStr(),
                    Letras[NumCol + 11] + oaux.LinhaStr()].Font do
                  begin
                    Name := 'Arial';
                    Bold := true;
                    Size := 8;
                  end;
                  Range[Letras[NumCol] + oaux.LinhaStr(),
                    Letras[NumCol] + oaux.LinhaStr()].Value2 := '     ' + '   '
                    + ModeloDesc(FieldbyName('NUM_MOD').asString)
                end
                else

                begin
                  with Range[Letras[NumCol] + oaux.LinhaStr(),
                    Letras[NumCol + 2] + oaux.LinhaStr()].Font do
                  begin
                    Name := 'Arial';
                    Bold := true;
                    Size := 8;
                  end;
                  Range[Letras[NumCol] + oaux.LinhaStr(),
                    Letras[NumCol] + oaux.LinhaStr()].Value2 := '        ' +
                    oaux.LinhaProduto(FieldbyName('PROD').asString,
                    FieldbyName('AREA').asFloat);

                  oaux.IncLocalLinha();
                  // oaux.Mudança_Pagina();
                  // oaux.PinteLinha( 12);
                  NumCol := 1;
                  with Range[Letras[NumCol] + oaux.LinhaStr(),
                    Letras[NumCol + 2] + oaux.LinhaStr()].Font do
                  begin
                    Name := 'Arial';
                    Bold := true;
                    Size := 8;
                  end;
                  if FieldbyName('PROD').asString <> '  1' then
                  begin
                    Range[Letras[NumCol] + oaux.LinhaStr(),
                      Letras[NumCol] + oaux.LinhaStr()].Value2 := '        ' +
                      oaux.LinhaProducao
                      ((FieldbyName('Saida').asFloat + FieldbyName('QUANT')
                      .asFloat), FieldbyName('AREA').asFloat);
                  end
                  else
                  begin
                    Range[Letras[NumCol] + oaux.LinhaStr(),
                      Letras[NumCol] + oaux.LinhaStr()].Value2 := '        ' +
                      oaux.LinhaProducao
                      (TransfUnid((FieldbyName('Saida').asFloat +
                      FieldbyName('QUANT').asFloat), true),
                      FieldbyName('AREA').asFloat);
                  end;
                  if FieldbyName('QUANT').asFloat <> 0 then
                  begin
                    oaux.IncLocalLinha();
                    // oaux.Mudança_Pagina();
                    // oaux.PinteLinha( 0);
                    NumCol := 1;
                    with Range[Letras[NumCol] + oaux.LinhaStr(),
                      Letras[NumCol + 2] + oaux.LinhaStr()].Font do
                    begin
                      Name := 'Arial';
                      Bold := true;
                      Size := 8;
                    end;
                    if FieldbyName('PROD').asString <> '  1' then
                    begin
                      Range[Letras[NumCol] + oaux.LinhaStr(),
                        Letras[NumCol] + oaux.LinhaStr()].Value2 := '        ' +
                        oaux.LinhaParceria(FieldbyName('Saida').asFloat,
                        FieldbyName('QUANT').asFloat);
                    end
                    else
                    begin
                      Range[Letras[NumCol] + oaux.LinhaStr(),
                        Letras[NumCol] + oaux.LinhaStr()].Value2 := '        ' +
                        oaux.LinhaParceria
                        (TransfUnid(FieldbyName('Saida').asFloat, true),
                        TransfUnid(FieldbyName('QUANT').asFloat, true));
                    end;
                  end;
                  NumCol := 2;
                  LinhaMod := oaux.LinhaStr();
                end;
                tipoprod := false;
                tnummod := FieldbyName('NUM_MOD').asString +
                  FieldbyName('PROD').asString;
                while (tsetatual = FieldbyName('SETOR').asString) and
                  Not Eof and (tcentro = FieldbyName('CENTRO').asString) and
                  (tnummod = FieldbyName('NUM_MOD').asString +
                  FieldbyName('PROD').asString) do
                begin

                  if (trim(FieldbyName('NUM_MOD').asString) <> '') then
                  begin
                    oaux.IncLocalLinha();
                    NumCol := 1;
                    with Range[Letras[NumCol] + oaux.LinhaStr(),
                      Letras[NumCol + 12] + oaux.LinhaStr()].Font do
                    begin
                      Name := 'Arial';
                      Size := 8;
                    end;
                    NumCol := 1;

                    Range[Letras[NumCol] + oaux.LinhaStr(),
                      Letras[NumCol] + oaux.LinhaStr()].Value2 := '       ' +
                      '        ' + ServicoDesc(FieldbyName('CodSer').asString);
                    tcodser := FieldbyName('CODSER').asString;
                    totInsumos := 0;
                    totsaldo := 0;
                    while ((not Eof) and (tsetatual = FieldbyName('SETOR')
                      .asString) and (tcentro = FieldbyName('CENTRO').asString)
                      and (tnummod = FieldbyName('NUM_MOD').asString) and
                      (tcodser = FieldbyName('CODSER').asString)) do
                    begin
                      totsaldo := totsaldo + FieldbyName('saida').asFloat;
                      if FieldbyName('ICODSER').asInteger = 1 then
                      begin
                        NumCol := 3;
                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                          FieldbyName('Quant').asFloat;
                        NumCol := 4;
                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                          FieldbyName('saida').asFloat;

                        if FieldbyName('Quant').asFloat > 1 then
                        begin
                          NumCol := 5;
                          Range[Letras[NumCol] + oaux.LinhaStr(),
                            Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                            checkstrtofloat
                            (floattostrf((FieldbyName('sAIDA').asFloat /
                            FieldbyName('Quant').asFloat), ffnumber, 13, 5));
                        end;
                      end
                      else if (FieldbyName('ICODSER').asInteger = 2) or
                        (FieldbyName('ICODSER').asInteger = 3) then
                      begin
                        totInsumos := totInsumos + FieldbyName('saida').asFloat;
                      end
                      else if FieldbyName('ICODSER').asInteger = 4 then
                      begin
                        NumCol := 7;
                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                          FieldbyName('saida').asFloat;
                      end
                      else if FieldbyName('ICODSER').asInteger = 5 then
                      begin
                        NumCol := 8;
                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                          FieldbyName('saida').asFloat;
                      end
                      else if FieldbyName('ICODSER').asInteger = 11 then
                      // valores rateio db e cr
                      begin
                        NumCol := 9;
                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                          FieldbyName('saida').asFloat;
                      end
                      else if FieldbyName('ICODSER').asInteger = 21 then
                      // valores receitas
                      begin
                        NumCol := 2;
                        Range[Letras[NumCol] + oaux.LinhaStr(),
                          Letras[NumCol] + oaux.LinhaStr()].Value2 :=
                          FieldbyName('saida').asFloat;
                      end;
                      QrMov.Next;
                    end;
                    if totInsumos <> 0 then
                    begin
                      NumCol := 6;
                      Range[Letras[NumCol] + oaux.LinhaStr(),
                        Letras[NumCol] + oaux.LinhaStr()].Value2 := totInsumos;
                      totInsumos := 0;
                    end;
                    if totsaldo <> 0 then
                    begin
                      NumCol := 10;
                      Range[Letras[NumCol] + oaux.LinhaStr(),
                        Letras[NumCol] + oaux.LinhaStr()].Value2 := totsaldo;
                      totsaldo := 0;
                    end;
                  end
                  else
                  begin

                    tliteral := oaux.LinhaProdutividade
                      (QrMov.FieldbyName('PROD').asString,
                      QrMov.FieldbyName('Saida').asFloat +
                      QrMov.FieldbyName('Quant').asFloat,
                      QrMov.FieldbyName('Area').asFloat,
                      QrMov.FieldbyName('PROD_ANT1').asFloat,
                      QrMov.FieldbyName('Area_Ant1').asFloat);
                    if tliteral <> '' then
                    begin
                      oaux.IncLocalLinha();
                      NumCol := 1;
                      Range[Letras[NumCol] + oaux.LinhaStr(),
                        Letras[NumCol] + oaux.LinhaStr()].Value2 := '        '
                        + tliteral;
                      with Range[Letras[NumCol] + oaux.LinhaStr(),
                        Letras[NumCol + 1] + oaux.LinhaStr()].Font do
                      begin
                        Name := 'Arial';
                        Size := 8;
                      end;
                    end;
                    if QrMov.FieldbyName('QUANT').asFloat <> 0 then
                    begin
                      oaux.IncLocalLinha();

                      NumCol := 1;

                      Range[Letras[NumCol] + oaux.LinhaStr(),
                        Letras[NumCol] + oaux.LinhaStr()].Value2 := '        ' +
                        'Parceiro:' + ParceiroPelaGleba
                        (FieldbyName('Centro').asString, (dataparc - 5));

                      with Range[Letras[NumCol] + oaux.LinhaStr(),
                        Letras[NumCol + 2] + oaux.LinhaStr()].Font do
                      begin
                        Name := 'Arial';
                        Size := 8;
                      end;
                    end;
                    QrMov.Next;
                    LinhaMod := oaux.LinhaStr();
                  end;

                end;
                NumCol := 2;
                contServ := strtoint(LinhaMod) - strtoint(LinhaCentro);
                if LinhaMod <> oaux.LinhaStr() then
                begin
                  NumCol := 2;
                  Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
                    .FormulaR1C1 := '=SUM(R[1]C:R[' +
                    inttostr(contServ) + ']C)';

                  NumCol := 4;
                  Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
                    .FormulaR1C1 := '=SUM(R[1]C:R[' +
                    inttostr(contServ) + ']C)';

                  for NumCol := 6 to 10 do
                    Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
                      .FormulaR1C1 := '=SUM(R[1]C:R[' +
                      inttostr(contServ) + ']C)';

                  LSomaCentro.Add('R[' + inttostr(contServ) + ']C');

                  contServ := oaux.linhas - strtoint(LinhaMod);
                  NumCol := 2;
                  Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
                    .FormulaR1C1 := '=SUM(R[1]C:R[' +
                    inttostr(contServ) + ']C)';
                  NumCol := 4;
                  Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
                    .FormulaR1C1 := '=SUM(R[1]C:R[' +
                    inttostr(contServ) + ']C)';

                  for NumCol := 6 to 10 do
                    Range[Letras[NumCol] + LinhaMod, Letras[NumCol] + LinhaMod]
                      .FormulaR1C1 := '=SUM(R[1]C:R[' +
                      inttostr(contServ) + ']C)';

                end;
              end;
              NumCol := 2;
              contServ := strtoint(LinhaCentro) - strtoint(LinhaSet);
              if (LinhaCentro <> oaux.LinhaStr()) and (LSomaCentro.Count > 0)
              then
              begin
                tcampo := '=SUM(';
                for i := 0 to (LSomaCentro.Count - 1) do
                begin
                  if i <> 0 then
                    tcampo := tcampo + '+';
                  tcampo := tcampo + LSomaCentro.Strings[i];
                end;
                tcampo := tcampo + ')';
                NumCol := 2;
                Range[Letras[NumCol] + LinhaCentro,
                  Letras[NumCol] + LinhaCentro].FormulaR1C1 := tcampo;
                NumCol := 4;
                Range[Letras[NumCol] + LinhaCentro,
                  Letras[NumCol] + LinhaCentro].FormulaR1C1 := tcampo;
                for NumCol := 6 to 10 do
                  Range[Letras[NumCol] + LinhaCentro,
                    Letras[NumCol] + LinhaCentro].FormulaR1C1 := tcampo;

                contServ := strtoint(LinhaCentro) - strtoint(LinhaSet);
                ListaSoma.Add('R[' + inttostr(contServ) + ']C');

                LSomaCentro.Clear;
                oaux.IncLocalLinha();

              end;
            end;
            if LSomaCentro.Count > 0 then
            begin
              tcampo := '=SUM(';
              for i := 0 to (LSomaCentro.Count - 1) do
              begin
                if i <> 0 then
                  tcampo := tcampo + '+';
                tcampo := tcampo + LSomaCentro.Strings[i];
              end;
              tcampo := tcampo + ')';
              NumCol := 2;
              Range[Letras[NumCol] + LinhaCentro, Letras[NumCol] + LinhaCentro]
                .FormulaR1C1 := tcampo;

              NumCol := 4;
              Range[Letras[NumCol] + LinhaCentro, Letras[NumCol] + LinhaCentro]
                .FormulaR1C1 := tcampo;
              for NumCol := 6 to 10 do
                Range[Letras[NumCol] + LinhaCentro,
                  Letras[NumCol] + LinhaCentro].FormulaR1C1 := tcampo;
              contServ := strtoint(LinhaCentro) - strtoint(LinhaSet);
              ListaSoma.Add('R[' + inttostr(contServ) + ']C');

              LSomaCentro.Clear;
              tcampo := '';
            end;
            if ListaSoma.Count > 0 then
            begin
              tcampo := '=SUM(';
              for i := 0 to (ListaSoma.Count - 1) do
              begin
                if i <> 0 then
                  tcampo := tcampo + '+';
                tcampo := tcampo + ListaSoma.Strings[i];
              end;
              tcampo := tcampo + ')';
              NumCol := 2;
              Range[Letras[NumCol] + LinhaSet, Letras[NumCol] + LinhaSet]
                .FormulaR1C1 := tcampo;

              NumCol := 4;
              Range[Letras[NumCol] + LinhaSet, Letras[NumCol] + LinhaSet]
                .FormulaR1C1 := tcampo;
              for NumCol := 6 to 10 do
                Range[Letras[NumCol] + LinhaSet, Letras[NumCol] + LinhaSet]
                  .FormulaR1C1 := tcampo;

              ListaSoma.Clear;
              tcampo := '';
            end;

          end;
          if oaux.LocalLinha > 0 then
          begin
            Inc(oaux.LocalLinha, 1);
            oaux.Formate();
          end;
          // esconda a coluna com os dados dos serviços...
          with ActiveWorkBook.Sheets[oaux.indset] as _workSheet do
          begin
            // ocultar as colunas de detalhe
            // NumCol := 3;
            with Range[Letras[3] + '1', Letras[3] + '1'] do
              EntireColumn.Hidden := true;
            // NumCol := 5;
            with Range[Letras[5] + '1', Letras[5] + '1'] do
              EntireColumn.Hidden := true;
            // coluna de rateios
            with Range[Letras[9] + '1', Letras[9] + '1'] do
              EntireColumn.Delete(ssLeft);

            if (rgRelatorio.ItemIndex = 2) then // só investimento
            begin // deletar coluna rateio
              // receitas
              with Range[Letras[2] + '1', Letras[2] + '1'] do
                EntireColumn.Delete(ssLeft);
            end;

          end;

          Inc(oaux.indset, 1);
        end;

      end;

      // Visible[LCID] := false;
      txls := ExtractFilePAth(ParamStr(0)) + prefixoexcel +
        copy(formatDataArquivo(StrToDate(medDataDe.Text)), 1, 7) + '_a_' +
        copy(formatDataArquivo(StrToDate(medDataAte.Text)), 1, 7) + '.xls';
      SaveDialog1.FileName := txls;
      if saveDialog1.Execute then
      begin
        txls := saveDialog1.FileName;
        if FileExists(txls) = true then
          DeleteFile(txls);
        pFileName := txls;
        ActiveWorkBook.SaveAs(pFileName, xlNormal, EmptyParam, EmptyParam,
          false, false, xlExclusive, EmptyParam, true, EmptyParam, EmptyParam,
          EmptyParam, LCID);
      end
      else
        ActiveWorkBook.Close(false, EmptyParam, EmptyParam, LCID);
      Quit;

    finally
      // Visible[LCID] := false;
      ListaSoma.Free;
      LSomaCentro.Free;
      Disconnect;

    end;
  end;
  result := true;

end;


}
