unit FAcompanha_Orc;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Buttons, OleServer, StdCtrls, Mask, ExtCtrls, // funcoesFiltro,
  Db, ADODB, variants, funcoes_aprop, ntableado,funcoes_excel,
  NumEdit, funcoes_server, funcoes_conversao, funcoes_parceria, ExcelXP,
  Vcl.Grids, Vcl.DBGrids, Vcl.ComCtrls, eventos_setget_text, Vcl.Menus;

type

  TPrecoMedio = class(TObject)
    PMEDIO: double;
    QUANT: double;
    VALOR: double;
  end;

  TFrmAcompanha_Orc = class(TForm)
    Panel1: TPanel;
    Label1: TLabel;
    medDataDe: TMaskEdit;
    sbExcel2: TSpeedButton;
    medDataAte: TMaskEdit;
    Label2: TLabel;
    cbSetores: TComboBox;
    OpenDialog1: TOpenDialog;
    DataSource1: TDataSource;
    DataSource2: TDataSource;
    DataSource3: TDataSource;
    DataSource4: TDataSource;
    PageControl1: TPageControl;
    tsTrabalhadores: TTabSheet;
    pnDetalhe_trab: TPanel;
    Label4: TLabel;
    Label5: TLabel;
    DBGTrabalhadores: TDBGrid;
    DBGTrabProv: TDBGrid;
    DBGCusto: TDBGrid;
    Label6: TLabel;
    tsAlmoxarifado: TTabSheet;
    DsMateriais: TDataSource;
    DBGMateriais: TDBGrid;
    DsMateriaisTotal: TDataSource;
    Panel4: TPanel;
    DBGrid1: TDBGrid;
    DsTrabTotais: TDataSource;
    tsInsumosDiretos: TTabSheet;
    Panel2: TPanel;
    DBGInsumosDiretos: TDBGrid;
    dsInsumosDiretos: TDataSource;
    dsInsumosDiretosTotais: TDataSource;
    pnDetalhe_insumos: TPanel;
    DBGInsumosDetalhes: TDBGrid;
    DsInsumosDetalhes: TDataSource;
    RadioGroup1: TRadioGroup;
    tsResumo: TTabSheet;
    Panel6: TPanel;
    DBGResumo: TDBGrid;
    DsResumo: TDataSource;
    pnTotal_Materiais: TPanel;
    Label7: TLabel;
    DBGMateriaisTotal: TDBGrid;
    pnTotal_Insumos: TPanel;
    Label8: TLabel;
    DBGInsumosDiretosTotais: TDBGrid;
    pnTotal_Trab: TPanel;
    Label3: TLabel;
    DBGTrabTotais: TDBGrid;
    Label9: TLabel;
    rbTotais_Tipos: TRadioGroup;
    rgTotal_Trab: TRadioGroup;
    rgTotal_Material: TRadioGroup;
    PopupMenu1: TPopupMenu;
    Excel1: TMenuItem;
    SaveDialog1: TSaveDialog;
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    // procedure sbExcel2Click(Sender: TObject);
    procedure cbSetoresEnter(Sender: TObject);
    procedure sbExcel2Click(Sender: TObject);
    procedure Button1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure RadioGroup1Click(Sender: TObject);
    procedure rbTotais_TiposClick(Sender: TObject);
    procedure rgTotal_TrabClick(Sender: TObject);
    procedure rgTotal_MaterialClick(Sender: TObject);
    procedure Excel1Click(Sender: TObject);
  private
    oFiltroTrab, oFiltro, oFiltroResumo: TadoFiltroEspecial;
    oFiltroTrabProv, oFiltroCusto, oFiltroMateriais, oFiltroInsumosDiretos,
      oFiltroInsumosDetalhes: TadoFiltroEspecial;

    oFiltroMateriaisTotais, oFiltroTrabTotais, oFiltroInsumosDiretosTotais
      : TadoFiltroEspecial;
    QrMov, QrTrab, QrTrabProv, QrCustoModelo, QrMateriais, QrInsumosDiretos,
      QrCtaCentrDetalhes: TadoDataSet;

    QrTrabTotais, QrMateriaisTotais, QrInsumosDiretosTotais: TadoDataSet;

    QrResumo: TadoDataSet;

    tsetor: string;
    { Private declarations }
    Function Previsto: Boolean;
    // Function Prev_Real:Boolean;
    function Relatorio_Geral: Boolean;
    function NovoRelatorio_Geral: Boolean;
    function PreenchaPrecMedio(data1, data2: Tdate; tprod: string): TPrecoMedio;

    function Tabelas_Relatorio(oQuery, QrMov, QrSetores: TadoDataSet): Boolean;
    function GlebasdeProducao(produto: string): TadoDataSet;

    procedure Filtro_trabalhadores(DataSet: TDataSet);
    procedure Filtro_Insumos(DataSet: TDataSet);

    function Prepare_Tabela_InsumosDiretos(tfiltro_Exp: string;
      data1, data2: Tdate): Boolean;
    function Prepare_Tabela_Materiais(tfiltro_Exp: string;
      data1, data2: Tdate): Boolean;
    function Prepare_Tabela_Trabalhadores(tfiltro_Exp: string;
      data1, data2: Tdate): Boolean;

    function Prepare_Tabela_Resumo(tfiltro_Exp: string;
      data1, data2: Tdate): Boolean;

    procedure TipoGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure OrigemGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);


    procedure FuncaoColuna_GetText(Sender: TField; var Text: String;
      DisplayText: Boolean);


    Function PegTotais_FuncaoColuna(coluna_pivo:string;data1, data2: Tdate):TadoDAtaSet;

    procedure ConfigureTotais_FuncaoColuna(coluna_pivo,cab:string;data1, data2: Tdate);

    Function PegTotaisTrab_FuncaoColuna(coluna_pivo:string;data1, data2: Tdate):TadoDAtaSet;

    procedure ConfigureTotaisTrab_FuncaoColuna(coluna_pivo,cab:string;data1, data2: Tdate);

    Function PegTotaisMaterial_FuncaoColuna(coluna_pivo:string;data1, data2: Tdate):TadoDAtaSet;

    procedure ConfigureTotaisMaterial_FuncaoColuna(coluna_pivo,cab:string;data1, data2: Tdate);





  public
    { Public declarations }
    ExcelApplication1: TExcelApplication;
    oRelGerencial: TGerencialRelat;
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

  const
    Meses: array [1 .. 12] of string = ('Jan', 'Fev', 'Mar', 'Abr', 'Mai', 'Jun', 'Jul', 'Ago',
    'Set', 'Out','Nov', 'Dez');

    // coloquei nas tag dos dbgrid o numero correspondente
    Titulos_DbGrid: array [0 .. 7] of string = ('Trabalhadores Geral', 'Trabalhadores Detalhe',
     'Trabalhadores Totais', 'Insumos Almoxarifado', 'Almoxarifado Totais',
     'Lançamentos Gerenciais', 'Gerenciais Detalhes', 'Gerenciais Totais');



  // function CargaTrabalho(Data2:TDateTime;IncluiServ:Boolean):TGeral;

var
  FrmAcompanha_Orc: TFrmAcompanha_Orc;

implementation

uses u_dmadofinan, class_funcoes_excel; // DmTrabalho;

{$R *.DFM}

procedure TFrmAcompanha_Orc.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  Action := CaFree;
end;

procedure TFrmAcompanha_Orc.sbExcel2Click(Sender: TObject);
begin
  Previsto;
end;

Function TFrmAcompanha_Orc.Previsto: Boolean;
var
  data1, data2, dataparc: TDateTime;
  velhoCursor: TCursor;
  // oFiltro : TAdoFiltroEspecial;
begin
  // oFiltro := TAdoFiltroEspecial.Create(self);

  result := false;
  oRelGerencial.TipoRelatorio := 2;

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

  if not((oRelGerencial.Data1Fin = data1) and (oRelGerencial.Data2Fin = data2))
  then

  begin
    oRelGerencial.Data1Fin := data1;
    oRelGerencial.Data2Fin := data2;
    // oRelGerencial.CrieReceitaCacau := true;
    // oRelGerencial.PrecoMedio := ptround(EDValor.NumVal / 15, 4);
    oRelGerencial.AbreAcompanheOrcamento;
    oRelGerencial.TableProv.Filter := '';
    oRelGerencial.TableProv.Filtered := false;
    if oRelGerencial.TableProv.RecordCount > 0 then
      oRelGerencial.TableProv.First;
  end;

  Relatorio_Geral;

  Screen.Cursor := velhoCursor;

end;

function TFrmAcompanha_Orc.Prepare_Tabela_Resumo(tfiltro_Exp: string;
  data1, data2: Tdate): Boolean;
var
  tdata: Tdate;
  anomes, tdesc_unid: string;
  ano, mes, dia: word;
  num_id, npos, i: integer;
  oQuery: TadoDataSet;

begin
  //
  QrResumo := TadoDataSet.Create(self);

  with QrResumo do
  begin
    RecordSet := nil;
    Fields.Clear;
    with FieldDefs do
    begin
      Clear;
      Add('NATUREZA', ftString, 1, false); // Invest, custeio,man.in
      Add('SETOR', ftString, 2, false);
      Add('TPMOV', ftiNTEGER, 0, false);
      Add('DESCTPMOV', ftString, 20, false);
      Add('ORIGEM', ftiNTEGER, 0, false);
      Add('VALOR', ftFloat, 0, false);

      tdata := data1;
      while tdata <= data2 do
      begin
        anomes := FormatDateTime('yyyymm', tdata);
        Add('VALOR' + anomes, ftFloat, 0, false);

        DecodeDate(tdata, ano, mes, dia);
        INC(mes, 1);
        IF mes > 12 then
        begin
          mes := 1;
          INC(ano, 1);
        end;
        tdata := EncodeDate(ano, mes, 1);
      end;
    end;
    try
      CreateDataSet;
    except
      ShowMessage('Erro ao Criar Tabela' + Name);
      exit;
    end;
  end;

end;

function TFrmAcompanha_Orc.Prepare_Tabela_InsumosDiretos(tfiltro_Exp: string;
  data1, data2: Tdate): Boolean;
var
  tdata: Tdate;
  anomes, tdesc_unid: string;
  ano, mes, dia: word;
  num_id, npos, i: integer;
//  oQuery: TadoDataSet;
begin

  QrInsumosDiretos := TadoDataSet.Create(self);
  QrCtaCentrDetalhes := TadoDataSet.Create(self);

  with QrInsumosDiretos do
  begin
    RecordSet := nil;
    Fields.Clear;
    with FieldDefs do
    begin
      Clear;
      Add('ID', ftiNTEGER, 0, false);
      Add('NATUREZA', ftString, 1, false); // Invest, custeio,man.in
      Add('SETOR', ftString, 2, false);
      Add('TPMOV', ftiNTEGER, 0, false);
      Add('DESCTPMOV', ftString, 20, false);
      Add('ORIGEM', ftiNTEGER, 0, false);
      Add('VALOR', ftFloat, 0, false);

      tdata := data1;
      while tdata <= data2 do
      begin
        anomes := FormatDateTime('yyyymm', tdata);
        Add('VALOR' + anomes, ftFloat, 0, false);

        DecodeDate(tdata, ano, mes, dia);
        INC(mes, 1);
        IF mes > 12 then
        begin
          mes := 1;
          INC(ano, 1);
        end;
        tdata := EncodeDate(ano, mes, 1);
      end;
    end;
    try
      CreateDataSet;
    except
      ShowMessage('Erro ao Criar Tabela' + Name);
      exit;
    end;
  end; // TableCtaCentr

  with QrCtaCentrDetalhes do
  begin
    RecordSet := nil;
    Fields.Clear;
    with FieldDefs do
    begin
      Clear;
      Add('ID_OUTRO', ftiNTEGER, 0, false);
      Add('NATUREZA', ftString, 1, false); // Invest, custeio,man.in
      Add('SETOR', ftString, 2, false);
      Add('TPMOV', ftiNTEGER, 0, false);
      Add('DESCTPMOV', ftString, 20, false);
      Add('ORIGEM', ftiNTEGER, 0, false);
      // 3 = insumos diretos
      Add('HISTORICO', ftString, 70, false);
      Add('CENTRO', ftString, 4, false);
      Add('VALOR', ftFloat, 0, false);
      Add('ANOMES', ftString, 8, false);
    end;
    try
      CreateDataSet;
    except
      ShowMessage('Erro ao Criar Tabela' + Name);
      exit;
    end;
  end; // TableCtaCentr

  if tfiltro_Exp <> '' then
  begin
    if oRelGerencial.TableCtaCentr.Filter <> '' then
      oRelGerencial.TableCtaCentr.Filter := oRelGerencial.TableCtaCentr.Filter +
        ' AND ' + tfiltro_Exp
    else
      oRelGerencial.TableCtaCentr.Filter := tfiltro_Exp;
  end;

  oRelGerencial.TableCtaCentr.Filtered := true;

  oRelGerencial.TableCtaCentr.Sort := 'ORIGEM,SETOR,NATUREZA,TPMOV';
  with oRelGerencial.TableCtaCentr do
  begin
    First;
    num_id := 0;
    while not Eof do
    begin
      QrInsumosDiretos.Append;
      INC(num_id, 1);
      QrInsumosDiretos.FieldbyName('ID').asInteger := num_id;
      QrInsumosDiretos.FieldbyName('SETOR').asString :=
        FieldbyName('SETOR').asString;
      QrInsumosDiretos.FieldbyName('NATUREZA').asString :=
        FieldbyName('NATUREZA').asString;
      QrInsumosDiretos.FieldbyName('TPMOV').asInteger := FieldbyName('TPMOV')
        .asInteger;
      QrInsumosDiretos.FieldbyName('DESCTPMOV').asString :=
        TipoMovDesc(FieldbyName('TPMOV').asInteger);

      QrInsumosDiretos.FieldbyName('ORIGEM').asInteger := FieldbyName('ORIGEM')
        .asInteger;

      while not Eof and (QrInsumosDiretos.FieldbyName('SETOR')
        .asString = FieldbyName('SETOR').asString) and
        (QrInsumosDiretos.FieldbyName('NATUREZA').asString = FieldbyName
        ('NATUREZA').asString) and
        (QrInsumosDiretos.FieldbyName('ORIGEM').asInteger = FieldbyName
        ('ORIGEM').asInteger) and
        (QrInsumosDiretos.FieldbyName('TPMOV').asInteger = FieldbyName('TPMOV')
        .asInteger) do
      begin
        QrInsumosDiretos.FieldbyName('VALOR').asFloat :=
          QrInsumosDiretos.FieldbyName('VALOR').asFloat +
          FieldbyName('VALOR').asFloat;
        tdata := data1;
        while tdata <= data2 do
        begin
          anomes := FormatDateTime('yyyymm', tdata);
          QrInsumosDiretos.FieldbyName('VALOR' + anomes).asFloat :=
            QrInsumosDiretos.FieldbyName('VALOR' + anomes).asFloat +
            FieldbyName('VALOR' + anomes).asFloat;
          DecodeDate(tdata, ano, mes, dia);
          INC(mes, 1);
          IF mes > 12 then
          begin
            mes := 1;
            INC(ano, 1);
          end;
          tdata := EncodeDate(ano, mes, 1);
        end;

        tdata := data1;
        while tdata <= data2 do
        begin
          anomes := FormatDateTime('yyyymm', tdata);

          if (FieldbyName('VALOR' + anomes).asFloat <> 0.0) then
          begin
            QrCtaCentrDetalhes.Append;
            QrCtaCentrDetalhes.FieldbyName('ID_OUTRO').asInteger := num_id;
            QrCtaCentrDetalhes.FieldbyName('SETOR').asString :=
              FieldbyName('SETOR').asString;
            QrCtaCentrDetalhes.FieldbyName('NATUREZA').asString :=
              FieldbyName('NATUREZA').asString;
            QrCtaCentrDetalhes.FieldbyName('HISTORICO').asString :=
              FieldbyName('HISTORICO').asString;
            QrCtaCentrDetalhes.FieldbyName('CENTRO').asString :=
              FieldbyName('CENTRO').asString;

            QrCtaCentrDetalhes.FieldbyName('TPMOV').asInteger :=
              FieldbyName('TPMOV').asInteger;
            QrCtaCentrDetalhes.FieldbyName('DESCTPMOV').asString :=
              QrInsumosDiretos.FieldbyName('DESCTPMOV').asString;

            QrCtaCentrDetalhes.FieldbyName('ORIGEM').asInteger :=
              FieldbyName('ORIGEM').asInteger;
            QrCtaCentrDetalhes.FieldbyName('VALOR').asFloat :=
              QrCtaCentrDetalhes.FieldbyName('VALOR').asFloat +
              FieldbyName('VALOR' + anomes).asFloat;

            QrCtaCentrDetalhes.FieldbyName('ANOMES').asString :=
              Meses[strtoint(copy(anomes, 5, 2))] + ' ' + copy(anomes, 1, 4);
            QrCtaCentrDetalhes.Post;
            // tdata := data2+30;
            // continue;
          end;
          DecodeDate(tdata, ano, mes, dia);
          INC(mes, 1);
          IF mes > 12 then
          begin
            mes := 1;
            INC(ano, 1);
          end;
          tdata := EncodeDate(ano, mes, 1);
        end;

        Next;
      end;
      QrInsumosDiretos.Post;
    end;
  end;

//  oQuery := TadoDataSet.Create(self);




  if rbTotais_tipos.ItemIndex = 0  then
     QrInsumosDiretosTotais := PegTotais_FuncaoColuna('NATUREZA',data1,data2)
  else if rbTotais_tipos.ItemIndex = 1  then
     QrInsumosDiretosTotais := PegTotais_FuncaoColuna('ORIGEM',data1,data2)
  else if rbTotais_tipos.ItemIndex = 2  then
     QrInsumosDiretosTotais := PegTotais_FuncaoColuna('DESCTPMOV',data1,data2);






  // Prepara os Insumos
  QrInsumosDiretos.Sort := 'SETOR,NATUREZA,ORIGEM';

  QrInsumosDiretos.FieldbyName('NATUREZA').OnGetText := TipoGetText;
  QrInsumosDiretos.FieldbyName('ORIGEM').OnGetText := OrigemGetText;

  oFiltroInsumosDiretos.oTable := QrInsumosDiretos;
  oFiltroInsumosDiretos.DbGrid := DBGInsumosDiretos;
  dsInsumosDiretos.DataSet := oFiltroInsumosDiretos.oTable;
  oFiltroInsumosDiretos.DbGrid.DataSource := dsInsumosDiretos;

  with oFiltroInsumosDiretos do
  begin
    Campos.Clear;
    if (tsetor = '') then
      Campos.AddValores('SETOR', 'Setor', 6, false, 0);
    Campos.AddValores('NATUREZA', 'Tipo Lanc', 16, false, 0);
    Campos.AddValores('ORIGEM', 'Origem', 14, false, 0);

    Campos.AddValores('DescTPMOV', 'Classificação', 20, false, 0);
    Campos.AddValores('VALOR', 'Total Acum.', 12, true, 0);
    tdata := data1;
    while tdata <= data2 do
    begin
      anomes := FormatDateTime('yyyymm', tdata);
      Campos.AddValores('VALOR' + anomes, Meses[strtoint(copy(anomes, 5, 2))] + ' ' +
        copy(anomes, 1, 4), 10, true, 0);

      DecodeDate(tdata, ano, mes, dia);
      INC(mes, 1);
      IF mes > 12 then
      begin
        mes := 1;
        INC(ano, 1);
      end;
      tdata := EncodeDate(ano, mes, 1);
    end;
  end;

  oFiltroInsumosDiretos.ConfigureDBGrid;
  DBGInsumosDiretos.Columns[2].Alignment := taLeftJustify;//taCenter;




  if rbTotais_tipos.ItemIndex = 0  then
     ConfigureTotais_FuncaoColuna('NATUREZA',rbTotais_tipos.Items[rbTotais_tipos.ItemIndex],data1,data2)
  else if rbTotais_tipos.ItemIndex = 1  then
      ConfigureTotais_FuncaoColuna('ORIGEM',rbTotais_tipos.Items[rbTotais_tipos.ItemIndex],data1,data2)
  else if rbTotais_tipos.ItemIndex = 2  then
      ConfigureTotais_FuncaoColuna('DESCTPMOV',rbTotais_tipos.Items[rbTotais_tipos.ItemIndex],data1,data2);


  // QrCtaCentrDetalhes.Sort := 'ORIGEM,NATUREZA';


  // QrInsumosDiretosTotais.FieldbyName('NATUREZA').OnGetText := TipoGetText;

  oFiltroInsumosDetalhes.oTable := QrCtaCentrDetalhes;
  oFiltroInsumosDetalhes.DbGrid := DBGInsumosDetalhes;
  DsInsumosDetalhes.DataSet := oFiltroInsumosDetalhes.oTable;
  oFiltroInsumosDetalhes.DbGrid.DataSource := DsInsumosDetalhes;

  with oFiltroInsumosDetalhes do
  begin
    Campos.Clear;
    Campos.AddValores('ANOMES', 'anomes', 12, false, 0);
    Campos.AddValores('CENTRO', 'Centro', 6, false, 0);
    Campos.AddValores('HISTORICO', 'Historico', 60, false, 0);

    // Campos.AddValores('DESCTPMOV', 'Tipo', , false, 0);
    Campos.AddValores('VALOR', 'Valor', 12, false, 0);

  end;

  oFiltroInsumosDetalhes.ConfigureDBGrid;

  oFiltroInsumosDiretos.oTable.AfterScroll := Filtro_Insumos;

  oFiltroInsumosDiretos.oTable.First;

end;

function TFrmAcompanha_Orc.Prepare_Tabela_Materiais(tfiltro_Exp: string;
  data1, data2: Tdate): Boolean;
var
  tdata: Tdate;
  anomes, tdesc_unid: string;
  ano, mes, dia: word;
  num_id, npos, i: integer;
  oQuery: TadoDataSet;
begin

  QrMateriais := TadoDataSet.Create(self);

  with QrMateriais do
  begin
    RecordSet := nil;
    Fields.Clear;
    with FieldDefs do
    begin
      Clear;
      Add('ID', ftiNTEGER, 0, false);
      Add('NATUREZA', ftString, 1, false); // Invest, custeio,man.in
      Add('SETOR', ftString, 2, false);
      Add('CODMAT', ftString, 4, false);
      Add('UNID', ftString, 3, false);
      Add('DESCMAT', ftString, 30, false);
      Add('PUNIT', ftFloat, 0, false);
      Add('QUANT', ftFloat, 0, false);
      Add('VALOR', ftFloat, 0, false);

      tdata := data1;
      while tdata <= data2 do
      begin
        anomes := FormatDateTime('yyyymm', tdata);
        Add('QUANT' + anomes, ftFloat, 0, false);
        Add('VALOR' + anomes, ftFloat, 0, false);

        DecodeDate(tdata, ano, mes, dia);
        INC(mes, 1);
        IF mes > 12 then
        begin
          mes := 1;
          INC(ano, 1);
        end;
        tdata := EncodeDate(ano, mes, 1);
      end;
    end;
    try
      CreateDataSet;
    except
      ShowMessage('Erro ao Criar Tabela' + Name);
      exit;
    end;
  end;

  if tfiltro_Exp <> '' then
  begin
    if oRelGerencial.TableMaterial.Filter <> '' then
      oRelGerencial.TableMaterial.Filter := oRelGerencial.TableMaterial.Filter +
        ' AND ' + tfiltro_Exp
    else
      oRelGerencial.TableMaterial.Filter := tfiltro_Exp;
  end;

  oRelGerencial.TableMaterial.Filtered := true;

  oRelGerencial.TableMaterial.Sort := 'SETOR,NATUREZA,CODMAT';
  with oRelGerencial.TableMaterial do
  begin
    First;
    num_id := 0;
    while not Eof do
    begin
      QrMateriais.Append;
      INC(num_id, 1);
      QrMateriais.FieldbyName('ID').asInteger := num_id;
      QrMateriais.FieldbyName('SETOR').asString := FieldbyName('SETOR')
        .asString;
      QrMateriais.FieldbyName('NATUREZA').asString :=
        FieldbyName('NATUREZA').asString;
      QrMateriais.FieldbyName('CODMAT').asString :=
        FieldbyName('CODMAT').asString;
      tdesc_unid := EstoqueDesc_Unid(FieldbyName('CODMAT').asString);
      if tdesc_unid <> '' then
      begin
        npos := Pos('(', tdesc_unid);
        QrMateriais.FieldbyName('DESCMAT').asString :=
          copy(tdesc_unid, 1, npos - 1);
        QrMateriais.FieldbyName('UNID').asString :=
          copy(tdesc_unid, npos + 1, ((length(tdesc_unid) - npos) - 1));
      end;
      // QrMateriais.FieldbyName('UNID').asString := FieldbyName('UNID')
      // .asString;

      while not Eof and (QrMateriais.FieldbyName('SETOR').asString = FieldbyName
        ('SETOR').asString) and
        (QrMateriais.FieldbyName('NATUREZA').asString = FieldbyName('NATUREZA')
        .asString) and (QrMateriais.FieldbyName('CODMAT').asString = FieldbyName
        ('CODMAT').asString)

        do
      begin
        QrMateriais.FieldbyName('QUANT').asFloat :=
          QrMateriais.FieldbyName('QUANT').asFloat +
          FieldbyName('QUANT').asFloat;
        QrMateriais.FieldbyName('VALOR').asFloat :=
          QrMateriais.FieldbyName('VALOR').asFloat +
          FieldbyName('VALOR').asFloat;
        tdata := data1;
        while tdata <= data2 do
        begin
          anomes := FormatDateTime('yyyymm', tdata);
          QrMateriais.FieldbyName('QUANT' + anomes).asFloat :=
            QrMateriais.FieldbyName('QUANT' + anomes).asFloat +
            FieldbyName('QUANT' + anomes).asFloat;
          QrMateriais.FieldbyName('VALOR' + anomes).asFloat :=
            QrMateriais.FieldbyName('VALOR' + anomes).asFloat +
            FieldbyName('VALOR' + anomes).asFloat;
          DecodeDate(tdata, ano, mes, dia);
          INC(mes, 1);
          IF mes > 12 then
          begin
            mes := 1;
            INC(ano, 1);
          end;
          tdata := EncodeDate(ano, mes, 1);
        end;
        Next;
      end;
      QrMateriais.FieldbyName('PUNIT').asFloat :=
        ptRound(QrMateriais.FieldbyName('VALOR').asFloat /
        QrMateriais.FieldbyName('QUANT').asFloat, 3);

      QrMateriais.Post;
    end;
  end;



 if rgTotal_Material.ItemIndex = 0  then
     QrMateriaisTotais := PegTotaisMaterial_FuncaoColuna('NATUREZA',data1,data2)
  else if rgTotal_Material.ItemIndex = 1  then
     QrMateriaisTotais := PegTotaisMaterial_FuncaoColuna('DESCMAT',data1,data2);





  // Prepara os materiais
  QrMateriais.Sort := 'SETOR,NATUREZA,DESCMAT';

  QrMateriais.FieldbyName('NATUREZA').OnGetText := TipoGetText;
  // DataSource1.DataSet := QrMateriais;

  oFiltroMateriais.oTable := QrMateriais;
  oFiltroMateriais.DbGrid := DBGMateriais;
  DsMateriais.DataSet := oFiltroMateriais.oTable;
  oFiltroMateriais.DbGrid.DataSource := DsMateriais;

  with oFiltroMateriais do
  begin
    Campos.Clear;
    if (tsetor = '') then
      Campos.AddValores('SETOR', 'Setor', 6, false, 0);
    Campos.AddValores('NATUREZA', 'Tipo Lanc.', 16, false, 0);
    Campos.AddValores('DESCMAT', 'Material', 40, false, 0);
    Campos.AddValores('UNID', 'Unid', 6, false, 0);
    Campos.AddValores('PUNIT', 'PUnit', 10, false, 0);
    Campos.AddValores('QUANT', 'Quant', 10, false, 0);
    Campos.AddValores('VALOR', 'Valor', 12, true, 0);
    tdata := data1;
    while tdata <= data2 do
    begin
      anomes := FormatDateTime('yyyymm', tdata);
      Campos.AddValores('Quant' + anomes, Meses[strtoint(copy(anomes, 5, 2))] + ' ' +
        copy(anomes, 1, 4) + CHR(13) + '(Qnt)', 10, false, 0);
      Campos.AddValores('VALOR' + anomes, Meses[strtoint(copy(anomes, 5, 2))] + ' ' +
        copy(anomes, 1, 4) + CHR(13) + '(R$)', 10, true, 0);

      DecodeDate(tdata, ano, mes, dia);
      INC(mes, 1);
      IF mes > 12 then
      begin
        mes := 1;
        INC(ano, 1);
      end;
      tdata := EncodeDate(ano, mes, 1);
    end;
  end;


  oFiltroMateriais.ConfigureDBGrid;

  TBCDField(oFiltroMateriais.oTable.FieldbyName('QUANT')).DisplayFormat :=
    '###,##0.000';
  TBCDField(oFiltroMateriais.oTable.FieldbyName('PUNIT')).DisplayFormat :=
    '###,##0.000';

  while tdata <= data2 do
  begin
    anomes := FormatDateTime('yyyymm', tdata);
    TBCDField(oFiltroMateriais.oTable.FieldbyName('QUANT' + anomes))
      .DisplayFormat := '###,##0.000';
    DecodeDate(tdata, ano, mes, dia);
    INC(mes, 1);
    IF mes > 12 then
    begin
      mes := 1;
      INC(ano, 1);
    end;
    tdata := EncodeDate(ano, mes, 1);
  end;


 if rgTotal_Material.ItemIndex = 0  then
     ConfigureTotaisMaterial_FuncaoColuna('NATUREZA',rgTotal_Material.Items[rgTotal_Material.ItemIndex],data1,data2)
  else if rgTotal_Material.ItemIndex = 1  then
      ConfigureTotaisMaterial_FuncaoColuna('DESCMAT',rgTotal_Material.Items[rgTotal_Material.ItemIndex],data1,data2);



{  QrMateriaisTotais.Sort := 'NATUREZA';

  QrMateriaisTotais.FieldbyName('NATUREZA').OnGetText := TipoGetText;

  oFiltroMateriaisTotais.oTable := QrMateriaisTotais;
  oFiltroMateriaisTotais.DbGrid := DBGMateriaisTotal;
  DsMateriaisTotal.DataSet := oFiltroMateriaisTotais.oTable;
  oFiltroMateriaisTotais.DbGrid.DataSource := DsMateriaisTotal;

  with oFiltroMateriaisTotais do
  begin
    Campos.Clear;
    Campos.AddValores('NATUREZA', 'Tipo', 12, false, 0);
    Campos.AddValores('VALOR', 'Totais', 12, true, 0);
    tdata := data1;
    while tdata <= data2 do
    begin
      anomes := FormatDateTime('yyyymm', tdata);
      Campos.AddValores('VALOR' + anomes, Meses[strtoint(copy(anomes, 5, 2))] + '/' +
        copy(anomes, 1, 4), 12, true, 0);

      DecodeDate(tdata, ano, mes, dia);
      INC(mes, 1);
      IF mes > 12 then
      begin
        mes := 1;
        INC(ano, 1);
      end;
      tdata := EncodeDate(ano, mes, 1);
    end;
    // Campos.AddValores('TRABALHADORES', 'TRABALHADORES', 120, false, 0);
  end;

  oFiltroMateriaisTotais.ConfigureDBGrid;
 }




end;

function TFrmAcompanha_Orc.Prepare_Tabela_Trabalhadores(tfiltro_Exp: string;
  data1, data2: Tdate): Boolean;
var
  tdata: Tdate;
  anomes: string;
  ano, mes, dia: word;
  orrayfiltro, orrayProv: TStrings;
  num_id, i: integer;
  oQuery: TadoDataSet;
begin
  QrMov := TadoDataSet.Create(self);
  QrTrab := TadoDataSet.Create(self);
  QrTrabProv := TadoDataSet.Create(self);
  QrCustoModelo := TadoDataSet.Create(self);

  with QrMov do
  begin
    RecordSet := nil;
    Fields.Clear;
    with FieldDefs do
    begin
      Clear;
      Add('ID', ftiNTEGER, 0, false);
      Add('NATUREZA', ftString, 1, false); // Invest, custeio,man.in
      Add('NUMCATEGORIA', ftiNTEGER, 0, false);
      Add('SETOR', ftString, 2, false);
      Add('CENTRO', ftString, 4, false);
      Add('NOMECATEGORIA', ftString, 30, false);
      Add('NUMTRAB', ftiNTEGER, 0, false);
      Add('TOTAL', ftFloat, 0, false);
      Add('HEFETIVA', ftFloat, 0, false);
      Add('DEFETIVA', ftFloat, 0, false);

      tdata := data1;
      while tdata <= data2 do
      begin
        anomes := FormatDateTime('yyyymm', tdata);
        Add('TOTAL' + anomes, ftFloat, 0, false);
        Add('HEFETIVA' + anomes, ftFloat, 0, false);
        Add('DEFETIVA' + anomes, ftFloat, 0, false);

        DecodeDate(tdata, ano, mes, dia);
        INC(mes, 1);
        IF mes > 12 then
        begin
          mes := 1;
          INC(ano, 1);
        end;
        tdata := EncodeDate(ano, mes, 1);
      end;
    end;
    try
      CreateDataSet;
    except
      ShowMessage('Erro ao Criar Tabela' + Name);
      exit;
    end;
  end;

  with QrTrab do
  begin
    RecordSet := nil;
    Fields.Clear;
    with FieldDefs do
    begin
      Clear;
      Add('ID_OUTRO', ftiNTEGER, 0, false);
      Add('SETOR', ftString, 2, false);
      Add('GLECAD', ftString, 4, false);
      Add('TRAB', ftString, 4, false);
      Add('NOMETRAB', ftString, 40, false);
      Add('DEMI', ftDate, 0, false);
      Add('TOTAL', ftFloat, 0, false);
      Add('HEFETIVA', ftFloat, 0, false);
      Add('DEFETIVA', ftFloat, 0, false);
      Add('PERC', ftFloat, 0, false);
    end;

    try
      CreateDataSet;
    except
      ShowMessage('Erro ao Criar Tabela' + Name);
      exit;
    end;

  end;

  with QrTrabProv do
  begin
    RecordSet := nil;
    Fields.Clear;
    with FieldDefs do
    begin
      Clear;
      Add('ID_OUTRO', ftiNTEGER, 0, false);
      Add('SETOR', ftString, 2, false);
      Add('GLECAD', ftString, 4, false);
      Add('TRAB', ftString, 4, false);
      Add('NOMETRAB', ftString, 40, false);
      Add('DEMI', ftDate, 0, false);
      Add('TOTAL', ftFloat, 0, false);
      Add('HEFETIVA', ftFloat, 0, false);
      Add('DEFETIVA', ftFloat, 0, false);
      Add('PERC', ftFloat, 0, false);
    end;

    try
      CreateDataSet;
    except
      ShowMessage('Erro ao Criar Tabela' + Name);
      exit;
    end;

  end;

  with QrCustoModelo do
  begin
    RecordSet := nil;
    Fields.Clear;
    with FieldDefs do
    begin
      Clear;
      Add('ID_OUTRO', ftiNTEGER, 0, false);
      Add('SETOR', ftString, 2, false);
      Add('NUM_MOD', ftString, 2, false);
      Add('CODSER', ftString, 3, false);
      Add('TOTAL', ftFloat, 0, false);
      { Add('APOIO', ftFloat, 0, false);
        Add('CUSTEIO', ftFloat, 0, false);
        Add('INVEST', ftFloat, 0, false); }

    end;

    try
      CreateDataSet;
    except
      ShowMessage('Erro ao Criar Tabela' + Name);
      exit;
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

  {
    1 - ADMINISTRADOR
    1 - ADMINISTRADOR DE FAZENDA
    2 - AUX. ESCRITORIO E ARMAZEM
    3 - AUXILIAR DE ADMINISTRADOR
    4 - AUXILIAR DE ESCRITORIO
    5 - AUXILIAR DE PEDREIRO
    6 - ENC. DEPARTAMENTO PESSOAL
    7 - ENC. DEPTO ADMINISTRATIVO
    8 - JARDINEIRO
    9 - MOTORISTA
    10 - MOTORISTA DE CAMINHAO
    11 - PEDREIRO
    12 - SUPERVISOR ADM FAZENDAS
    13 - TECNICO AGRICOLA
    14 - TRABALHADOR RURAL
    15 - TRABALHADOR RURAL (BARCACEIRO)
    16 - TRABALHADOR RURAL (TROPEIRO)
    17 - TRABALHADOR RURAL (VIGIA)
    18 - TRATORISTA AGRICOLA
  }

  if (oRelGerencial.TableProv.Filter <> '') then
    oRelGerencial.TableProv.Filtered := true;
  oRelGerencial.TableProv.Sort := 'SETOR, NATUREZA,NUMCATEGORIA';

  orrayfiltro := TStringList.Create();
  orrayProv := TStringList.Create();

  with oRelGerencial.TableProv do
  begin
    First;
    num_id := 0;
    while not Eof do
    begin
      QrMov.Append;
      INC(num_id, 1);
      QrMov.FieldbyName('ID').asInteger := num_id;
      QrMov.FieldbyName('SETOR').asString := FieldbyName('SETOR').asString;
      QrMov.FieldbyName('NATUREZA').asString := FieldbyName('NATUREZA')
        .asString;
      QrMov.FieldbyName('NUMCATEGORIA').asInteger := FieldbyName('NUMCATEGORIA')
        .asInteger;

      oRelGerencial.categoria.Filtered := false;
      oRelGerencial.categoria.Filter := 'NUMCAT = ' +
        QrMov.FieldbyName('NUMCATEGORIA').asString;
      oRelGerencial.categoria.Filtered := true;
      if oRelGerencial.categoria.RecordCount > 0 then
        QrMov.FieldbyName('NOMECATEGORIA').asString :=
          oRelGerencial.categoria.FieldbyName('DESCRICAO').asString;
      // end;
      orrayfiltro.Clear;
      orrayProv.Clear;

      while not Eof and (QrMov.FieldbyName('SETOR').asString = FieldbyName
        ('SETOR').asString) and
        (QrMov.FieldbyName('NATUREZA').asString = FieldbyName('NATUREZA')
        .asString) and (QrMov.FieldbyName('NUMCATEGORIA').asString = FieldbyName
        ('NUMCATEGORIA').asString) do
      begin
        QrMov.FieldbyName('TOTAL').asFloat := QrMov.FieldbyName('TOTAL').asFloat
          + FieldbyName('TOTAL').asFloat;
        QrMov.FieldbyName('HEFETIVA').asFloat := QrMov.FieldbyName('HEFETIVA')
          .asFloat + FieldbyName('HEFETIVA').asFloat;

        { QrMov.FieldbyName('APOIO').asFloat := QrMov.FieldbyName('APOIO').asFloat
          + FieldbyName('APOIO').asFloat;
          QrMov.FieldbyName('CUSTEIO').asFloat := QrMov.FieldbyName('CUSTEIO')
          .asFloat + FieldbyName('CUSTEIO').asFloat;
          QrMov.FieldbyName('INVEST').asFloat := QrMov.FieldbyName('INVEST')
          .asFloat + FieldbyName('INVEST').asFloat; }
        tdata := data1;
        while tdata <= data2 do
        begin
          anomes := FormatDateTime('yyyymm', tdata);
          QrMov.FieldbyName('TOTAL' + anomes).asFloat :=
            QrMov.FieldbyName('TOTAL' + anomes).asFloat +
            FieldbyName('TOTAL' + anomes).asFloat;
          QrMov.FieldbyName('HEFETIVA' + anomes).asFloat :=
            QrMov.FieldbyName('HEFETIVA' + anomes).asFloat +
            FieldbyName('HEFETIVA' + anomes).asFloat;
          DecodeDate(tdata, ano, mes, dia);
          INC(mes, 1);
          IF mes > 12 then
          begin
            mes := 1;
            INC(ano, 1);
          end;
          tdata := EncodeDate(ano, mes, 1);
        end;
        QrCustoModelo.Filtered := false;
        QrCustoModelo.Filter := '(ID_OUTRO = ' + inttostr(num_id) + ') and ' +
          '(NUM_MOD = ' + QuotedStr(FieldbyName('NUM_MOD').asString) + ') and '
          + '(CODSER = ' + QuotedStr(FieldbyName('CODSER').asString) + ')';
        QrCustoModelo.Filtered := true;
        if QrCustoModelo.RecordCount > 0 then
        begin
          QrCustoModelo.Edit;
          QrCustoModelo.FieldbyName('TOTAL').asFloat :=
            QrCustoModelo.FieldbyName('TOTAL').asFloat +
            FieldbyName('TOTAL').asFloat;
          QrCustoModelo.Post;
        end
        else
        begin
          QrCustoModelo.Append;
          QrCustoModelo.FieldbyName('TOTAL').asFloat :=
            FieldbyName('TOTAL').asFloat;
          QrCustoModelo.FieldbyName('NUM_MOD').asString :=
            FieldbyName('NUM_MOD').asString;
          QrCustoModelo.FieldbyName('CODSER').asString :=
            FieldbyName('CODSER').asString;
          QrCustoModelo.FieldbyName('ID_OUTRO').asInteger := num_id;

          QrCustoModelo.Post;
        end;

        // if (orrayfiltro.IndexOf(FieldbyName('TRAB').asString) = -1) then
        // begin
        if (FieldbyName('SETOR_ORC').asString = FieldbyName('SETOR').asString)
          and (FieldbyName('NATUREZA_ORC').asString = FieldbyName('NATUREZA')
          .asString) then
        begin
          if (orrayfiltro.IndexOf(FieldbyName('TRAB').asString) = -1) then
          begin
            if ((FieldbyName('DEMI').AsDateTime < StrToDate('01/01/1900')) or
              (FieldbyName('DEMI').AsDateTime > data2)) then
            begin
              orrayfiltro.Add(FieldbyName('TRAB').asString);
              QrTrab.Append;
              QrTrab.FieldbyName('TRAB').asString :=
                FieldbyName('TRAB').asString;
              QrTrab.FieldbyName('NOMETRAB').asString :=
                CltCad_nome(FieldbyName('TRAB').asString);
              QrTrab.FieldbyName('SETOR').asString :=
                FieldbyName('SETOR').asString;
              QrTrab.FieldbyName('GLECAD').asString :=
                FieldbyName('GLECAD').asString;
              QrTrab.FieldbyName('ID_OUTRO').asInteger := num_id;
              QrTrab.FieldbyName('DEMI').AsDateTime := FieldbyName('DEMI')
                .AsDateTime;

              QrTrab.Post;

              QrMov.FieldbyName('NUMTRAB').asInteger :=
                QrMov.FieldbyName('NUMTRAB').asInteger + 1;
            end;

          end;
          QrTrab.Filtered := false;
          QrTrab.Filter := '(TRAB = ' + QuotedStr(FieldbyName('TRAB').asString)
            + ') and ' + '(ID_OUTRO = ' + inttostr(num_id) + ')';
          QrTrab.Filtered := true;
          if (QrTrab.RecordCount > 0) then
          begin
            QrTrab.Edit;
            QrTrab.FieldbyName('TOTAL').asFloat := QrTrab.FieldbyName('TOTAL')
              .asFloat + FieldbyName('TOTAL').asFloat;
            QrTrab.Post;
          end;
          QrTrab.Filtered := false;

        end
        else
        begin
          if (orrayProv.IndexOf(FieldbyName('TRAB').asString) = -1) then
          begin
            orrayProv.Add(FieldbyName('TRAB').asString);
            QrTrabProv.Append;
            QrTrabProv.FieldbyName('TRAB').asString :=
              FieldbyName('TRAB').asString;
            QrTrabProv.FieldbyName('NOMETRAB').asString :=
              '#' + CltCad_nome(FieldbyName('TRAB').asString);
            QrTrabProv.FieldbyName('SETOR').asString :=
              FieldbyName('SETOR').asString;
            QrTrabProv.FieldbyName('GLECAD').asString :=
              FieldbyName('GLECAD').asString;
            QrTrabProv.FieldbyName('ID_OUTRO').asInteger := num_id;
            QrTrabProv.FieldbyName('DEMI').AsDateTime := FieldbyName('DEMI')
              .AsDateTime;
            QrTrabProv.Post;
          end;
          QrTrabProv.Filtered := false;
          QrTrabProv.Filter := '(TRAB = ' +
            QuotedStr(FieldbyName('TRAB').asString) + ') and ' + '(ID_OUTRO = '
            + inttostr(num_id) + ')';
          QrTrabProv.Filtered := true;
          if (QrTrabProv.RecordCount > 0) then
          begin
            QrTrabProv.Edit;
            QrTrabProv.FieldbyName('TOTAL').asFloat :=
              QrTrabProv.FieldbyName('TOTAL').asFloat +
              FieldbyName('TOTAL').asFloat;
            QrTrabProv.Post;
          end;
          QrTrabProv.Filtered := false;

        end;

        // end;
        Next;
      end;
      QrMov.Post;
    end;
  end;


 if rgTotal_Trab.ItemIndex = 0  then
     QrTrabTotais := PegTotaisTrab_FuncaoColuna('NATUREZA',data1,data2)
  else if rgTotal_Trab.ItemIndex = 1  then
     QrTrabTotais := PegTotaisTrab_FuncaoColuna('NOMECATEGORIA',data1,data2);




  QrMov.Filtered := false;
  QrMov.First;
  while not QrMov.Eof do
  begin
    QrMov.Edit;
    QrMov.FieldbyName('DEFETIVA').asFloat :=
      ptRound(QrMov.FieldbyName('HEFETIVA').asFloat / 8, 2);

    tdata := data1;
    while tdata <= data2 do
    begin
      anomes := FormatDateTime('yyyymm', tdata);
      if (QrMov.FieldbyName('HEFETIVA' + anomes).asFloat <> 0.0) then
        QrMov.FieldbyName('DEFETIVA' + anomes).asFloat :=
          ptRound(QrMov.FieldbyName('HEFETIVA' + anomes).asFloat / 8, 2);

      DecodeDate(tdata, ano, mes, dia);
      INC(mes, 1);
      IF mes > 12 then
      begin
        mes := 1;
        INC(ano, 1);
      end;
      tdata := EncodeDate(ano, mes, 1);
    end;
    QrMov.Post;
    QrMov.Next;
  end;

  QrMov.First;


  QrMov.Sort := 'SETOR,NATUREZA,NUMCATEGORIA';
  QrMov.FieldbyName('NATUREZA').OnGetText := TipoGetText;

  // DataSource1.DataSet := QrMov;

  oFiltro.oTable := QrMov;
  oFiltro.DbGrid := DBGrid1;
  DataSource1.DataSet := oFiltro.oTable;
  oFiltro.DbGrid.DataSource := DataSource1;

  with oFiltro do
  begin
    Campos.Clear;
    if (tsetor = '') then
      Campos.AddValores('SETOR', 'Setor', 6, false, 0);
    Campos.AddValores('NATUREZA', 'Tipo Lanc.', 16, false, 0);
    Campos.AddValores('NOMECATEGORIA', 'Categoria', 40, false, 0);
    Campos.AddValores('NUMTRAB', 'Trabs', 6, true, 0);
    Campos.AddValores('DEFETIVA', 'D/H(efetiva)', 10, true, 0);
    // Campos.AddValores('HEFETIVA', 'Hs Trab.', 10, true, 0);
    Campos.AddValores('TOTAL', '     Totais', 12, true, 0);

    tdata := data1;
    while tdata <= data2 do
    begin
      anomes := FormatDateTime('yyyymm', tdata);

      Campos.AddValores('TOTAL' + anomes, Meses[strtoint(copy(anomes, 5, 2))] + ' ' +
        copy(anomes, 1, 4), 10, true, 0);

      DecodeDate(tdata, ano, mes, dia);
      INC(mes, 1);
      IF mes > 12 then
      begin
        mes := 1;
        INC(ano, 1);
      end;
      tdata := EncodeDate(ano, mes, 1);
    end;
    // Campos.AddValores('TRABALHADORES', 'TRABALHADORES', 120, false, 0);
  end;

  // oFiltro.sbTotal := StatusBar1;
  oFiltro.ConfigureDBGrid;
  TBCDField(oFiltro.oTable.FieldbyName('DEFETIVA')).DisplayFormat :=
    '###,##0.00';

  oFiltro.oTable.AfterScroll := Filtro_trabalhadores;

  // oFiltroTrab :=
  oFiltroTrab.oTable := QrTrab;
  oFiltroTrab.DbGrid := DBGTrabalhadores;
  DataSource2.DataSet := oFiltroTrab.oTable;
  oFiltroTrab.DbGrid.DataSource := DataSource2;
  with oFiltroTrab do
  begin
    Campos.Clear;
    Campos.AddValores('TRAB', 'Codigo', 6, false, 0);
    Campos.AddValores('NOMETRAB', 'Nome', 40, false, 0);
    Campos.AddValores('GLECAD', 'Gleba', 6, false, 0);
    Campos.AddValores('PERC', 'Perc(%)', 8, false, 0);
    Campos.AddValores('DEMI', 'Demi', 8, false, 0);
  end;
  oFiltroTrab.ConfigureDBGrid;

  // oFiltroTrab :=
  oFiltroTrabProv.oTable := QrTrabProv;
  oFiltroTrabProv.DbGrid := DBGTrabProv;
  DataSource3.DataSet := oFiltroTrabProv.oTable;
  oFiltroTrabProv.DbGrid.DataSource := DataSource3;
  with oFiltroTrabProv do
  begin
    Campos.Clear;
    Campos.AddValores('Trab', 'Codigo', 6, false, 0);
    Campos.AddValores('NOMETrab', 'Nome', 40, false, 0);
    Campos.AddValores('GLECAD', 'Gleba', 6, false, 0);
    Campos.AddValores('PERC', 'Perc(%)', 8, false, 0);
    Campos.AddValores('DEMI', 'Demi', 8, false, 0);
  end;
  oFiltroTrabProv.ConfigureDBGrid;

  QrCustoModelo.FieldbyName('NUM_MOD').OnGetText := TGetSet.ModeloDescGetText;
  QrCustoModelo.FieldbyName('CODSER').OnGetText := TGetSet.ServicoDescGetText;
  QrCustoModelo.Filtered := false;

  oFiltroCusto.oTable := QrCustoModelo;
  oFiltroCusto.DbGrid := DBGCusto;
  DataSource4.DataSet := oFiltroCusto.oTable;
  oFiltroCusto.DbGrid.DataSource := DataSource4;
  with oFiltroCusto do
  begin
    Campos.Clear;
    Campos.AddValores('num_mod', 'Modelo', 20, false, 0);
    Campos.AddValores('codser', 'Servico', 35, false, 0);
    Campos.AddValores('TOTAL', 'Total', 10, true, 0);
    // Campos.AddValores('DEMI', 'Demi', 8, false, 0);
  end;
  oFiltroCusto.ConfigureDBGrid;

  oFiltro.oTable.First;

   if rgTotal_Trab.ItemIndex = 0  then
     ConfigureTotaisTrab_FuncaoColuna('NATUREZA',rgTotal_Trab.Items[rgTotal_Trab.ItemIndex],data1,data2)
  else if rgTotal_Trab.ItemIndex = 1  then
      ConfigureTotaisTrab_FuncaoColuna('NOMECATEGORIA',rgTotal_Trab.Items[rgTotal_Trab.ItemIndex],data1,data2);

end;

procedure TFrmAcompanha_Orc.RadioGroup1Click(Sender: TObject);
begin
  if (Sender as TRadioGroup).ItemIndex = 0 then
  begin
    pnDetalhe_trab.Visible := false;
    pnTotal_Trab.Visible := false;

    pnTotal_Insumos.Visible := false;
    pnDetalhe_insumos.Visible := false;
    pnTotal_Materiais.Visible := false;
  end
  else if (Sender as TRadioGroup).ItemIndex = 1 then
  begin
    pnDetalhe_trab.Visible := true;
    pnDetalhe_insumos.Visible := true;

    pnTotal_Trab.Visible := false;
    pnTotal_Insumos.Visible := false;
    pnTotal_Materiais.Visible := false;
  end
  else if (Sender as TRadioGroup).ItemIndex = 2 then
  begin
    pnDetalhe_trab.Visible := false;
    pnDetalhe_insumos.Visible := false;
    pnTotal_Trab.Visible := true;
    pnTotal_Insumos.Visible := true;
    pnTotal_Materiais.Visible := true;
  end;

end;

procedure TFrmAcompanha_Orc.rbTotais_TiposClick(Sender: TObject);
var
data1,data2:Tdate;

begin
  data1 := StrToDate(medDataDe.Text);
  data2 := StrToDate(medDataAte.Text);
QrInsumosDiretosTotais.DisableControls;
if (sender as TRadioGroup).ItemIndex = 0 then
begin

  QrInsumosDiretosTotais := PegTotais_FuncaoColuna('NATUREZA',data1,data2);
  ConfigureTotais_FuncaoColuna('NATUREZA',rbTotais_tipos.Items[rbTotais_tipos.ItemIndex],data1,data2)

end
else if (sender as TRadioGroup).ItemIndex = 1  then
begin
     QrInsumosDiretosTotais := PegTotais_FuncaoColuna('ORIGEM',data1,data2);
      ConfigureTotais_FuncaoColuna('ORIGEM',rbTotais_tipos.Items[rbTotais_tipos.ItemIndex],data1,data2);
end
  else if (sender as TRadioGroup).ItemIndex = 2  then
  begin
     QrInsumosDiretosTotais := PegTotais_FuncaoColuna('DESCTPMOV',data1,data2);
     ConfigureTotais_FuncaoColuna('DESCTPMOV',rbTotais_tipos.Items[rbTotais_tipos.ItemIndex],data1,data2)

  end;
QrInsumosDiretosTotais.EnableControls;


end;

function TFrmAcompanha_Orc.Relatorio_Geral: Boolean;
var
  NumLinha, NumCol: integer;
  LinhaMod, LinhaSet, LinhaCentro, tdescCentro, tdescSetor: String;
  data1, data2, dataparc: TDateTime;

  LCID: integer;
  pFileName: OleVAriant;
  NumSheet: IDispatch;
  txls: string;

  i, tamSet, indCentro, indNum, indCod: integer;
  tnomeplan, tliteral: string;
  ListaSoma, LSomaCentro, Servicos: TStrings;
  ano, mes, dia: word;
  contServ: integer;
  tcampo, tsetatual, tcentro, tnummod, tcodser, ticodser, tprod: string;

  totInsumos, totsaldo: double;

  tabelaRelatorio: string;
  prefixoexcel, titulorel: string;
  tipoprod: Boolean;
  str: string;
  ind: integer;
  tfiltro_Exp: string;

  oaux: TExcel_RelatorioGerencial;
  tdata: Tdate;
  anomes: string;
  // num_id: integer;
  // oFiltro: TadoFiltroEspecial;
begin

  oFiltro := TadoFiltroEspecial.Create(self);
  oFiltroTrab := TadoFiltroEspecial.Create(self);
  oFiltroTrabProv := TadoFiltroEspecial.Create(self);
  oFiltroCusto := TadoFiltroEspecial.Create(self);
  oFiltroMateriais := TadoFiltroEspecial.Create(self);
  oFiltroMateriaisTotais := TadoFiltroEspecial.Create(self);
  oFiltroTrabTotais := TadoFiltroEspecial.Create(self);

  oFiltroInsumosDiretos := TadoFiltroEspecial.Create(self);
  oFiltroInsumosDiretosTotais := TadoFiltroEspecial.Create(self);
  oFiltroInsumosDetalhes := TadoFiltroEspecial.Create(self);

  PageControl1.Visible := false;
  // sbDetalhes.Visible := false;
  // Panel3.Visible := false;
  // Panel5.Visible := false;
  { DBGrid1.Visible := false;
    DBGTrabalhadores.Visible := false;
    DBGTrabProv.Visible := false;
    StatusBar1.Visible := false;
    Label4.Visible := false;
    Label5.Visible := false;
    DBGCusto.Visible := false;
    { tipos do modelo....
    'I' == 'INVESTIMENTO '
    'M' == 'MANUT.INVEST.'
    'C' == 'CUSTEIO      '
    'R' == 'RECEITA      '
    'T' == 'TRANSFERENCIA'
    'P' ==  'CUST.PARCEIRO'
    'O' ==  'CUST.OUTORGAN'
  }

  tfiltro_Exp := '';
  if (medDataDe.Text <> '  /  /    ') and (medDataAte.Text <> '  /  /    ') then
  begin
    data1 := StrToDate(medDataDe.Text);
    data2 := StrToDate(medDataAte.Text);
  end;
  dataparc := data2;

  tsetor := '';
  if (cbSetores.ItemIndex > -1) then
  begin
    tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;
    tfiltro_Exp := '(SETOR = ''' + tsetor + ''') ';
  end;
  // tabelaRelatorio := 'PROVREL2';
  prefixoexcel := 'ACOMPANHA_ORC';
  titulorel := 'Acompanhamento Orçamento';

  oRelGerencial.TableProv.Filter := '';
  oRelGerencial.TableProv.Filtered := false;

  // prepara as tabelas para a mão de obra
  Prepare_Tabela_Trabalhadores(tfiltro_Exp, data1, data2);

  oRelGerencial.TableMaterial.Filter := '';
  oRelGerencial.TableMaterial.Filtered := false;
  // prepara as tabelas para materiais
  Prepare_Tabela_Materiais(tfiltro_Exp, data1, data2);

  oRelGerencial.TableCtaCentr.Filter := '';
  oRelGerencial.TableCtaCentr.Filtered := false;

  // prepara as tabelas para insumos
  Prepare_Tabela_InsumosDiretos(tfiltro_Exp, data1, data2);

  { QrTrabTotais.Sort := 'NATUREZA';

    QrTrabTotais.FieldbyName('NATUREZA').OnGetText := TipoGetText;

    oFiltroTrabTotais.oTable := QrTrabTotais;
    oFiltroTrabTotais.DbGrid := DBGTrabTotais;
    DsTrabTotais.DataSet := oFiltroTrabTotais.oTable;
    oFiltroTrabTotais.DbGrid.DataSource := DsTrabTotais;

    with oFiltroTrabTotais do
    begin
    Campos.Clear;
    Campos.AddValores('NATUREZA', 'Tipo', 12, false, 0);
    Campos.AddValores('HEFETIVA', 'Hs Trab', 10, true, 0);
    Campos.AddValores('TOTAL', '  Totais', 12, true, 0);

    tdata := data1;
    while tdata <= data2 do
    begin
    anomes := FormatDateTime('yyyymm', tdata);
    Campos.AddValores('Total' + anomes, Meses[strtoint(copy(anomes, 5, 2))] + '/' +
    copy(anomes, 1, 4), 12, true, 0);

    DecodeDate(tdata, ano, mes, dia);
    INC(mes, 1);
    IF mes > 12 then
    begin
    mes := 1;
    INC(ano, 1);
    end;
    tdata := EncodeDate(ano, mes, 1);
    end;
    // Campos.AddValores('TRABALHADORES', 'TRABALHADORES', 120, false, 0);
    end;

  }

  PageControl1.ActivePageIndex := 0;
  PageControl1.Visible := true;
  // StatusBar1.Visible := true;
  // Label4.Visible := true;
  // Label5.Visible := true;
  // sbDetalhes.Visible := true;

  if RadioGroup1.ItemIndex = 0 then
  begin
    pnDetalhe_trab.Visible := false;
    pnTotal_Trab.Visible := false;

    pnTotal_Insumos.Visible := false;
    pnDetalhe_insumos.Visible := false;
    pnTotal_Materiais.Visible := false;
  end
  else if RadioGroup1.ItemIndex = 1 then
  begin
    pnDetalhe_trab.Visible := true;
    pnDetalhe_insumos.Visible := true;

    pnTotal_Trab.Visible := false;
    pnTotal_Insumos.Visible := false;
    pnTotal_Materiais.Visible := false;
  end
  else if RadioGroup1.ItemIndex = 2 then
  begin
    pnDetalhe_trab.Visible := false;
    pnDetalhe_insumos.Visible := false;
    pnTotal_Trab.Visible := true;
    pnTotal_Insumos.Visible := true;
    pnTotal_Materiais.Visible := true;
  end;


  // DBGrid1.Visible := true;
  // DBGTrabalhadores.Visible := true;
  // DBGTrabProv.Visible := true;
  // DBGCusto.Visible := true;
  // DBGrid1.DataSource := DataSource1;

  // oFiltro.ColocaTotal;

  // oFiltroMateriais.ColocaTotalStringGrid;

  exit;

  {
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
  }
  // SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER

  { if tsetor <> '' then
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
    INC(oaux.indset, 1);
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
    INC(NumCol);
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
    INC(oaux.linhas);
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
    INC(oaux.LocalLinha, 1);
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

    INC(oaux.indset, 1);
    end;

    end;

    // Visible[LCID] := false;
    txls := ExtractFilePAth(ParamStr(0)) + prefixoexcel +
    copy(formatDataArquivo(StrToDate(medDataDe.Text)), 1, 7) + '_a_' +
    copy(formatDataArquivo(StrToDate(medDataAte.Text)), 1, 7) + '.xls';
    OpenDialog1.FileName := txls;
    if OpenDialog1.Execute then
    begin
    txls := OpenDialog1.FileName;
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
    end; }
  result := true;

end;

procedure TFrmAcompanha_Orc.rgTotal_MaterialClick(Sender: TObject);
var
data1,data2:Tdate;

begin
  data1 := StrToDate(medDataDe.Text);
  data2 := StrToDate(medDataAte.Text);
QrMateriaisTotais.DisableControls;
if (sender as TRadioGroup).ItemIndex = 0 then
begin

  QrMateriaisTotais := PegTotaisMaterial_FuncaoColuna('NATUREZA',data1,data2);
  ConfigureTotaisMaterial_FuncaoColuna('NATUREZA',(sender as TRadioGroup).Items[(sender as TRadioGroup).ItemIndex],data1,data2)

end
else if (sender as TRadioGroup).ItemIndex = 1  then
begin
     QrMateriaisTotais := PegTotaisMaterial_FuncaoColuna('DESCMAT',data1,data2);
      ConfigureTotaisMaterial_FuncaoColuna('DESCMAT',(sender as TRadioGroup).Items[(sender as TRadioGroup).ItemIndex],data1,data2);
end;

QrMateriaisTotais.EnableControls;



end;

procedure TFrmAcompanha_Orc.rgTotal_TrabClick(Sender: TObject);
var
data1,data2:Tdate;

begin
  data1 := StrToDate(medDataDe.Text);
  data2 := StrToDate(medDataAte.Text);
QrTrabTotais.DisableControls;
if (sender as TRadioGroup).ItemIndex = 0 then
begin

  QrTrabTotais := PegTotaisTrab_FuncaoColuna('NATUREZA',data1,data2);
  ConfigureTotaisTrab_FuncaoColuna('NATUREZA',(sender as TRadioGroup).Items[(sender as TRadioGroup).ItemIndex],data1,data2)

end
else if (sender as TRadioGroup).ItemIndex = 1  then
begin
     QrTrabTotais := PegTotaisTrab_FuncaoColuna('NOMECATEGORIA',data1,data2);
      ConfigureTotaisTrab_FuncaoColuna('NOMECATEGORIA',(sender as TRadioGroup).Items[(sender as TRadioGroup).ItemIndex],data1,data2);
end;

QrTrabTotais.EnableControls;



end;

procedure TFrmAcompanha_Orc.Filtro_Insumos(DataSet: TDataSet);
begin
  if (DataSet.FieldbyName('ID').asString = '') then
  begin
     exit;
  end;

  oFiltroInsumosDetalhes.oTable.Filtered := false;
  oFiltroInsumosDetalhes.oTable.Filter := 'ID_OUTRO = ' +
    DataSet.FieldbyName('ID').asString;
  oFiltroInsumosDetalhes.oTable.Filtered := true;

end;

procedure TFrmAcompanha_Orc.Filtro_trabalhadores(DataSet: TDataSet);
var
  total, resto: double;
  maior: double;
  tarq: string;
  bMark: TBytes;
begin
  //
  if (DataSet.FieldbyName('ID').asString = '') then
  begin
     exit;
  end;

  oFiltroCusto.oTable.Filtered := false;
  oFiltroCusto.oTable.Filter := 'ID_OUTRO = ' + DataSet.FieldbyName
    ('ID').asString;
  oFiltroCusto.oTable.Filtered := true;

  oFiltroTrab.oTable.DisableControls;
  oFiltroTrabProv.oTable.DisableControls;

  oFiltroTrab.oTable.Filtered := false;
  oFiltroTrab.oTable.Sort := '';
  oFiltroTrab.oTable.Filter := 'ID_OUTRO = ' + DataSet.FieldbyName
    ('ID').asString;
  oFiltroTrab.oTable.Filtered := true;

  oFiltroTrabProv.oTable.Sort := '';
  oFiltroTrabProv.oTable.Filtered := false;
  oFiltroTrabProv.oTable.Filter := 'ID_OUTRO = ' + DataSet.FieldbyName
    ('ID').asString;
  oFiltroTrabProv.oTable.Filtered := true;

  //
  bMark := nil;
  maior := 0;
  resto := 100.0;
  total := DataSet.FieldbyName('TOTAL').asFloat;
  tarq := '';
  oFiltroTrab.oTable.First;
  while (not oFiltroTrab.oTable.Eof) do
  begin
    oFiltroTrab.oTable.Edit;
    oFiltroTrab.oTable.FieldbyName('PERC').asFloat :=
      ptRound(100.0 * (oFiltroTrab.oTable.FieldbyName('TOTAL').asFloat /
      total), 2);
    oFiltroTrab.oTable.Post;
    resto := resto - oFiltroTrab.oTable.FieldbyName('PERC').asFloat;
    if oFiltroTrab.oTable.FieldbyName('PERC').asFloat > maior then
    begin
      tarq := '1';
      bMark := oFiltroTrab.oTable.GetBookmark;
      maior := oFiltroTrab.oTable.FieldbyName('PERC').asFloat;
    end;

    oFiltroTrab.oTable.Next;
  end;

  oFiltroTrabProv.oTable.First;
  while (not oFiltroTrabProv.oTable.Eof) do
  begin
    oFiltroTrabProv.oTable.Edit;
    oFiltroTrabProv.oTable.FieldbyName('PERC').asFloat :=
      ptRound(100.0 * (oFiltroTrabProv.oTable.FieldbyName('TOTAL').asFloat /
      total), 2);
    oFiltroTrabProv.oTable.Post;
    resto := resto - oFiltroTrabProv.oTable.FieldbyName('PERC').asFloat;
    if oFiltroTrabProv.oTable.FieldbyName('PERC').asFloat > maior then
    begin
      tarq := '2';
      bMark := oFiltroTrabProv.oTable.GetBookmark;
      maior := oFiltroTrabProv.oTable.FieldbyName('PERC').asFloat;
    end;

    oFiltroTrabProv.oTable.Next;
  end;
  if (resto <> 0) and (bMark <> nil) then
  begin
    if (tarq = '1') then
    begin
      oFiltroTrab.oTable.GotoBookmark(bMark);
      oFiltroTrab.oTable.Edit;
      oFiltroTrab.oTable.FieldbyName('PERC').asFloat :=
        oFiltroTrab.oTable.FieldbyName('PERC').asFloat + resto;
      oFiltroTrab.oTable.Post;
    end
    else
    begin
      oFiltroTrabProv.oTable.GotoBookmark(bMark);
      oFiltroTrabProv.oTable.Edit;
      oFiltroTrabProv.oTable.FieldbyName('PERC').asFloat :=
        oFiltroTrabProv.oTable.FieldbyName('PERC').asFloat + resto;
      oFiltroTrabProv.oTable.Post;
    end;
  end;
  //
  oFiltroTrab.oTable.Sort := 'PERC DESC';
  oFiltroTrab.oTable.First;
  oFiltroTrabProv.oTable.Sort := 'PERC DESC';
  oFiltroTrabProv.oTable.First;

  oFiltroTrab.oTable.EnableControls;
  oFiltroTrabProv.oTable.EnableControls;

end;

procedure TFrmAcompanha_Orc.cbSetoresEnter(Sender: TObject);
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


procedure TFrmAcompanha_Orc.ConfigureTotais_FuncaoColuna(coluna_pivo,cab: string;data1,data2:Tdate);
var
ano,mes,dia:word;
tdata:Tdate;
anomes:string;

begin

   QrInsumosDiretosTotais.Sort := coluna_pivo;


  QrInsumosDiretosTotais.FieldbyName(coluna_pivo).OnGetText := FuncaoColuna_GetText;

  oFiltroInsumosDiretosTotais.oTable := QrInsumosDiretosTotais;
  oFiltroInsumosDiretosTotais.DbGrid := DBGInsumosDiretosTotais;
  dsInsumosDiretosTotais.DataSet := oFiltroInsumosDiretosTotais.oTable;
  oFiltroInsumosDiretosTotais.DbGrid.DataSource := dsInsumosDiretosTotais;



  with oFiltroInsumosDiretosTotais do
  begin
    Campos.Clear;
    Campos.AddValores(coluna_pivo, cab, 20, false, 0);

    // Campos.AddValores('ORIGEM', 'Categoria', 14, false, 0);

    Campos.AddValores('VALOR', 'Total', 12, true, 0);
    tdata := data1;
    while tdata <= data2 do
    begin
      anomes := FormatDateTime('yyyymm', tdata);
      Campos.AddValores('VALOR' + anomes, Meses[strtoint(copy(anomes, 5, 2))] + ' ' +
        copy(anomes, 1, 4), 12, true, 0);

      DecodeDate(tdata, ano, mes, dia);
      INC(mes, 1);
      IF mes > 12 then
      begin
        mes := 1;
        INC(ano, 1);
      end;
      tdata := EncodeDate(ano, mes, 1);
    end;
  end;

  oFiltroInsumosDiretosTotais.ConfigureDBGrid;

end;


procedure TFrmAcompanha_Orc.Excel1Click(Sender: TObject);
var
odbg : TDBGrid;
tperiodo : String;
data1,data2 : Tdate;
ListaTotal : TStrings;
titulo : string;
begin

if not(self.ActiveControl is TDBGrid) then exit;

odbg := (self.ActiveControl as TDBGrid);
if (odbg.DataSource.DataSet is TAdoDataSet) then
begin
  data1 := StrToDate(medDataDe.Text);
  data2 := StrToDate(medDataAte.Text);
  tperiodo := DataExtendida(Data1) + '  a  ' +
    DataExtendida(Data2);
  ListaTotal := TStringList.Create;
  if ((odbg.Tag >=0) and (odbg.Tag <= 7)) then
      titulo :=  Titulos_dbGrid[odbg.Tag ]
  else
     titulo := copy(odbg.Name,3);

  NovoGenericoExportaExcel(titulo, tperiodo, (odbg.DataSource.DataSet as TAdoDataSet),
      odbg, SaveDialog1, ExcelApplication1, nil);
end;
{
  if oFiltro.otable.RecordCount < 1 then
    exit;
  tperiodo := DataExtendida(dtData1.Date) + '  a  ' +
    DataExtendida(dtData2.Date);
  ListaTotal := TStringList.Create;
  if PageControl1.TabIndex = 0 then
  begin

    NovoGenericoExportaExcel('Almoxarifado Geral ', tperiodo, oFiltro.otable,
      oFiltro.DbGrid, SaveDialog1, ExcelApplication1, ListaTotal);
  end
  else
  begin
    if ofiltroDetalhe.otable.RecordCount < 1 then
      exit;
    NovoGenericoExportaExcel(oFiltro.otable.Fieldbyname('COD').asString + ' ' +
      trim(oFiltro.otable.Fieldbyname('DESCR').asString), tperiodo,
      ofiltroDetalhe.otable, ofiltroDetalhe.DbGrid, SaveDialog1,
      ExcelApplication1, ListaTotal);

  end

}



end;

procedure TFrmAcompanha_Orc.ConfigureTotaisMaterial_FuncaoColuna(coluna_pivo,
  cab: string; data1, data2: Tdate);
var
ano,mes,dia:word;
tdata:Tdate;
anomes:string;

begin

  QrMateriaisTotais.Sort := coluna_pivo;

  QrMateriaisTotais.FieldbyName(coluna_pivo).OnGetText := FuncaoColuna_GetText;

  oFiltroMateriaisTotais.oTable := QrMateriaisTotais;
  oFiltroMateriaisTotais.DbGrid := DBGMateriaisTotal;
  DsMateriaisTotal.DataSet := oFiltroMateriaisTotais.oTable;
  oFiltroMateriaisTotais.DbGrid.DataSource := DsMateriaisTotal;

  with oFiltroMateriaisTotais do
  begin
    Campos.Clear;
    Campos.AddValores(coluna_pivo, cab, 40, false, 0);
    if uppercase(coluna_pivo) <> 'NATUREZA' then
    begin
       Campos.AddValores('UNID', 'UNID', 6, false, 0);
       Campos.AddValores('PUNIT', 'P.Unit', 12, false, 0);
       Campos.AddValores('QUANT', 'Quant.', 12, false, 0);
    end;
    Campos.AddValores('VALOR', '  Totais', 12, false, 0);

    tdata := data1;
    while tdata <= data2 do
    begin
      anomes := FormatDateTime('yyyymm', tdata);
      Campos.AddValores('VALOR' + anomes, Meses[strtoint(copy(anomes, 5, 2))] + ' ' +
        copy(anomes, 1, 4), 12, true, 0);

      DecodeDate(tdata, ano, mes, dia);
      INC(mes, 1);
      IF mes > 12 then
      begin
        mes := 1;
        INC(ano, 1);
      end;
      tdata := EncodeDate(ano, mes, 1);
    end;
    // Campos.AddValores('MateriaisALHADORES', 'MateriaisALHADORES', 120, false, 0);
  end;

  oFiltroMateriaisTotais.ConfigureDBGrid;
  TBCDField(oFiltroMateriaisTotais.oTable.FieldbyName('QUANT')).DisplayFormat :=
    '###,##0.000';

  TBCDField(oFiltroMateriaisTotais.oTable.FieldbyName('PUNIT')).DisplayFormat :=
    '###,##0.000';



end;

procedure TFrmAcompanha_Orc.ConfigureTotaisTrab_FuncaoColuna(coluna_pivo,
  cab: string; data1, data2: Tdate);
var
ano,mes,dia:word;
tdata:Tdate;
anomes:string;

begin

QrTrabTotais.Sort := coluna_pivo;

  QrTrabTotais.FieldbyName(coluna_pivo).OnGetText := FuncaoColuna_GetText;

  oFiltroTrabTotais.oTable := QrTrabTotais;
  oFiltroTrabTotais.DbGrid := DBGTrabTotais;
  DsTrabTotais.DataSet := oFiltroTrabTotais.oTable;
  oFiltroTrabTotais.DbGrid.DataSource := DsTrabTotais;

  with oFiltroTrabTotais do
  begin
    Campos.Clear;
    Campos.AddValores(coluna_pivo, cab, 30, false, 0);
   Campos.AddValores('NUMTRAB', 'N.Trabs', 8, true, 0);
    Campos.AddValores('DEFETIVA', 'D/H(efetiva)', 10, true, 0);
    Campos.AddValores('TOTAL', '  Totais', 12, true, 0);
    Campos.AddValores('DIARIA', 'D/H(R$)', 12, true, 0);


    tdata := data1;
    while tdata <= data2 do
    begin
      anomes := FormatDateTime('yyyymm', tdata);
      Campos.AddValores('Total' + anomes, Meses[strtoint(copy(anomes, 5, 2))] + ' ' +
        copy(anomes, 1, 4), 12, true, 0);

      DecodeDate(tdata, ano, mes, dia);
      INC(mes, 1);
      IF mes > 12 then
      begin
        mes := 1;
        INC(ano, 1);
      end;
      tdata := EncodeDate(ano, mes, 1);
    end;
    // Campos.AddValores('TRABALHADORES', 'TRABALHADORES', 120, false, 0);
  end;

  oFiltroTrabTotais.ConfigureDBGrid;
  TBCDField(oFiltroTrabTotais.oTable.FieldbyName('DEFETIVA')).DisplayFormat :=
    '##,##0.00';
  TBCDField(oFiltroTrabTotais.oTable.FieldbyName('NUMTRAB')).DisplayFormat :=
    '##,##0';


end;






function TFrmAcompanha_Orc.PegTotais_FuncaoColuna(
  coluna_pivo: string;data1, data2: Tdate): TadoDAtaSet;
var
oQuery : TadoDataSet;
tdata:Tdate;
ano,mes,dia:word;
anomes:string;
i : integer;
filtro_mov,sort : string;
filtered : boolean;
Constrolsdisabled : boolean;
bmark : TBytes;
begin
  oQuery := TadoDataSet.Create(self);
  result := TadoDataSet.Create(self);
  with result do
  begin
    RecordSet := nil;
    Fields.Clear;
    with FieldDefs do
    begin
      Clear;
      Add('DESCTPMOV', ftstring, 20, false);
      Add('ORIGEM', ftstring, 2, false);
      Add('NATUREZA', ftString, 1, false); // Invest, custeio,man.in
      Add('VALOR', ftFloat, 0, false);

      tdata := data1;
      while tdata <= data2 do
      begin
        anomes := FormatDateTime('yyyymm', tdata);
        Add('VALOR' + anomes, ftFloat, 0, false);

        DecodeDate(tdata, ano, mes, dia);
        INC(mes, 1);
        IF mes > 12 then
        begin
          mes := 1;
          INC(ano, 1);
        end;
        tdata := EncodeDate(ano, mes, 1);
      end;
    end;
    try
      CreateDataSet;
    except
      ShowMessage('Erro ao Criar Tabela' + Name);
      exit;
    end;
  end;
  filtered := QrInsumosDiretos.Filtered;
  filtro_mov := QrInsumosDiretos.Filter;
  bMark := QrInsumosDiretos.GetBookmark;
  Constrolsdisabled := QrInsumosDiretos.ControlsDisabled;
  QrInsumosDiretos.DisableControls;

  sort := QrInsumosDiretos.Sort;

  QrInsumosDiretos.Filtered := false;
  QrInsumosDiretos.Sort := coluna_pivo;
  QrInsumosDiretos.First;
  with QrInsumosDiretos do
  begin
    First;

    while not Eof do
    begin
      result.Append;
      result.FieldbyName(coluna_pivo).asString :=
           FieldbyName(coluna_pivo).asString;
      while not Eof and (trim(result.FieldbyName(coluna_pivo)
        .asString) = trim(FieldbyName(coluna_pivo).asString)) do // and
      begin
        result.FieldbyName('VALOR').asFloat :=
          result.FieldbyName('VALOR').asFloat +
          FieldbyName('VALOR').asFloat;
        tdata := data1;
        while tdata <= data2 do
        begin
          anomes := FormatDateTime('yyyymm', tdata);
          result.FieldbyName('VALOR' + anomes).asFloat :=
            result.FieldbyName('VALOR' + anomes).asFloat +
            FieldbyName('VALOR' + anomes).asFloat;
          DecodeDate(tdata, ano, mes, dia);
          INC(mes, 1);
          IF mes > 12 then
          begin
            mes := 1;
            INC(ano, 1);
          end;
          tdata := EncodeDate(ano, mes, 1);
        end;
        Next;
      end;
      result.Post;
    end;
    First;
  end;


  oQuery.Clone(result);
  oQuery.RecordSet := nil;
  oQuery.Fields.Clear;
  oQuery.CreateDataSet;

  with result do
  begin
    Filtered := false;
    First;

    while not Eof do
    begin
      oQuery.Append;
      oQuery.FieldbyName(coluna_pivo).asString := 'Z';
      while not Eof
        do
      begin
        oQuery.FieldbyName('VALOR').asFloat := oQuery.FieldbyName('VALOR')
          .asFloat + FieldbyName('VALOR').asFloat;
        tdata := data1;
        while tdata <= data2 do
        begin
          anomes := FormatDateTime('yyyymm', tdata);
          oQuery.FieldbyName('VALOR' + anomes).asFloat :=
            oQuery.FieldbyName('VALOR' + anomes).asFloat +
            FieldbyName('VALOR' + anomes).asFloat;
          DecodeDate(tdata, ano, mes, dia);
          INC(mes, 1);
          IF mes > 12 then
          begin
            mes := 1;
            INC(ano, 1);
          end;
          tdata := EncodeDate(ano, mes, 1);
        end;
        Next;
      end;
      oQuery.Post;
    end;

    First;
  end;
  result.Filter := '';
  result.Filtered := false;



  oQuery.First;
  while not oQuery.Eof do
  begin

    result.Append;
    for i := 0 to oQuery.FieldDefs.Count - 1 do
    begin
      result.FieldbyName(oQuery.FieldDefs[i].Name).Value :=
        oQuery.FieldbyName(oQuery.FieldDefs[i].Name).Value;
    end;
    result.Post;
    oQuery.Next;
  end;
  result.First;


oQuery.Destroy;

if filtered then
begin
  QrInsumosDiretos.Filter := filtro_mov;
  QrInsumosDiretos.Filtered := true;
end;
if sort <> '' then
begin
  QrInsumosDiretos.Sort := sort;
end;
QrInsumosDiretos.GotoBookmark(bMark);
if not Constrolsdisabled then
  QrInsumosDiretos.EnableControls;

end;


function TFrmAcompanha_Orc.PegTotaisMaterial_FuncaoColuna(coluna_pivo: string;
  data1, data2: Tdate): TadoDAtaSet;
var
oQuery : TadoDataSet;
tdata:Tdate;
ano,mes,dia:word;
anomes:string;
i : integer;
filtro_mov,sort : string;
filtered : boolean;
Constrolsdisabled : boolean;
bmark : TBytes;
begin
  oQuery := TadoDataSet.Create(self);
  result := TadoDataSet.Create(self);




  with result do
  begin
    RecordSet := nil;
    Fields.Clear;
    with FieldDefs do
    begin
      Clear;
      Add('NATUREZA', ftString, 1, false); // Invest, custeio,man.in
      Add('DESCMAT', ftString, 40, false);
       Add('UNID', ftString, 6, false);
      Add('VALOR', ftFloat, 0, false);
      Add('QUANT', ftFloat, 0, false);
      Add('PUNIT', ftFloat, 0, false);

      tdata := data1;
      while tdata <= data2 do
      begin
        anomes := FormatDateTime('yyyymm', tdata);
        Add('VALOR' + anomes, ftFloat, 0, false);
        Add('QUANT' + anomes, ftFloat, 0, false);
        DecodeDate(tdata, ano, mes, dia);
        INC(mes, 1);
        IF mes > 12 then
        begin
          mes := 1;
          INC(ano, 1);
        end;
        tdata := EncodeDate(ano, mes, 1);
      end;
    end;
    try
      CreateDataSet;
    except
      ShowMessage('Erro ao Criar Tabela' + Name);
      exit;
    end;
  end;

  filtered := QrMateriais.Filtered;
  filtro_mov := QrMateriais.Filter;
  bMark := QrMateriais.GetBookmark;
  Constrolsdisabled := QrMateriais.ControlsDisabled;
  QrMateriais.DisableControls;

  sort := QrMateriais.Sort;

  QrMateriais.Filtered := false;
  QrMateriais.Sort := coluna_pivo;
  QrMateriais.First;


  with QrMateriais do
  begin
    First;

    while not Eof do
    begin
      result.Append;
      result.FieldbyName(coluna_pivo).asString :=
        FieldbyName(coluna_pivo).asString;
      result.FieldbyName('UNID').asString :=
        FieldbyName('UNID').asString;

      while not Eof and (result.FieldbyName(coluna_pivo)
        .asString = FieldbyName(coluna_pivo).asString) do
      begin
        result.FieldbyName('VALOR').asFloat :=
          result.FieldbyName('VALOR').asFloat +
          FieldbyName('VALOR').asFloat;

        if (UpperCase(coluna_pivo) <> 'NATUREZA') then
           result.FieldbyName('QUANT').asFloat :=
             result.FieldbyName('QUANT').asFloat +
             FieldbyName('QUANT').asFloat;

        tdata := data1;
        while tdata <= data2 do
        begin
          anomes := FormatDateTime('yyyymm', tdata);
          result.FieldbyName('VALOR' + anomes).asFloat :=
            result.FieldbyName('VALOR' + anomes).asFloat +
            FieldbyName('VALOR' + anomes).asFloat;
          if (UpperCase(coluna_pivo) <> 'NATUREZA') then
              result.FieldbyName('QUANT' + anomes).asFloat :=
               result.FieldbyName('QUANT' + anomes).asFloat +
               FieldbyName('QUANT' + anomes).asFloat;

          DecodeDate(tdata, ano, mes, dia);
          INC(mes, 1);
          IF mes > 12 then
          begin
            mes := 1;
            INC(ano, 1);
          end;
          tdata := EncodeDate(ano, mes, 1);
        end;
        Next;
      end;
      if (result.FieldByName('QUANT').AsFloat <> 0)   then
      begin
         result.FieldByName('PUNIT').AsFloat := ptRound(result.FieldbyName('VALOR').asFloat/result.FieldbyName('QUANT').asFloat,3);
      end;

      result.Post;
    end;
    First;
  end;

  oQuery.Clone(result);
  oQuery.RecordSet := nil;
  oQuery.Fields.Clear;
  oQuery.CreateDataSet;

  with result do
  begin
    First;

    while not Eof do
    begin
      oQuery.Append;
      oQuery.FieldbyName(coluna_pivo).asString := 'Z';
      while not Eof do
      begin
        oQuery.FieldbyName('VALOR').asFloat := oQuery.FieldbyName('VALOR')
          .asFloat + FieldbyName('VALOR').asFloat;
       // if (UpperCase(coluna_pivo) <> 'NATUREZA') then
         //    oQuery.FieldbyName('QUANT').asFloat := oQuery.FieldbyName('QUANT')
           //  .asFloat + FieldbyName('QUANT').asFloat;

        tdata := data1;
        while tdata <= data2 do
        begin
          anomes := FormatDateTime('yyyymm', tdata);
          oQuery.FieldbyName('VALOR' + anomes).asFloat :=
            oQuery.FieldbyName('VALOR' + anomes).asFloat +
            FieldbyName('VALOR' + anomes).asFloat;
          //if (UpperCase(coluna_pivo) <> 'NATUREZA') then
           //  oQuery.FieldbyName('QUANT' + anomes).asFloat :=
            //  oQuery.FieldbyName('QUANT' + anomes).asFloat +
            //  FieldbyName('QUANT' + anomes).asFloat;

          DecodeDate(tdata, ano, mes, dia);
          INC(mes, 1);
          IF mes > 12 then
          begin
            mes := 1;
            INC(ano, 1);
          end;
          tdata := EncodeDate(ano, mes, 1);
        end;
        Next;
      end;
      oQuery.Post;
    end;

    First;
  end;
  oQuery.First;
  while not oQuery.Eof do
  begin

    result.Append;
    for i := 0 to oQuery.FieldDefs.Count - 1 do
    begin
      result.FieldbyName(oQuery.FieldDefs[i].Name).Value :=
        oQuery.FieldbyName(oQuery.FieldDefs[i].Name).Value;
    end;
    result.Post;
    oQuery.Next;
  end;
  result.First;

oQuery.Destroy;

if filtered then
begin
  QrMateriais.Filter := filtro_mov;
  QrMateriais.Filtered := true;
end;
if sort <> '' then
begin
  QrMateriais.Sort := sort;
end;
QrMateriais.GotoBookmark(bMark);
if not Constrolsdisabled then
  QrMateriais.EnableControls;


  result.Filtered := false;
  result.First;

end;

function TFrmAcompanha_Orc.PegTotaisTrab_FuncaoColuna(coluna_pivo: string;
  data1, data2: Tdate): TadoDAtaSet;
var
oQuery : TadoDataSet;
tdata:Tdate;
ano,mes,dia:word;
anomes:string;
i : integer;
filtro_mov,sort : string;
filtered : boolean;
Constrolsdisabled : boolean;
bmark : TBytes;
begin
  oQuery := TadoDataSet.Create(self);
  result := TadoDataSet.Create(self);

  result := TadoDataSet.Create(self);
  oQuery := TadoDataSet.Create(self);

  with result do
  begin
    RecordSet := nil;
    Fields.Clear;
    with FieldDefs do
    begin
      Clear;
      Add('NATUREZA', ftString, 1, false); // Invest, custeio,man.in
      Add('NOMECATEGORIA', ftString, 40, false);
      Add('TOTAL', ftFloat, 0, false);
      Add('NUMTRAB', ftInteger, 0, false);
      Add('HEFETIVA', ftFloat, 0, false);
      Add('DEFETIVA', ftFloat, 0, false);
      Add('DIARIA', ftFloat, 0, false);

      tdata := data1;
      while tdata <= data2 do
      begin
        anomes := FormatDateTime('yyyymm', tdata);
        Add('TOTAL' + anomes, ftFloat, 0, false);
        Add('HEFETIVA' + anomes, ftFloat, 0, false);
        Add('DEFETIVA' + anomes, ftFloat, 0, false);
        DecodeDate(tdata, ano, mes, dia);
        INC(mes, 1);
        IF mes > 12 then
        begin
          mes := 1;
          INC(ano, 1);
        end;
        tdata := EncodeDate(ano, mes, 1);
      end;
    end;
    try
      CreateDataSet;
    except
      ShowMessage('Erro ao Criar Tabela' + Name);
      exit;
    end;
  end;

  filtered := QrMov.Filtered;
  filtro_mov := QrMov.Filter;
  bMark := QrMov.GetBookmark;
  Constrolsdisabled := QrMov.ControlsDisabled;
  QrMov.DisableControls;

  sort := QrMov.Sort;

  QrMov.Filtered := false;
  QrMov.Sort := coluna_pivo;
  QrMov.First;


  with QrMov do
  begin
    First;

    while not Eof do
    begin
      result.Append;
      result.FieldbyName(coluna_pivo).asString :=
        FieldbyName(coluna_pivo).asString;
      while not Eof and (result.FieldbyName(coluna_pivo)
        .asString = FieldbyName(coluna_pivo).asString) do
      begin
        result.FieldbyName('TOTAL').asFloat :=
          result.FieldbyName('TOTAL').asFloat +
          FieldbyName('TOTAL').asFloat;

        result.FieldbyName('HEFETIVA').asFloat :=
          result.FieldbyName('HEFETIVA').asFloat +
          FieldbyName('HEFETIVA').asFloat;

        result.FieldbyName('NUMTRAB').asInteger :=
          result.FieldbyName('NUMTRAB').asInteger +
          FieldbyName('NUMTRAB').asInteger;

        tdata := data1;
        while tdata <= data2 do
        begin
          anomes := FormatDateTime('yyyymm', tdata);
          result.FieldbyName('TOTAL' + anomes).asFloat :=
            result.FieldbyName('TOTAL' + anomes).asFloat +
            FieldbyName('TOTAL' + anomes).asFloat;
          result.FieldbyName('HEFETIVA' + anomes).asFloat :=
            result.FieldbyName('HEFETIVA' + anomes).asFloat +
            FieldbyName('HEFETIVA' + anomes).asFloat;

          DecodeDate(tdata, ano, mes, dia);

          INC(mes, 1);
          IF mes > 12 then
          begin
            mes := 1;
            INC(ano, 1);
          end;
          tdata := EncodeDate(ano, mes, 1);
        end;
        Next;
      end;
      result.Post;
    end;
    First;
  end;

  oQuery.Clone(result);
  oQuery.RecordSet := nil;
  oQuery.Fields.Clear;
  oQuery.CreateDataSet;

  with result do
  begin
    First;

    while not Eof do
    begin
      oQuery.Append;
      oQuery.FieldbyName(coluna_pivo).asString := 'Z';
      while not Eof do
      begin
        oQuery.FieldbyName('TOTAL').asFloat := oQuery.FieldbyName('TOTAL')
          .asFloat + FieldbyName('TOTAL').asFloat;
        oQuery.FieldbyName('HEFETIVA').asFloat := oQuery.FieldbyName('HEFETIVA')
          .asFloat + FieldbyName('HEFETIVA').asFloat;
        oQuery.FieldbyName('NUMTRAB').asInteger := oQuery.FieldbyName('NUMTRAB')
          .asInteger + FieldbyName('NUMTRAB').asInteger;


        tdata := data1;
        while tdata <= data2 do
        begin
          anomes := FormatDateTime('yyyymm', tdata);
          oQuery.FieldbyName('TOTAL' + anomes).asFloat :=
            oQuery.FieldbyName('TOTAL' + anomes).asFloat +
            FieldbyName('TOTAL' + anomes).asFloat;
          oQuery.FieldbyName('HEFETIVA' + anomes).asFloat :=
            oQuery.FieldbyName('HEFETIVA' + anomes).asFloat +
            FieldbyName('HEFETIVA' + anomes).asFloat;

          DecodeDate(tdata, ano, mes, dia);
          INC(mes, 1);
          IF mes > 12 then
          begin
            mes := 1;
            INC(ano, 1);
          end;
          tdata := EncodeDate(ano, mes, 1);
        end;
        Next;
      end;
      oQuery.Post;
    end;

    First;
  end;
  oQuery.First;
  while not oQuery.Eof do
  begin

    result.Append;
    for i := 0 to oQuery.FieldDefs.Count - 1 do
    begin
      result.FieldbyName(oQuery.FieldDefs[i].Name).Value :=
        oQuery.FieldbyName(oQuery.FieldDefs[i].Name).Value;
    end;
    result.Post;
    oQuery.Next;
  end;
  result.First;

oQuery.Destroy;

if filtered then
begin
  QrMov.Filter := filtro_mov;
  QrMov.Filtered := true;
end;
if sort <> '' then
begin
  QrMov.Sort := sort;
end;
QrMov.GotoBookmark(bMark);
if not Constrolsdisabled then
  QrMov.EnableControls;


  result.Filtered := false;
  result.First;
  while not result.Eof do
  begin
    result.Edit;
    result.FieldbyName('DEFETIVA').asFloat :=
      ptRound(result.FieldbyName('HEFETIVA').asFloat / 8, 2);
    if (result.FieldbyName('DEFETIVA').asFloat <> 0) then
       result.FieldbyName('DIARIA').asFloat :=
        ptRound(result.FieldbyName('TOTAL').asFloat / result.FieldbyName('DEFETIVA').asFloat, 2);

    tdata := data1;
    while tdata <= data2 do
    begin
      anomes := FormatDateTime('yyyymm', tdata);
      if (result.FieldbyName('HEFETIVA' + anomes).asFloat <> 0.0) then
        result.FieldbyName('DEFETIVA' + anomes).asFloat :=
          ptRound(result.FieldbyName('HEFETIVA' + anomes).asFloat / 8, 2);

      DecodeDate(tdata, ano, mes, dia);
      INC(mes, 1);
      IF mes > 12 then
      begin
        mes := 1;
        INC(ano, 1);
      end;
      tdata := EncodeDate(ano, mes, 1);
    end;
    result.Post;
    result.Next;
  end;
  result.First;


end;














function TFrmAcompanha_Orc.PreenchaPrecMedio(data1, data2: Tdate; tprod: string)
  : TPrecoMedio;
var
  qrVendas: TadoDataSet;
  str: string;
begin
  result := TPrecoMedio.Create;
  qrVendas := TadoDataSet.Create(self);
  str := 'select sum(valor) as vvalor,(sum(quant)) as vquant, (sum(valor)/(sum(quant))) as pmedio from vendas.DBF VENDAS'
    + ' where ' + '  (VENDAS.DATA BETWEEN CTOD(''' +
    FormatDateTime('mm/dd/yyyy', data1) + ''') ' + 'AND CTOD(''' +
    FormatDateTime('mm/dd/yyyy', data2) + ''') ) ' + ' and (VENDAS.PROD = ''' +
    tprod + ''' )';
  qrVendas := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', qrVendas);

  with qrVendas do
  begin
    if qrVendas.RecordCount > 0 then
    begin
      result.PMEDIO := FieldbyName('pmedio').Value;
      result.QUANT := FieldbyName('vquant').Value;
      result.VALOR := FieldbyName('vvalor').Value;
    end;
    Destroy;
  end;

end;

procedure TFrmAcompanha_Orc.Button1Click(Sender: TObject);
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
  { opreco := PreenchaPrecMedio(data1, data2, '  1');
    EDValor.NumVal := (opreco.PMEDIO * 15);
    lbVendas_.Caption := floattostrf(opreco.VALOR, ffnumber, 10, 2);
    LbQuant_.Caption := floattostrf(opreco.QUANT / 15, ffnumber, 10, 2);
    lbVendas_.Visible := true;
    LbQuant_.Visible := true;
    LbValor.Visible := true;
    lbQuant.Visible := true;
    if oRelGerencial <> nil then
    oRelGerencial.PrecoMedio := EDValor.NumVal / 15;
  }
end;

procedure TFrmAcompanha_Orc.FormCreate(Sender: TObject);
begin
  ExcelApplication1 := TExcelApplication.Create(self);
  oRelGerencial := TGerencialRelat.Create(self);
end;

procedure TFrmAcompanha_Orc.FormDestroy(Sender: TObject);
begin
  if oRelGerencial <> nil then
    oRelGerencial.Destroy;
  if ExcelApplication1 <> nil then
    ExcelApplication1.Destroy;

end;

/// ////////////////NOVO RELATORIO GERAL (COM CUSTO E INVESTIMENTO SEPARADOS no mesmo relatorio)

function TFrmAcompanha_Orc.NovoRelatorio_Geral: Boolean;
var
  NumLinha, NumCol: integer;
  LinhaMod, LinhaSet, LinhaCentro, linhaSomaCusteio, linhaSomaInvest,
    tdescCentro, tdescSetor, tsetor: String;
  data1, data2, dataparc: TDateTime;

  LCID: integer;
  pFileName: OleVAriant;
  NumSheet: IDispatch;
  txls: string;
  // velhoCursor: TCursor;
  i, tamSet, indCentro, indNum, indCod: integer;
  tnomeplan, tliteral: string;

  ListaSoma, LSomaCentro, Servicos, LSomaCusteio, LSomaInvest: TStrings;

  ano, mes, dia: word;
  contServ: integer;
  tcampo, tsetatual, tcentro, tnummod, tcodser, ticodser, tprod: string;

  totInsumos, totsaldo: double;
  oQuery, QrMov, QrSetores: TadoDataSet;
  tabelaRelatorio: string;
  prefixoexcel, titulorel: string;
  tipoprod: Boolean;
  str: string;
  ind: integer;
  tfiltro_Exp: string;
  // orrayfiltro: TStrings;
  oaux: TExcel_RelatorioGerencial;
  cor_invest: System.OleVAriant;
  tfilter_absoluto: string;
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
  prefixoexcel := 'ACOMPANHA_ORC';
  titulorel := 'Acompanhamento Orçamento Gerentes';

  // orrayfiltro := TStringList.Create;
  // orrayfiltro := descomprime(Edit1.Text);

  oQuery := TadoDataSet.Create(self);
  QrMov := TadoDataSet.Create(self);
  QrSetores := TadoDataSet.Create(self);
  oQuery.Clone(oRelGerencial.TableProv);

  oQuery.RecordSet := nil;
  oQuery.CreateDataSet;
  QrMov.Clone(oQuery);
  QrMov.RecordSet := nil;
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
  QrSetores.RecordSet := nil;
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
  with ExcelApplication1 do
  begin

    ListaSoma := TStringList.Create;
    LSomaCusteio := TStringList.Create;
    LSomaCentro := TStringList.Create;
    LSomaInvest := TStringList.Create;

    // LSomaCusteio.Clear;
    // LSomaCentro.Clear;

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
          QrSetores.Append;
          QrSetores.FieldbyName('SETOR').asString :=
            FieldbyName('SETOR').asString;
          QrSetores.Post;
          if Sheets.Get_Count < (oaux.indset + 1) then
            Sheets.Add(EmptyParam, EmptyParam, 1, EmptyParam, LCID);
          while not Eof and (tsetatual = FieldbyName('SETOR').asString) do
            QrMov.Next;
          INC(oaux.indset, 1);
        end;
      end;

      tfilter_absoluto := '(ICODSER <> 99) ';

      QrSetores.First;
      oaux.indset := 1;
      while not QrSetores.Eof do
      begin
        // inicio de cada setor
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
          INC(NumCol);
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
          INC(oaux.linhas);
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
          tdescSetor := SetorDesc(QrSetores.FieldbyName('Setor').asString);
          if tdescSetor = '' then
            tdescSetor := 'Falta_Setor_' +
              trim(QrSetores.FieldbyName('Setor').asString);
          oaux.SubTitulo := tdescSetor + ' (MLSA) ';
          oaux.NumPagina := 1;
          oaux.NomeRelatorio := titulorel;
          // nome da planilha excel
          Name := tdescSetor;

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
                        (TransfUnid((FieldbyName('Saida').asFloat +
                        FieldbyName('QUANT').asFloat), true),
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
                        '        ' +
                        ServicoDesc(FieldbyName('CodSer').asString);
                      tcodser := FieldbyName('CODSER').asString;
                      totInsumos := 0;
                      totsaldo := 0;
                      while ((not Eof) and (tsetatual = FieldbyName('SETOR')
                        .asString) and (tcentro = FieldbyName('CENTRO')
                        .asString) and (tnummod = FieldbyName('NUM_MOD')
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
                        (TransfUnid((FieldbyName('Saida').asFloat +
                        FieldbyName('QUANT').asFloat), true),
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
          INC(oaux.LocalLinha, 1);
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

          // if (rgRelatorio.ItemIndex = 2) then // só investimento
          // begin // deletar coluna rateio
          // receitas
          // with Range[Letras[2] + '1', Letras[2] + '1'] do
          // EntireColumn.Delete(ssLeft);
          // end;
          { if (rgRelatorio.ItemIndex = 1) then  // só custeio
            begin       // deletar coluna rateio
            with Range[Letras[9] + '1', Letras[9] + '1'] do
            EntireColumn.Delete(ssLeft);
            // e MAQ e Equip
            with Range[Letras[8] + '1', Letras[8] + '1'] do
            EntireColumn.Delete(ssLeft);
            end;
          }
          // Next;

        end;

        INC(oaux.indset, 1);
        QrSetores.Next;
      end;

      // Visible[LCID] := false;
      if (cbSetores.ItemIndex > -1) then
      begin
        tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;
        prefixoexcel := 'Faz_' + tsetor + '_' + prefixoexcel;
      end;

      // if (rganalitico.ItemIndex = 0) then
      // prefixoexcel := 'ANA_'+prefixoexcel
      // else
      prefixoexcel := 'SINT_' + prefixoexcel;

      txls := ExtractFilePAth(ParamStr(0)) + prefixoexcel +
        copy(formatDataArquivo(StrToDate(medDataDe.Text)), 1, 7) + '_a_' +
        copy(formatDataArquivo(StrToDate(medDataAte.Text)), 1, 7) + '.xls';
      OpenDialog1.FileName := txls;
      if OpenDialog1.Execute then
      begin
        txls := OpenDialog1.FileName;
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

function TFrmAcompanha_Orc.Tabelas_Relatorio(oQuery, QrMov,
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
  // orrayfiltro := descomprime(Edit1.Text);

  { if RadioGroup1.ItemIndex = 0 then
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
    if length(orrayfiltro[ind]) = 5 then
    begin
    tfiltro_Exp := tfiltro_Exp + '( (NUM_MOD = ''' + copy(orrayfiltro[ind],
    1, 2) + '''   ) AND ' + ' (CODSER = ''' + copy(orrayfiltro[ind], 3, 3)
    + ''' )) ';
    end
    else if length(orrayfiltro[ind]) = 3 then
    begin
    tfiltro_Exp := tfiltro_Exp + ' (CODSER = ''' + orrayfiltro[ind]
    + ''' ) ';
    end
    else if length(orrayfiltro[ind]) = 2 then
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
  }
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

  // if (rgAnalitico.ItemIndex = 0) then
  if true then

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
            QrMov.Edit;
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
        Next;
      end;
      oQuery.Post;
    end;
  end;

end;

procedure TFrmAcompanha_Orc.TipoGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  Text := '';
  if (Sender as TStringField).Value = 'A' then
    Text := 'APOIO       '
  else if (Sender as TStringField).Value = 'C' then
    Text := 'CUSTEIO     '

  else if (Sender as TStringField).Value = 'I' then
    Text := 'INVESTIMENTO'
  else if (Sender as TStringField).Value = 'T' then
    Text := '***TOTAIS   '

end;




procedure TFrmAcompanha_Orc.FuncaoColuna_GetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
begin
  Text := '';

  if (Sender as TStringField).Value = 'A' then
    Text := 'APOIO       '
  else if (Sender as TStringField).Value = 'C' then
    Text := 'CUSTEIO     '

  else if (Sender as TStringField).Value = 'I' then
    Text := 'INVESTIMENTO'
  else if trim((Sender as TStringField).Value) = 'Z' then
    Text := '***TOTAIS   '
  else if trim((Sender as TStringField).Value) = '3' then
    Text := 'INSUMOS   '
  else if trim((Sender as TStringField).Value) = '4' then
    Text := 'SERVIÇOS '
  else if trim((Sender as TStringField).Value) = '5' then
    Text := 'MAQ&EQUIP '
  else if trim((Sender as TStringField).Value) = '11' then
    Text := 'FINANCEIRO'
  else
    Text :=  trim((Sender as TStringField).Value);




end;









procedure TFrmAcompanha_Orc.OrigemGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  Text := '';
  if (Sender as TIntegerField).Value = 3 then
    Text := 'INSUMOS   '
  else if (Sender as TIntegerField).Value = 4 then
    Text := 'SERVIÇOS '
  else if (Sender as TIntegerField).Value = 5 then
    Text := 'MAQ&EQUIP '
  else if (Sender as TIntegerField).Value = 11 then
    Text := 'FINANCEIRO'

  else if (Sender as TIntegerField).Value = 99 then
    Text := 'SOMATORIO ';

end;

{ procedure TFrmAcompanha_Orc.TpMovimentoGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
  begin
  Text :=   TipoMovDesc((Sender as TIntegerField).Value);

  end;
}
function TFrmAcompanha_Orc.GlebasdeProducao(produto: string): TadoDataSet;
var
  filtroanterior, sortanterior: widestring;
  filtronovo: string;
  filtrado: Boolean;
begin

  filtroanterior := oRelGerencial.TableProv.Filter;
  sortanterior := oRelGerencial.TableProv.Sort;
  filtrado := oRelGerencial.TableProv.Filtered;

  result := TadoDataSet.Create(self);
  result.RecordSet := nil;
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

end.
