unit fConformidade;

interface

uses


 Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, ComCtrls, NumEdit, StdCtrls, Mask, ExtCtrls, Buttons,
  DBctrls, DBGrids, funcoes_obj, DB, ADODB, funcoes_server,
  funcoesfiltro, funcoes_check, ufuncoes, funcoes_hist, fPadraoOk,
  Printers, ActnList, fqrCLT, funcoes_conversao,
  OleServer, ExcelXP, variants, clipbrd, WordXP, Word2000,
  funcoes_trab_cliente, funcoes_trab_servidor, funcoes_uti, DBXJSON,
  QuickRpt, QRCtrls, QRextra,
  MetodoExposto, ntableado, Json, funcoes_excel, Vcl.WinXCtrls;


{  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Data.DB, Vcl.Grids, Vcl.DBGrids,
  Vcl.ComCtrls, Vcl.StdCtrls, Vcl.Mask, Vcl.ExtCtrls, Vcl.Buttons,
    funcoes_obj,  ADODB, funcoes_server,
  funcoesfiltro, funcoes_check, ufuncoes, funcoes_hist, fPadraoOk,
  Printers, ActnList, fqrCLT, funcoes_conversao,
  OleServer, ExcelXP,  clipbrd, WordXP, Word2000,
   funcoes_uti, DBXJSON,
  //QuickRpt, QRCtrls, QRextra,
  MetodoExposto, ntableado, Json;
 }



type
  TFrmConformidade = class(TForm)
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    rbAtualiza: TRadioGroup;
    sbConsulta: TSpeedButton;
    sbSaida: TSpeedButton;
    spMonta: TSpeedButton;
    sbLimpaFiltro: TSpeedButton;
    PnPesquisa: TPanel;
    SaveDialog1: TSaveDialog;
    PageControl1: TPageControl;
    tsFolha: TTabSheet;
    pnString: TPanel;
    DBGCacauPonto: TDBGrid;
    TabSheet1: TTabSheet;
    Panel2: TPanel;
    sbTotais: TStatusBar;
    DBGInsumosPonto: TDBGrid;
    MaskEdit1: TMaskEdit;
    MaskEdit2: TMaskEdit;
    MaskEdit3: TMaskEdit;
    Label1: TLabel;
    dsCacauPonto: TDataSource;
    dsCacauDetalhePonto: TDataSource;
    dsInsumosMovest: TDataSource;
    dsInsumosDetalhePonto: TDataSource;
    dsCacauProduto: TDataSource;
    dsInsumosPonto: TDataSource;
    DBGCacauDetalhePonto: TDBGrid;
    DBGInsumosDetalhePOnto: TDBGrid;
    Label3: TLabel;
    Panel3: TPanel;
    Panel4: TPanel;
    Label2: TLabel;
    DBGCacauProduto: TDBGrid;
    Label4: TLabel;
    DBGInsumosMovest: TDBGrid;
    sbExcel: TSpeedButton;
    SearchBox1: TSearchBox;
    TabSheet2: TTabSheet;
    Panel5: TPanel;
    Label5: TLabel;
    DBGInsumosNOCLASSIFICADO: TDBGrid;
    dsInsumosNOCLASSIFICADO: TDataSource;
    SearchBox2: TSearchBox;
    LinkLabel1: TLinkLabel;
    LinkLabel2: TLinkLabel;
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure spMontaClick(Sender: TObject);
    procedure sbConsultaClick(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);
    procedure sbSaidaClick(Sender: TObject);
    procedure sbExcelClick(Sender: TObject);
    procedure SearchBox1Change(Sender: TObject);
    procedure SearchBox2Change(Sender: TObject);
  private
    { Private declarations }

    adoCacauPonto: TAdoDAtaSet;
      adoCacauDetalhePonto: TAdoDAtaSet;
    adoCacauProduto: TAdoDAtaSet;
    adoInsumosMovest, adoInsumosPonto: TAdoDAtaSet;
    adoInsumosDetalhePonto: TAdoDAtaSet;
     adoInsumosNOClassificado: TAdoDAtaSet;


    oCacauPonto: TadoFiltroEspecial;
    oCacauDetalhePonto: TadoFiltroEspecial;
    oCacauProduto: TadoFiltroEspecial;
    oInsumosMovest: TadoFiltroEspecial;
    oInsumosPonto: TadoFiltroEspecial;
  oInsumosDetalhePonto: TadoFiltroEspecial;


   oInsumosNOClassificado: TadoFiltroEspecial;



    ExcelApplication1: TExcelApplication;
    WordApplication1: TWordApplication;
    oPesquisa: TPesquisa;

    filtrogrupo : string;
    filtrosetor : string;

    procedure MonteGrids;

    procedure FiltroDetalheCacau(DataSet: TDataSet);
    procedure FiltroDetalheInsumos(DataSet: TDataSet);


  public
    { Public declarations }
  end;

var
  FrmConformidade: TFrmConformidade;

implementation

{$R *.dfm}

procedure TFrmConformidade.FiltroDetalheCacau(DataSet: TDataSet);
var
lgrupo : string;
begin
   if DataSet.RecordCount = 0 then
  begin
     lgrupo := '-1';
  end
  else
  begin
    lgrupo :=  DataSet.FieldByName('grupoTar').AsString;
  end;
  // quant := DataSet.FieldByName('Quant').AsFloat;
  // tdata := DataSet.FieldByName('Data').AsDateTIme;
  oCacauDetalhePOnto.otable.Filtered := false;
  oCacauDetalhePOnto.otable.filter := 'GrupoTar = '+lgrupo;
  oCacauDetalhePOnto.otable.Filtered:= true;

end;

procedure TFrmConformidade.FiltroDetalheInsumos(DataSet: TDataSet);
var
lgrupo : string;
begin
   if DataSet.RecordCount = 0 then
  begin
     lgrupo := '-1';
  end
  else
  begin
    lgrupo :=  DataSet.FieldByName('grupoTar').AsString;
  end;
  // quant := DataSet.FieldByName('Quant').AsFloat;
  // tdata := DataSet.FieldByName('Data').AsDateTIme;
  oInsumosDetalhePOnto.otable.Filtered := false;
  oInsumosDetalhePOnto.otable.filter := 'GrupoTar = '+lgrupo;
  oInsumosDetalhePOnto.otable.filtered:= true;


end;

procedure TFrmConformidade.FormClose(Sender: TObject; var Action: TCloseAction);
begin
    Action := caFree;
end;

procedure TFrmConformidade.FormCreate(Sender: TObject);
var
  Ano, Mes, Dia: word;

begin

  ExcelApplication1 := TExcelApplication.Create(self);
  WordApplication1 := TWordApplication.Create(self);
    adoCacauPonto := TAdoDAtaSet.Create(self);
    adoCacauProduto := TAdoDAtaSet.Create(self);
    adoInsumosMovest :=  TAdoDAtaSet.Create(self);
     adoInsumosPonto :=TAdoDAtaSet.Create(self);

  adoInsumosNOCLassificado :=TAdoDAtaSet.Create(self);




  dtData2.Date := UltimodiaMes(Date); // EncodeDate(Ano,Mes,Dia);

   DecodeDate(Date, Ano, Mes, Dia);



  dtData1.Date := EncodeDate(ano,01,01);


   oCacauPonto := TadoFiltroEspecial.Create(self);
   oCacauProduto:= TadoFiltroEspecial.Create(self);
   oInsumosMovest:= TadoFiltroEspecial.Create(self);
   oInsumosPonto:= TadoFiltroEspecial.Create(self);

   oCacauDetalhePonto := TadoFiltroEspecial.Create(self);
   oInsumosDetalhePonto:= TadoFiltroEspecial.Create(self);

   oInsumosNOCLASSIFICADO:= TadoFiltroEspecial.Create(self);



 {

   oCacauPonto := TadoFiltroEspecial.Create(self);
   oCacauProduto:= TadoFiltroEspecial.Create(self);
   oInsumosMovest:= TadoFiltroEspecial.Create(self);
   oInsumosPonto:= TadoFiltroEspecial.Create(self);

   oCacauDetalhePonto := TadoFiltroEspecial.Create(self);
   oInsumosDetalhePonto:= TadoFiltroEspecial.Create(self);


 oCacau := TadoFiltroEspecial.Create(self);

  with oBanco do
  begin
    otable := folhavirtual;
    dsBanco.DataSet := otable;
    dbGrid := DBGBanco;

  end;
  oBanco.sbTotal := sbTotais;
  DBGBanco.DataSource := dsBanco;
  MonteGrids;
  oBanco.ConfigureDBGrid;
  }




    oPesquisa := TPesquisa.Create(self);
  oPesquisa.Parent := PnPesquisa;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;
  oPesquisa.Top := 0;
  oPesquisa.Align := alclient;



 //
end;



procedure TFrmConformidade.MonteGrids;
begin
  //
  with oCacauPonto do
  begin

    Campos.Clear;
    Campos.AddValores('SETOR', 'Setor', 3, false, 0);
    Campos.AddValores('CENTRO', 'Centro', 6, false, 0);
    Campos.AddValores('Quadra', 'Quadra', 5, false, 0);
    Campos.AddValores('inicio_grp', 'Inicio', 12, false, 0);
    Campos.AddValores('fim_grp', 'Fim', 12, false, 0);
    Campos.AddValores('TIPODESC', 'Descrição Geral', 30, false, 0);
  end;
  with oCacauDetalhePonto do
  begin

    Campos.Clear;
    Campos.AddValores('SETOR', 'Setor', 3, false, 0);
    Campos.AddValores('CENTRO', 'Centro', 6, false, 0);
    Campos.AddValores('Quadra', 'Quadra', 5, false, 0);
    Campos.AddValores('inicioPonto', 'Inicio', 12, false, 0);
    Campos.AddValores('fimPonto', 'Fim', 12, false, 0);
    Campos.AddValores('TRAB', 'Trabalhador', 6, false, 0);
    Campos.AddValores('OK', 'OK', 4, false, 0);
    Campos.AddValores('CODSER', 'Cod.Serv.', 8, false, 0);
    Campos.AddValores('Servico', 'Servico', 25, false, 0);
    Campos.AddValores('Hefetivas', 'Efetivas', 6, false, 0);
    Campos.AddValores('HPagas', 'HPagas', 6, false, 0);
    Campos.AddValores('modelo', 'Num.Mod', 6, false, 0);


  end;
  with oCacauProduto do
  begin
    Campos.Clear;
    // Campos.AddValores('CENTRO', 'Centro', 6, false, 0);
    Campos.AddValores('Quadra', 'Quadra', 5, false, 0);
    Campos.AddValores('SETOR', 'Setor', 3, false, 0);
    Campos.AddValores('SAFRA', 'Safra', 6, false, 0);
    Campos.AddValores('LOTE', 'Lote', 6, false, 0);
    Campos.AddValores('DATACampo', 'DtaCampo', 12, false, 0);
    Campos.AddValores('CAIXAS', 'Caixas', 12, false, 0);
    Campos.AddValores('TIPOPROD', 'Tipo', 5, false, 0);


  end;

  with oInsumosPonto do
  begin
    Campos.Clear;
    Campos.AddValores('SETOR', 'Setor', 3, false, 0);
    Campos.AddValores('CENTRO', 'Centro', 6, false, 0);
    Campos.AddValores('Quadra', 'Quadra', 5, false, 0);
    Campos.AddValores('inicio_grp', 'Inicio', 12, false, 0);
    Campos.AddValores('fim_grp', 'Fim', 12, false, 0);
    Campos.AddValores('TIPODESC', 'Descrição Geral', 30, false, 0);
  end;
  with oInsumosDetalhePonto do
  begin

    Campos.Clear;
    Campos.AddValores('SETOR', 'Setor', 3, false, 0);
    Campos.AddValores('CENTRO', 'Centro', 6, false, 0);
    Campos.AddValores('Quadra', 'Quadra', 5, false, 0);
    Campos.AddValores('inicioPonto', 'Inicio', 12, false, 0);
    Campos.AddValores('fimPonto', 'Fim', 12, false, 0);
    Campos.AddValores('TRAB', 'Trabalhador', 6, false, 0);
    Campos.AddValores('OK', 'OK', 4, false, 0);
    Campos.AddValores('CODSER', 'Cod.Serv.', 8, false, 0);
    Campos.AddValores('Servico', 'Servico', 25, false, 0);
    Campos.AddValores('Hefetivas', 'Efetivas', 6, false, 0);
    Campos.AddValores('HPagas', 'HPagas', 6, false, 0);
    Campos.AddValores('modelo', 'Num.Mod', 6, false, 0);
  end;

  with oInsumosMovest do
  begin
    Campos.Clear;
    Campos.AddValores('DATA', 'DATA', 12, false, 0);
    Campos.AddValores('Quadra', 'Quadra', 5, false, 0);
    Campos.AddValores('SETOR', 'Setor', 3, false, 0);
    Campos.AddValores('GLEBA', 'Gleba', 6, false, 0);
    Campos.AddValores('DEPOSITO', 'Dep.', 6, false, 0);
    Campos.AddValores('COD', 'Codigo', 6, false, 0);
    Campos.AddValores('NomePRODUTO', 'Produto', 30, false, 0);
    Campos.AddValores('CODSER', 'Cod.Serv.', 8, false, 0);
    Campos.AddValores('ServDescri', 'Servico', 25, false, 0);
    Campos.AddValores('QUANT', 'Quantidade', 12, false, 0);
    Campos.AddValores('UNID', 'Un', 6, false, 0);
    Campos.AddValores('PUNIT', 'P.Unitario', 12, false, 0);

  end;

 with oInsumosNOCLASSIFICADO do
  begin
    Campos.Clear;
    Campos.AddValores('TIPO', 'Tp', 6, false, 0);
    Campos.AddValores('TIPODESC', 'Grupo',25, false, 0);
    Campos.AddValores('DATA', 'DATA', 12, false, 0);
    Campos.AddValores('Quadra', 'Quadra', 5, false, 0);
    Campos.AddValores('SETOR', 'Setor', 3, false, 0);
    Campos.AddValores('GLEBA', 'Gleba', 6, false, 0);
    Campos.AddValores('DEPOSITO', 'Dep.', 6, false, 0);
    Campos.AddValores('COD', 'Codigo', 6, false, 0);
    Campos.AddValores('NomePRODUTO', 'Produto', 30, false, 0);
    Campos.AddValores('CODSER', 'Cod.Serv.', 8, false, 0);
    Campos.AddValores('ServDescri', 'Servico', 25, false, 0);
    Campos.AddValores('QUANT', 'Quantidade', 12, false, 0);
    Campos.AddValores('UNID', 'Un', 6, false, 0);
    Campos.AddValores('PUNIT', 'P.Unitario', 12, false, 0);

  end;


end;

procedure TFrmConformidade.sbLimpaFiltroClick(Sender: TObject);
var
  i, j: integer;

begin

  if oPesquisa.Pagina['Geral'] = nil then
    exit;

  with oPesquisa.Pagina['Geral'] do
  begin
    for i := 0 to NumLinhas do
      for j := 0 to 2 do
        if (oEdite[i, j] <> nil) and (oEdite[i, j] is TWinControl) then
        begin
          TWinControl(oEdite[i, j]).Parent := self;
          TWinControl(oEdite[i, j]).Visible := false;
        end;
  end;

  oPesquisa.LimpaPaginas;

end;

procedure TFrmConformidade.sbSaidaClick(Sender: TObject);
begin
Close;
end;

procedure TFrmConformidade.SearchBox1Change(Sender: TObject);
var
texto : string;
begin

texto :=  (Sender as TSearchBox).Text;
filtrosetor := texto;

 if (trim(texto) = '')  then
 begin
    oCacauPOnto.otable.Filter := '';
    oCacauPOnto.otable.Filtered := false;
    oInsumosPOnto.otable.Filter := '';
    oInsumosPOnto.otable.Filtered := false;
    oInsumosMovest.otable.Filter := '';
    oInsumosMovest.otable.Filtered := false;

    oCacauProduto.otable.Filter := '';
    oCacauProduto.otable.Filtered := false;

    oInsumosNOCLASSIFICADO.otable.Filter := '';
    oInsumosNOCLASSIFICADO.otable.Filtered := false;


 end
 else
 begin
    filtrosetor := 'SETOR = '''+texto+'''';
    oCacauPOnto.otable.Filter := 'SETOR = '''+texto+'''';
    oCacauPOnto.otable.Filtered := true;
    oInsumosPOnto.otable.Filter := 'SETOR = '''+texto+'''';
    oInsumosPOnto.otable.Filtered := true;

    oInsumosMovest.otable.Filter := 'SETOR = '''+texto+'''';
    oInsumosMovest.otable.Filtered := true;

    oCacauProduto.otable.Filter := 'SETOR = '''+texto+'''';
    oCacauProduto.otable.Filtered := true;

    oInsumosNOCLASSIFICADO.otable.Filter := 'SETOR = '''+texto+'''';
    oInsumosNOCLASSIFICADO.otable.Filtered := true;





 end;

end;

procedure TFrmConformidade.SearchBox2Change(Sender: TObject);
var
texto : string;
begin

texto :=  (Sender as TSearchBox).Text;
filtrogrupo := texto;

 if (trim(texto) = '')  then
 begin
    oCacauPOnto.otable.Filter := '';
    oCacauPOnto.otable.Filtered := false;
    oInsumosPOnto.otable.Filter := '';
    oInsumosPOnto.otable.Filtered := false;

    oInsumosNOCLASSIFICADO.otable.Filter := '';
    oInsumosNOCLASSIFICADO.otable.Filtered := false;


 end
 else
 begin
    filtrogrupo := 'TIPODESC LIKE '''+texto+'''';
    oCacauPOnto.otable.Filter := 'TIPODESC LIKE '''+texto+'''';
    oCacauPOnto.otable.Filtered := true;
    oInsumosPOnto.otable.Filter := 'TIPODESC LIKE '''+texto+'''';
    oInsumosPOnto.otable.Filtered := true;


    oInsumosNOCLASSIFICADO.otable.Filter := 'TIPODESC LIKE '''+texto+'''';
    oInsumosNOCLASSIFICADO.otable.Filtered := true;
 end;





end;

procedure TFrmConformidade.sbConsultaClick(Sender: TObject);
var
  oJson: TJsonArray;
  listtable : TList;
  vCursor: TCursor;
begin
SearchBox1.Visible := false;
SearchBox2.Visible := false;
LinkLabel1.Visible := false;
LinkLabel2.Visible := false;
sbExcel.Enabled := false;
  Screen.cursor := CRHourGlass;
  listtable := TList.Create;

  filtrosetor := '';
  filtrogrupo := '';
 // adoDiferenca := TAdoDAtaSet.Create(self);

  // listtable.Add(adoDiferenca);

    adoCacauPonto := TAdoDAtaSet.Create(self);
    adoCacauDetalhePonto := TAdoDAtaSet.Create(self);

    adoCacauProduto := TAdoDAtaSet.Create(self);

    adoInsumosPonto :=TAdoDAtaSet.Create(self);
    adoInsumosDetalhePonto :=TAdoDAtaSet.Create(self);
    adoInsumosMovest :=  TAdoDAtaSet.Create(self);

  listtable.Add(adoCacauPonto);
  listtable.Add(  adoCacauDetalhePonto);
  listtable.Add(adoCacauProduto);

  listtable.Add(adoInsumosPonto);
  listtable.Add(adoInsumosDetalhePonto);
  listtable.Add(adoInsumosMovest);
  listtable.Add(adoInsumosNOCLASSIFICADO);




  oJson := TJsonArray.Create;
  oJson.Add('Inicio=' + formatdatetime('yyyy-mm-dd', dtData1.Date));
  oJson.Add('Fim=' + formatdatetime('yyyy-mm-dd', dtData2.Date));
  oJson.Add('atualTarefa=' + inttostr(rbAtualiza.ItemIndex)); // atualiza tudo ou não
  oJson.Add('executeInsumos=' + inttostr(1)); // atualiza tudo ou não
  oJson.Add('sp_numero=651');    //[dbo].[CUSTOFOLHA_CONFORMIDADE]
   //colocar sp





   listtable := Devolve_SP_MULTI(oJson, listtable);


  adoCacauPonto := TAdoDAtaSet(listtable[0]);
  adoCacauDetalhePonto := TAdoDAtaSet(listtable[1]);
  adoCacauProduto := TAdoDAtaSet(listtable[2]);

   adoInsumosPonto := TAdoDAtaSet(listtable[3]);
  adoInsumosDetalhePonto := TAdoDAtaSet(listtable[4]);
  adoInsumosMovest := TAdoDAtaSet(listtable[5]);
  adoInsumosNOCLASSIFICADO := TAdoDAtaSet(listtable[6]);



  with oCacauPonto do
  begin
     otable := adoCacauPonto;
    dsCacauPOnto.DataSet := otable;
    dbGrid := DBGCacauPonto;
    dbGrid.DataSource := dsCacauPOnto;
  end;
  with oCacauDetalhePonto do
  begin
     otable := adoCacauDetalhePonto;
    dsCacauDetalhePOnto.DataSet := otable;
    dbGrid := DBGCacauDetalhePonto;
    dbGrid.DataSource := dsCacauDetalhePOnto;
  end;
  with oCacauProduto do
  begin
     otable := adoCacauProduto;
    dsCacauProduto.DataSet := otable;
    dbGrid := DBGCacauProduto;
    dbGrid.DataSource := dsCacauProduto;
  end;

  with oInsumosPonto do
  begin
     otable := adoInsumosPonto;
    dsInsumosPOnto.DataSet := otable;
    dbGrid := DBGInsumosPonto;
    dbGrid.DataSource := dsInsumosPOnto;
  end;
  with oInsumosDetalhePonto do
  begin
     otable := adoInsumosDetalhePonto;
    dsInsumosDetalhePOnto.DataSet := otable;
    dbGrid := DBGInsumosDetalhePonto;
    dbGrid.DataSource := dsInsumosDetalhePOnto;
  end;
  with oInsumosMovest do
  begin
     otable := adoInsumosMovest;
    dsInsumosMovest.DataSet := otable;
    dbGrid := DBGInsumosMovest;
     dbGrid.DataSource := dsInsumosMovest;
  end;

  with oInsumosNOCLASSIFICADO do
  begin
     otable := adoInsumosNOCLASSIFICADO;
    dsInsumosNOCLASSIFICADO.DataSet := otable;
    dbGrid := DBGInsumosNOCLASSIFICADO;
     dbGrid.DataSource := dsInsumosNOCLASSIFICADO;
  end;




// oBanco.sbTotal := sbTotais;

  MonteGrids;
  oCacauPOnto.ConfigureDBGrid;
  oCacauDetalhePonto.ConfigureDBGrid;
  oCacauProduto.ConfigureDBGrid;
  oInsumosPOnto.ConfigureDBGrid;
  oInsumosDetalhePonto.ConfigureDBGrid;
  oInsumosMovest.ConfigureDBGrid;
  oInsumosNOCLASSIFICADO.ConfigureDBGrid;


  oCacauPOnto.oTable.AfterScroll := FiltroDetalheCacau;
  oInsumosPonto.oTable.AfterScroll := FiltroDetalheInsumos;

  oCacauPOnto.otable.first;
  oInsumosPonto.oTable.First;
  Screen.cursor := vCursor;

sbExcel.Enabled := true;

SearchBox1.Visible := true;
//SearchBox2.Visible := true;
LinkLabel1.Visible := true;
//LinkLabel2.Visible := true;

 // adoDiferenca := TAdoDAtaSet(listtable[0]);
 // adocltfolha := TAdoDAtaSet(listtable[1]);

end;


procedure TFrmConformidade.sbExcelClick(Sender: TObject);
var
  ListaTotal: TStrings;
  ogenerico: TExcel_Generico;
  velhocursor: TCursor;
  periodo: string;
  oFiltro : TadoFiltroEspecial;
  titulo : string;
begin
  velhocursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  try
    //
   if (DBGCacauPonto.Focused) then
   begin
       titulo := 'Cacau PONTO';
       oFiltro := oCacauPonto;
   end;
   if (DBGCacauProduto.Focused) then
    begin
       titulo := 'Cacau LOTE';
       oFiltro := oCacauProduto;
    end;
   if (DBGInsumosPonto.Focused) then
    begin
       titulo := 'Insumos PONTO';
       oFiltro := oInsumosPonto;
    end;
   if (DBGInsumosMovest.Focused) then
    begin
       titulo := 'Insumos Movest';
       oFiltro := oInsumosMovest;
    end;
   if (DBGInsumosNOCLASSIFICADO.Focused) then
    begin
       titulo := 'Insumos Não Classificados';
       oFiltro := oInsumosNOCLASSIFICADO;
    end;

    //    : TadoFiltroEspecial;
  //  oCacauDetalhePonto: TadoFiltroEspecial;
    {oCacauProduto: TadoFiltroEspecial;
    oInsumosMovest: TadoFiltroEspecial;
    oInsumosPonto: TadoFiltroEspecial;
  oInsumosDetalhePonto: TadoFiltroEspecial;
     }

    if oFiltro.oTable.RecordCount < 1 then
      exit;
    ogenerico := TExcel_Generico.Create;
    ogenerico.fatorfonte := 7 / 8;

    try
      FecheExcel;
    except

    end;
    periodo := DataExtendida(dtData1.Date) + '  a  ' +
      DataExtendida(dtData2.Date);

    ogenerico.SuperGenericoExportaExcel(titulo, periodo, oFiltro.oTable,
      oFiltro.DbGrid, SaveDialog1, ExcelApplication1, nil);

  finally
    Screen.Cursor := velhocursor;
  end;

end;



procedure TFrmConformidade.spMontaClick(Sender: TObject);
var
  linhas, numcol, i: integer;
  ind, indcontrol, ind2: integer;

begin
  // sgRelatorio.Visible := false;
  sbLimpaFiltro.Click;
  oPesquisa.LimpaPaginas;
//  cbTransferencia.itemindex := -1;

  // if rbRelatorio.itemindex = 0 then
  // begin
  oPesquisa.linhas.Add('SETOR');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Peq.Empresa:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit1;

 // MaskEdit1.OnExit := SaidoFiltro;

  oPesquisa.linhas.Add('NOME');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Nome TRabalhador:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit2;
  // MaskEdit2.OnExit := SaidoFiltro;

  oPesquisa.linhas.Add('COD');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Trabalhador:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit3;

  // MaskEdit3.OnExit := SaidoFiltro;
  { end
    else
    begin
    oPesquisa.linhas.Add('SETOR');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Peq.Empresa:';
    oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit1;

    oPesquisa.linhas.Add('CENTRO');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Centro Resultado:';
    oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit2;

    oPesquisa.linhas.Add('TRAB');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Trabalhador:';
    oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit3;

    end;
  }
  oPesquisa.NovaPagina('Geral');
  oPesquisa.Pagina['Geral'].Caption := '&1) Cadastro';

  oPesquisa.ActivePageIndex := 0;
  oPesquisa.SetFocus;
 // oPesquisa.OnExit := SaidoFiltro;

end;








end.
