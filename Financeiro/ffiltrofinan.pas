unit ffiltrofinan;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ActnList, StdCtrls, Mask, ComCtrls, Buttons, ExtCtrls,
  Db, DBctrls, DBGrids,  funcoes_obj,
   funcoesfiltro, funcoes_check, NumEdit, ufuncoes, funcoes_hist,  // funcoes,

   ADODB, criteriaclass,OleDB, AdoDBFuncoes, ptNumEdit, System.Actions,eventos_finan;//ntableAdo,
      //dbTables,
type
  TFrmFiltroFinan = class(TForm)
    Panel1: TPanel;
    Label1: TLabel;
    spConsulta: TSpeedButton;
    sbLimpaFiltro: TSpeedButton;
    sbSaida: TSpeedButton;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    MaskEdit1: TMaskEdit;
    MaskEdit2: TMaskEdit;
    MaskEdit3: TMaskEdit;
    MaskEdit4: TMaskEdit;
    MaskEdit5: TMaskEdit;
    MaskEdit6: TMaskEdit;
    ActionList1: TActionList;
    actionbotaook: TAction;
    CBValor: TComboBox;

    sbConsulta: TSpeedButton;
    cbTransferencia: TComboBox;
    cbClassificados: TComboBox;
    CBApropriados: TComboBox;
    MaskEdit7: TMaskEdit;
    procedure sbSaidaClick(Sender: TObject);
  //  procedure spConsultaClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
   // procedure okBotaoClick(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure actionbotaookUpdate(Sender: TObject);
    procedure sbConsultaClick(Sender: TObject);
    procedure spConsultaClick(Sender: TObject);
  private
    { Private declarations }
    Edvalor :TEditNum;
     procedure MonteGrids;


  public
     FormatoUS : TFormatSettings;
     FormatoBR : TFormatSettings
  //  OrdemCampos : TStringLinhas;

    { Public declarations }
  end;

  TobjField = class(TObject)
    tpField   : TClass;
    nomeField : string;
    size : integer;
  end;

//function ExameTransf(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSt):Boolean;

// funcoes do filtro

function ExisteForm(lClass : TFormClass; var fm_Var):boolean;

var

 FrmFiltroFinan: TFrmFiltroFinan;

implementation

uses U_dmAdofinan, ffinan;

{$R *.DFM}


procedure TFrmFiltroFinan.FormCreate(Sender: TObject);
var
Ano,Mes,Dia : word;

begin
//FormatoBR := TFormatSettings.Create;
//FormatoBR.DecimalSeparator := ',';

//FormatoUS := TFormatSettings.Create;
//FormatoUS.DecimalSeparator := '.';


//SysUtils.FormatSettings := FormatoUS;

  EdValor := TEditNum.Create(self);


  dtData1.Date := Date; //EncodeDate(Ano,Mes,Dia);
  dtData2.Date := Date;
  with dmAdoFinan do
  begin
    oPesqFin := TPesquisa.Create(self);
    oPesqFin.Parent := self;
    oPesqFin.TabOrder := 0;
    oPesqFin.Left := 0;
    oPesqFin.Top  := Panel1.top + Panel1.Height+1;
    oPesqFin.width  := Self.Width - 2;
    oPesqFin.Height  := self.Height - oPesqFin.Top - 2;
  end;
  MonteGrids;

end;






procedure TFrmFiltroFinan.FormDestroy(Sender: TObject);
begin
dmAdoFinan.oPesqFin.Destroy;
//SysUtils.FormatSettings := FormatoBR;
end;



procedure TFrmFiltroFinan.sbLimpaFiltroClick(Sender: TObject);
var
i,j : integer;

begin
with dmAdoFinan do
begin

if oPesqFin.Pagina['Geral'] = nil then exit;

with oPesqFin.Pagina['Geral'] do
begin
   for i := 0 to NumLinhas do
      for j := 0 to 2 do
         if (oEdite[i,j] <> nil) and  (oEdite[i,j] is TWinControl) then
         begin
             TWinCOntrol(oEdite[i,j]).parent := self;
             TWinCOntrol(oEdite[i,j]).visible := false;
         end;
end;


oPesqFin.LimpaPaginas;
end;

end;

procedure TFrmFiltroFinan.MonteGrids;
var
campo : TField;
begin
 with dmAdoFinan do
 begin
    with oReceber do
    begin
      Campos.Clear;
      Campos.AddValores('DATA','Data',0,false,0);
      Campos.AddValores('VALOR','Valor',12,true,0);
      Campos.AddValores('CREDITO','Cliente',30,false,0);
      Campos.AddValores('DEBITO','Cta.Fin',5,false,0);
      Campos.AddValores('FORN','Titular',45,false,0);
      Campos.AddValores('HIST','Historico',40,false,0);
      Campos.AddValores('DOC','Doc.Finan.',10,false,0);
      Campos.AddValores('DOC_FISC','N.Fiscal',10,false,0);
      Campos.AddValores('VENC','Dta Emissão',0,false,0);
      Campos.AddValores('OBS','Forma Pg',30,false,0);
    end;
    with oPagar do
    begin
      Campos.Clear;
      Campos.AddValores('DATA','Data',0,false,0);
      Campos.AddValores('VALOR','Valor',12,true,0);
      Campos.AddValores('DEBITO','Fornecedor',30,false,0);
      Campos.AddValores('CREDITO','Cta.Fin',5,false,0);
      Campos.AddValores('FORN','Titular',45,false,0);
      Campos.AddValores('HIST','Historico',40,false,0);
      Campos.AddValores('DOC','Doc.Finan.',10,false,0);
      Campos.AddValores('DOC_FISC','N.Fiscal',10,false,0);
      Campos.AddValores('VENC','Dta Emissão',0,false,0);
      Campos.AddValores('OBS','Forma Pg',30,false,0);
    end;
  end;
end;

procedure TFrmFiltroFinan.sbSaidaClick(Sender: TObject);
begin
 Close;
end;

procedure TFrmFiltroFinan.FormClose(Sender: TObject;
  var Action: TCloseAction);

begin
 If ExisteForm(TFrmFinan,FrmFinan) then
 begin
   frmFinan.show;
   abort;
 end
 else
 begin
    action := caFree;
    with dmAdoFinan do
    begin
      if OReceber.Otable.Active = true then   OReceber.Otable.active := false;
      if OPagar.Otable.Active = true then OPagar.Otable.active := false;;
    end;
 end;


end;

function ExisteForm(lClass : TFormClass; var fm_Var):boolean;
var
i : integer;
begin
result := false;
  for i := 0 to Application.MainForm.MdiChildCount-1 do
     if (Application.MainForm.MdiChildren[i].ClassType = lClass) and
        (Assigned(TForm(fm_var))) and (TForm(fm_var).Name = Application.MainForm.MdiChildren[i].Name) Then
          result := true;

end;



procedure TFrmFiltroFinan.actionbotaookUpdate(Sender: TObject);
begin
with dmAdoFinan do
begin
 if ((OPagar.Otable.Active) and not(oPagar.oTable.state in [dsBrowse])) or
    (( OReceber.Otable.active) and  not (oReceber.oTable.state in [dsBrowse])) then
    (Sender as TAction).enabled := false
 else
    (Sender as TAction).enabled := true;

end;

end;




procedure TFrmFiltroFinan.sbConsultaClick(Sender: TObject);

var
i, ind : integer;

tret : boolean;
tlit : string;

begin

with dmAdoFinan do
begin


 oReceber.oTable.DisableControls;
 oPagar.oTable.DisableControls;

// if OReceber.Otable.Active = true then   OReceber.Otable.Close;
// if OPagar.Otable.Active = true then OPagar.Otable.Close;

// MonteGrids;




 TFinancFiltro.FiltroFinan(DtData1.Date,DtData2.Date);
// dsFinPG.DataSet.EnableControls;
 //dsFinRC.DataSet.EnableControls;

 oReceber.oTable.EnableControls;
 oPagar.oTable.EnableControls;

end;

if frmfinan <> nil then
   frmfinan.recomece := true;


_OpenWindow( TFrmFinan,FrmFinan);





end;

procedure TFrmFiltroFinan.spConsultaClick(Sender: TObject);

var
linhas,numcol, i :integer;
ind, indcontrol, ind2 : integer;

begin

with dmAdoFinan do
begin
  if oPesqFin.Pagina['Geral'] <> nil then exit;


  oPesqFin.Linhas.Add('CTAFIN');  // Débito e Crédito da Conta Financ
  oPesqFin.Linhas.Cabecalho[oPesqFin.Linhas.Count-1,0] := 'Bancos';
  oPesqFin.Linhas.OEdite[oPesqFin.Linhas.Count-1,0] := maskedit5;

  oPesqFin.Linhas.Add('DEBITO/CREDITO');

  oPesqFin.Linhas.Cabecalho[oPesqFin.Linhas.Count-1,0] := 'Contas';
  oPesqFin.Linhas.OEdite[oPesqFin.Linhas.Count-1,0] := maskedit1;
  //oPesqFin.Linhas.OEdite[oPesqFin.Linhas.Count-1,1] := EditNum1;

  oPesqFin.Linhas.Add('HIST');
  oPesqFin.Linhas.Cabecalho[oPesqFin.Linhas.Count-1,0] := 'Historico';
  oPesqFin.Linhas.OEdite[oPesqFin.Linhas.Count-1,0] := maskedit2;

  oPesqFin.Linhas.Add('FORN');
  oPesqFin.Linhas.Cabecalho[oPesqFin.Linhas.Count-1,0] := 'Titular';
  oPesqFin.Linhas.OEdite[oPesqFin.Linhas.Count-1,0] := maskedit3;

  oPesqFin.Linhas.Add('DOC_FISC');
  oPesqFin.Linhas.Cabecalho[oPesqFin.Linhas.Count-1,0] := 'Doc.Fiscal';
  oPesqFin.Linhas.OEdite[oPesqFin.Linhas.Count-1,0] := maskedit4;

  oPesqFin.Linhas.Add('VALOR');
  oPesqFin.Linhas.Cabecalho[oPesqFin.Linhas.Count-1,0] := 'Valor:';
  oPesqFin.Linhas.Funcao[oPesqFin.Linhas.Count-1,0] := @AdoCompareValor;
  oPesqFin.Linhas.OEdite[oPesqFin.Linhas.Count-1,0] :=  CBValor;
  oPesqFin.Linhas.OEdite[oPesqFin.Linhas.Count-1,1] := EdValor;

  oPesqFin.Linhas.Add('');
  oPesqFin.Linhas.Cabecalho[oPesqFin.Linhas.Count-1,0] := 'Transf.Financ.:';
  oPesqFin.Linhas.Funcao[oPesqFin.Linhas.Count-1,0] := @ExameTransf_Fin;
  oPesqFin.Linhas.OEdite[oPesqFin.Linhas.Count-1,0] :=  CBTransferencia;

  oPesqFin.Linhas.Add('DEBITO/CREDITO');
  oPesqFin.Linhas.Cabecalho[oPesqFin.Linhas.Count-1,0] := 'Contabilidade:';
  oPesqFin.Linhas.Funcao[oPesqFin.Linhas.Count-1,0] := @FPassa_Contab_Fin;
  oPesqFin.Linhas.OEdite[oPesqFin.Linhas.Count-1,0] :=  CBClassificados;

  oPesqFin.Linhas.Add('');
  oPesqFin.Linhas.Cabecalho[oPesqFin.Linhas.Count-1,0] := 'Apropriados:';
  oPesqFin.Linhas.Funcao[oPesqFin.Linhas.Count-1,0] := @FPassa_Aprop_fin;
  oPesqFin.Linhas.OEdite[oPesqFin.Linhas.Count-1,0] :=  CBApropriados;

  oPesqFin.Linhas.Add('DOC');
  oPesqFin.Linhas.Cabecalho[oPesqFin.Linhas.Count-1,0] := 'Documento';
  oPesqFin.Linhas.OEdite[oPesqFin.Linhas.Count-1,0] := Maskedit6;




  oPesqFin.NovaPagina('Geral');
  oPesqFin.Pagina['Geral'].Caption := '&1) Lançamentos';

  oPesqFin.ActivePageIndex := 0;

end;

  //DataSource1.Dataset.Active := true;



end;

end.
