unit ffiltroArvSetores;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ActnList, StdCtrls, Mask, ComCtrls, Buttons, ExtCtrls,
  Db, DBctrls, DBGrids, funcoes_obj,
  funcoesfiltro, funcoes_check,  ufuncoes, funcoes_hist, //dbfuncoes,funcoes,
  funcoes_prev,  ntableAdo,
  ADODB, criteriaclass, funcoes_server, funcoes_uti;

type
  TfrmFiltroArvSetores = class(TForm)
    Panel1: TPanel;
    Label1: TLabel;
    spConsulta: TSpeedButton;
    sbLimpaFiltro: TSpeedButton;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    MaskEdit1: TMaskEdit;
    MaskEdit2: TMaskEdit;
    MaskEdit3: TMaskEdit;
    MaskEdit4: TMaskEdit;
    CBValor: TComboBox;
    // EDValor: TEditNum;
    cbTipoMov: TComboBox;
    CbModelo: TComboBox;
    procedure sbSaidaClick(Sender: TObject);
    // procedure spConsultaClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    // procedure okBotaoClick(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure sbConsultaClick(Sender: TObject);
    procedure spConsultaClick(Sender: TObject);

    private
      { Private declarations }

    public
      oPesquisa: TPesquisa;

      { Public declarations }
  end;

  // funcoes do filtro

function ExisteForm(lClass: TFormClass; var fm_Var): boolean;

var
  frmFiltroArvSetores: TfrmFiltroArvSetores;

implementation

uses fArvoresetores;

{$R *.DFM}

procedure TfrmFiltroArvSetores.FormCreate(Sender: TObject);
begin
  oPesquisa := TPesquisa.Create(self);
  oPesquisa.Parent := self;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;
  oPesquisa.Top := Panel1.Top + Panel1.Height + 1;
  oPesquisa.width := self.width - 2;
  oPesquisa.Height := self.Height - oPesquisa.Top - 2;

end;









procedure TfrmFiltroArvSetores.FormDestroy(Sender: TObject);
begin




  oPesquisa.Destroy;
end;

procedure TfrmFiltroArvSetores.sbLimpaFiltroClick(Sender: TObject);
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
              TWinControl(oEdite[i, j]).visible := false;
            end;
    end;
  oPesquisa.LimpaPaginas;
end;

procedure TfrmFiltroArvSetores.sbSaidaClick(Sender: TObject);
begin
  Close;
end;

procedure TfrmFiltroArvSetores.FormClose(Sender: TObject;
  var Action: TCloseAction);

begin
  If ExisteForm(TFrmArvoreSetores, FrmArvoreSetores) then
    begin
      FrmArvoreSetores.show;
      abort;
    end
  else
    begin
      Action := caFree;
    end;

end;

function ExisteForm(lClass: TFormClass; var fm_Var): boolean;
var
  i: integer;
begin
  result := false;
  for i := 0 to Application.MainForm.MdiChildCount - 1 do
    if (Application.MainForm.MdiChildren[i].ClassType = lClass) and
      (Assigned(TForm(fm_Var))) and
      (TForm(fm_Var).Name = Application.MainForm.MdiChildren[i].Name) Then
      result := true;

end;

procedure TfrmFiltroArvSetores.sbConsultaClick(Sender: TObject);

var
  i, ind: integer;

  tret: boolean;
  tlit: string;

begin

  if FrmArvoreSetores <> nil then
    FrmArvoreSetores.recomece := true;

  _OpenWindow(TFrmArvoreSetores, FrmArvoreSetores);

end;

procedure TfrmFiltroArvSetores.spConsultaClick(Sender: TObject);

var
  linhas, numcol, i: integer;
  ind, indcontrol, ind2: integer;

begin

  if oPesquisa.Pagina['Geral'] <> nil then
    exit;
  oPesquisa.linhas.Clear;

  oPesquisa.linhas.Add('NEGOCIO');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Negocio:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit1;

  oPesquisa.linhas.Add('SETOR');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Peq.Empresa:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit2;

  oPesquisa.linhas.Add('CENTRO');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Centro Resultado:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit3;

  oPesquisa.linhas.Add('QUADRA');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Quadra:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit4;

  oPesquisa.NovaPagina('Geral');
  oPesquisa.Pagina['Geral'].Caption := '&1)Centros';

  oPesquisa.ActivePageIndex := 0;



  // DataSource1.Dataset.Active := true;

end;

end.
