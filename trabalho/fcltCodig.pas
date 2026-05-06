unit fcltCodig;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, uFormPad, Vcl.Menus, Vcl.ImgList,
  Vcl.DBActns, System.Actions, Vcl.ActnList, Data.DB, Vcl.ExtCtrls,
  Vcl.ComCtrls, Vcl.ToolWin, Vcl.Grids, Vcl.DBGrids, funcoes_edite,
  funcoes_server, ntableAdo, funcoes_uti, DBXJSON, Adodb;

type
  TFrmCltCodigo = class(TFrmPadrao1)
    Panel1: TPanel;
    DBGrid1: TDBGrid;
    ToolBar1: TToolBar;
    ToolInserte: TToolButton;
    ToolButton2: TToolButton;
    ToolButton3: TToolButton;
    ToolButton4: TToolButton;
    ToolButton5: TToolButton;
    ToolButton6: TToolButton;
    ToolButton7: TToolButton;
    ToolButton8: TToolButton;
    ToolButton9: TToolButton;
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure BeforePost(DataSet: TDataSet);
    procedure BeforeDelete(DataSet: TDataSet);
  private
    oFiltro: TAdoFiltroEspecial;
    adocltcodig: TAdoDataSet;
    oEdite: TArmeEdicao;
    { Private declarations }
  public
    { Public declarations }
  end;

var
  FrmCltCodigo: TFrmCltCodigo;

implementation

uses u_dmadofinan;

{$R *.dfm}

procedure TFrmCltCodigo.BeforeDelete(DataSet: TDataSet);
begin
  if not(MessageDlg('Delete Registro?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;

  DeleteRegistro(DataSet,dmadofinan.PATH_TRABALHO,'CLTCODIG');


end;

procedure TFrmCltCodigo.BeforePost(DataSet: TDataSet);
begin
  if (DataSet.FieldByName('INDCOD').AsString = '') or
    (DataSet.FieldByName('DESCCOD').AsString = '') then
  begin
    ShowMessage('Complete Dados');
    DataSet.Cancel;
    Abort;
    exit;
  end;

  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;

  GraveRegistro(DataSet,dmadofinan.PATH_TRABALHO,'CLTCODIG');


end;

procedure TFrmCltCodigo.FormCreate(Sender: TObject);
begin
  inherited;

  oFiltro := TAdoFiltroEspecial.Create(self);
  adocltcodig := TAdoDataSet.Create(self);

  adocltcodig := DevolveQuery('SELECT * FROM CLTCODIG',
    dmadofinan.PATH_TRABALHO, '', adocltcodig);

  oEdite := TArmeEdicao.Create(self, DBGrid1);
  with oFiltro do
  begin
    otable := adocltcodig;
    otable.BeforePost := BeforePost;
    otable.BeforeDelete := BeforeDelete;
    DBGrid := DBGrid1;
    dsDados.DataSet := otable;
    DBGrid.DataSource := dsDados;
  end;

  with oFiltro do
  begin
    Campos.Clear;
    Campos.AddValores('INDCOD', 'Codigo', 6, false, 0);
    Campos.AddValores('DESCCOD', 'Descricao', 25, false, 0);
    Campos.AddValores('FATOR', 'Fator', 12, true, 0);
    Campos.AddValores('Horas', 'H. Efetivas', 8, true, 0);
    Campos.AddValores('X_Horas', 'H. Extras', 8, true, 0);
    Campos.AddValores('Noturno', 'H.Noturno', 8, true, 0);
    Campos.AddValores('H_Normal', 'H.Feriados', 8, true, 0);
    ConfigureDBGrid;
  end;

  TBCDField(adocltcodig.FieldByName('FATOR')).EditFormat := '#0.000000';
  TBCDField(adocltcodig.FieldByName('FATOR')).DisplayFormat := '#0.000000';
  TBCDField(adocltcodig.FieldByName('HORAS')).EditFormat := '#0.0000';
  TBCDField(adocltcodig.FieldByName('HORAS')).DisplayFormat := '#0.0000';
  TBCDField(adocltcodig.FieldByName('X_HORAS')).EditFormat := '#0.##';
  TBCDField(adocltcodig.FieldByName('X_HORAS')).DisplayFormat := '#0.##';
  TBCDField(adocltcodig.FieldByName('NOTURNO')).EditFormat := '#0.##';
  TBCDField(adocltcodig.FieldByName('NOTURNO')).DisplayFormat := '#0.##';
  TBCDField(adocltcodig.FieldByName('H_NORMAL')).EditFormat := '#0.##';
  TBCDField(adocltcodig.FieldByName('H_NORMAL')).DisplayFormat := '#0.##';

  with oEdite do
  begin
    Clear;
    Add('');

    Cabecalho[Count - 1, 0] := DBGrid1.Columns[0].Title.Caption;
    oEdite[Count - 1, 0] := CrieDBEDit(DBGrid1.Columns[0]);

    Cabecalho[Count - 1, 1] := DBGrid1.Columns[1].Title.Caption;
    oEdite[Count - 1, 1] := CrieDBEDit(DBGrid1.Columns[1]);
    oEdite[Count - 1, 1].Width := DBGrid1.Columns[1].Field.Size * 12;

    Add('');

    Cabecalho[Count - 1, 0] := DBGrid1.Columns[2].Title.Caption;
    oEdite[Count - 1, 0] := CrieDBEDit(DBGrid1.Columns[2]);

    Cabecalho[Count - 1, 1] := DBGrid1.Columns[3].Title.Caption;
    oEdite[Count - 1, 1] := CrieDBEDit(DBGrid1.Columns[3]);
    ArmeEdicao;
  end;
  with oEdite do
  begin
    EPanel.Parent := Panel1.Parent;
    Top := Panel1.Top + 60;
    Left := Panel1.Left + ((Panel1.Width - EPanel.Width) div 2) - 1;
  end;

  EditeDados := oEdite;

end;

procedure TFrmCltCodigo.FormDestroy(Sender: TObject);
begin
  oEdite.Destroy;
  adocltcodig.Destroy;
  oFiltro.Destroy;
  inherited;

end;

end.
