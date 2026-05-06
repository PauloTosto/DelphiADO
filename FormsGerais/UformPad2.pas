unit UformPad2;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs, funcoes_Edite,
  Menus, ImgList, DBActns, ActnList, Db, Grids, ComCtrls, NumEdit,//,dbfuncoes,
  StdCtrls, Mask, Buttons, ExtCtrls, ToolWin, System.Actions, System.ImageList; // EditNum;

type
  TfrmPadrao2 = class(TForm)
    Panel1: TPanel;
    spMonta: TSpeedButton;
    sbLimpaFiltro: TSpeedButton;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    sbImprime: TSpeedButton;
    dtData1: TDateTimePicker;
    MaskEdit1: TMaskEdit;
    MaskEdit2: TMaskEdit;
    MaskEdit3: TMaskEdit;
    CBValor: TComboBox;
    EDValor: TEditNum;
    cbTransferencia: TComboBox;
    PnPesquisa: TPanel;
    DsDados: TDataSource;
    ActionList1: TActionList;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    ImageList1: TImageList;
    MeuMenu: TMainMenu;
    Arquivo1: TMenuItem;
    Incluir1: TMenuItem;
    Alterar1: TMenuItem;
    Deletar1: TMenuItem;
    Consultar1: TMenuItem;
    Confirmar1: TMenuItem;
    Cancelar1: TMenuItem;
    aSair: TMenuItem;
    Consulta: TDataSetInsert;
    Sair: TDataSetInsert;
    procedure DataSetEdit1Execute(Sender: TObject);
    procedure DataSetEdit1Update(Sender: TObject);
    procedure DataSetInsert1Execute(Sender: TObject);
    procedure DataSetInsert1Update(Sender: TObject);
    procedure DataSetDelete1Execute(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure DataSetPost1Execute(Sender: TObject);
    procedure DataSetPost1Update(Sender: TObject);
    procedure DataSetCancel1Execute(Sender: TObject);
    procedure DataSetCancel1Update(Sender: TObject);
    procedure sbSaidaClick(Sender: TObject);
    procedure ConsultaUpdate(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
   procedure SairExecute(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure FormCreate(Sender: TObject);

  private
    { Private declarations }
  public
      EditeDados : TArmeEdicao;
    // ColunasDouble : Array[0..13] of integer;
    // function ColunaValida(A : array of integer; numero : integer):boolean;
    { Public declarations }
  end;


var
  frmPadrao2: TfrmPadrao2;

implementation

{$R *.DFM}

procedure TFrmPadrao2.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsDados <> nil) then  // pecando por excesso
  begin
    EditeDados.Edite;
    dsDados.Edit;
  end;
end;

procedure TFrmPadrao2.DataSetEdit1Update(Sender: TObject);
begin
 if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
   (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
        and not (dsDados.DataSet.State in [dsEdit,dsInsert])
else
   (Sender as TAction).enabled := false;
end;

procedure TFrmPadrao2.DataSetInsert1Execute(Sender: TObject);
begin

 if EditeDados <> nil then
 begin
    EditeDados.Inserte;
    dsDados.Dataset.Insert;
    
 end;

end;

procedure TFrmPadrao2.DataSetInsert1Update(Sender: TObject);
begin
if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
   (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
         and not (dsDados.DataSet.State in [dsEdit,dsInsert])
else
   (Sender as TAction).enabled := false;
end;



procedure TFrmPadrao2.DataSetDelete1Execute(Sender: TObject);
begin
  dsDados.Dataset.delete;
end;

procedure TFrmPadrao2.DataSetDelete1Update(Sender: TObject);
begin
 if (dsDados <> nil)  and (dsDados.Dataset <> nil) then
    (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
            and not (dsDados.DataSet.Bof and dsDados.DataSet.Eof) and
            (not (dsDados.State in [dsEdit,dsInsert]))
 else
    (Sender as TAction).enabled := false;


end;

procedure TFrmPadrao2.DataSetPost1Execute(Sender: TObject);
//var
 // lNx: Integer;
begin

 if dsDados.Dataset.State in [ dsInsert,dsEdit ] then
   try
     dsDados.Dataset.Post;
   except
     dsDados.DataSet.Cancel;
    end
    else
        dsDados.Dataset.Cancel;


end;

procedure TFrmPadrao2.DataSetPost1Update(Sender: TObject);
begin
   if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
     (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
        and  (dsDados.DataSet.State in dsEditModes)
   else
     (Sender as TAction).enabled := false;

end;

procedure TFrmPadrao2.DataSetCancel1Execute(Sender: TObject);
begin
  dsDados.Dataset.Cancel;
end;


procedure TFrmPadrao2.DataSetCancel1Update(Sender: TObject);
begin
 if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
   (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
        and  (dsDados.DataSet.State in dsEditModes)
else
   (Sender as TAction).enabled := false;


end;








procedure TFrmPadrao2.FormClose(Sender: TObject;
  var Action: TCloseAction);

begin
  action := caFree;

end;

























procedure TFrmPadrao2.SairUpdate(Sender: TObject);
begin
if dsDados.Dataset <> nil then
  begin
    if (dsDados.Dataset.State in dsEditModes)then
       (Sender as TAction).enabled := false
    else  (Sender as TAction).enabled := true;
  end
  else
   (Sender as TAction).enabled := true;

end;

procedure TFrmPadrao2.SairExecute(Sender: TObject);
begin
Close;
end;




procedure TfrmPadrao2.sbSaidaClick(Sender: TObject);
begin
Close;
end;

procedure TfrmPadrao2.ConsultaUpdate(Sender: TObject);
begin
if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
   (Sender as TAction).enabled := true;


end;




procedure TfrmPadrao2.FormCreate(Sender: TObject);
begin
//
end;

end.
