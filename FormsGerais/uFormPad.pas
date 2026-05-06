unit uFormPad;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Buttons, ExtCtrls, Db, ufuncoes, dbCtrls, ntableado, ActnList, DBActns,
  ImgList, funcoes_Edite, Menus, ToolWin, ComCtrls, System.Actions,
  System.ImageList;//, dbFuncoes,  DBTables;

type
  TFrmPadrao1 = class(TForm)
    DsDados: TDataSource;
    ActionList1: TActionList;
    ImageList1: TImageList;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    DataSetDelete1: TDataSetDelete;
    MeuMenu: TMainMenu;
    Arquivo1: TMenuItem;
    Incluir1: TMenuItem;
    Alterar1: TMenuItem;
    Deletar1: TMenuItem;
    Consultar1: TMenuItem;
    Confirmar1: TMenuItem;
    Cancelar1: TMenuItem;
    aSair: TMenuItem;
    procedure FormCreate(Sender: TObject);

    procedure bbSairClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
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
    {procedure SairUpdate(Sender: TObject);
    procedure SairExecute(Sender: TObject);
    procedure ConsultarUpdate(Sender: TObject);}
  private
    { Private declarations }
  public
    lAcao: TAcao;
    EditeDados : TArmeEdicao;
    function  fn_valida( pCampo: String ): boolean; virtual;
    Procedure  fn_getCodigo; virtual;
    procedure fn_atualiza; virtual;
    procedure fn_habilitaOk( pHabilita: Boolean );

    { Public declarations }
  end;

var
  FrmPadrao1: TFrmPadrao1;

implementation

{$R *.DFM}

procedure TFrmPadrao1.bbSairClick(Sender: TObject);
begin
  Close;
end;

procedure TFrmPadrao1.FormCreate(Sender: TObject);
begin
// lAcao := acSair;

 // self.HelpFile := ghelpfile;

end;

function TFrmPadrao1.fn_valida( pCampo: String ): boolean;
begin

{ *** Aqui deve ser inserida a função de validação ***}

   Result := True;

end;

Procedure TFrmPadrao1.fn_getCodigo;
begin

//
end;

procedure TFrmPadrao1.fn_habilitaOk(pHabilita: Boolean);
begin

end;


procedure TFrmPadrao1.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := caFree;
end;


procedure TFrmPadrao1.fn_atualiza;
begin

end;












procedure TFrmPadrao1.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsDados <> nil) then  // pecando por excesso
  begin
      EditeDados.Edite;
      dsDados.Edit;
  end;
end;




procedure TFrmPadrao1.DataSetEdit1Update(Sender: TObject);
begin
 if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
   (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
        and not (dsDados.DataSet.State in [dsEdit])
else
   (Sender as TAction).enabled := false;
end;

procedure TFrmPadrao1.DataSetInsert1Execute(Sender: TObject);
begin

 if EditeDados <> nil then
 begin
      EditeDados.Inserte;
      dsDados.Dataset.Insert;
    
 end;

end;

procedure TFrmPadrao1.DataSetInsert1Update(Sender: TObject);
begin
if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
   (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
        and not (dsDados.DataSet.State in [dsEdit,dsInsert])
else
   (Sender as TAction).enabled := false;
end;



procedure TFrmPadrao1.DataSetDelete1Execute(Sender: TObject);
begin
  dsDados.Dataset.delete;
end;

procedure TFrmPadrao1.DataSetDelete1Update(Sender: TObject);
begin
 if (dsDados <> nil)  and (dsDados.Dataset <> nil) then
    (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
            and not (dsDados.DataSet.Bof and dsDados.DataSet.Eof)
            and not (dsDados.DataSet.State in [dsEdit,dsInsert])
 else
    (Sender as TAction).enabled := false;


end;

procedure TFrmPadrao1.DataSetPost1Execute(Sender: TObject);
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

procedure TFrmPadrao1.DataSetPost1Update(Sender: TObject);
begin
   if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
     (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
        and  (dsDados.DataSet.State in dsEditModes)
   else
     (Sender as TAction).enabled := false;

end;

procedure TFrmPadrao1.DataSetCancel1Execute(Sender: TObject);
begin
  dsDados.Dataset.Cancel;
end;


procedure TFrmPadrao1.DataSetCancel1Update(Sender: TObject);
begin
 if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
   (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
        and  (dsDados.DataSet.State in dsEditModes)
else
   (Sender as TAction).enabled := false;


end;





end.
