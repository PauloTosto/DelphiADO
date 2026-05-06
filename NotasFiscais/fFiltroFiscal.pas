unit fFiltroFiscal;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  mask,
  StdCtrls, ComCtrls, ExtCtrls, Db, DBctrls, DBGrids, funcoes_obj,
  Buttons, Grids, funcoesfiltro, funcoes_check, NumEdit,
  //dbfuncoes,
  ufuncoes,
  funcoes_hist,System.JSON,
  ActnList, funcoes_server, funcoes_conversao, Data.Win.ADODB, nTableAdo,
  MetodoExposto, DBXJSon, AdoParsePt, System.Actions,eventos_finan; // funcoes,

type
  TfrmFiltroFiscal = class(TForm)
    Panel1: TPanel;
    Label1: TLabel;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    sbMonta: TSpeedButton;
    sbLimpaFiltro: TSpeedButton;
    ActionList1: TActionList;
    actionbotaook: TAction;
    cbPesquiseAvancado: TCheckBox;
    btnOk: TButton;
    btnCancel: TButton;
   // procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure actionbotaookUpdate(Sender: TObject);

    private
      { Private declarations }
     // novocomeco: boolean;
  end;


var
  frmFiltroFiscal: TfrmFiltroFiscal;



implementation



{$R *.DFM}

procedure TfrmFiltroFiscal.actionbotaookUpdate(Sender: TObject);
begin
  //
end;


end.
