unit fatualizaAlmox;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs,estoque_atualiza,funcoes_estoque,funcoes_conversao,
  Vcl.ComCtrls, Vcl.StdCtrls, Vcl.ExtCtrls,funcoes_server, Vcl.Buttons;

type
  TFrmAtualizaAlmox = class(TForm)
    Panel1: TPanel;
    btnAtualizaGeral: TButton;
    Label1: TLabel;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    SpeedButton1: TSpeedButton;
    rgEscolhas: TRadioGroup;
    procedure btnAtualizaGeralClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  FrmAtualizaAlmox: TFrmAtualizaAlmox;

implementation
uses u_dmadofinan;

{$R *.dfm}

procedure TFrmAtualizaAlmox.btnAtualizaGeralClick(Sender: TObject);
var
  oAtualEstoque: TAtualizaEstoque;

  oatual: TAtualizaEstoqueServer;
  velhoCursor: TCursor;
  oestoqueatual: TAtualizaEstoqueServer;
begin
  // local
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  // exit;
  {
    // para testar localmente....
    oatual := TAtualizaEstoqueServer.Create(self);
    oatual.AtualizeTodosSim(dtData1.DateTime,dtData2.DateTime,dmadofinan.UD_SERVER+'\'+dmadofinan.PATH_BASICO);
    Screen.Cursor :=  velhocursor;
    exit; }

  // Recompilar no servidor
  // remoto

{  oestoqueatual := TAtualizaEstoqueServer.Create(self);
  try
    oestoqueatual.Jato_AtualizeTodosSim(dtData1.DateTime, dtData2.DateTime,
      dmadofinan.UD_MAPCLIENTE); // Jato_AtualizeItem
  except

  end;     }
  Screen.Cursor := velhoCursor;


end;

procedure TFrmAtualizaAlmox.FormCreate(Sender: TObject);
begin

  dtData1.DateTime :=  Date; //  PrimeiroDiaMes(Date);
 // dtData2.DateTime := Date;

end;

procedure TFrmAtualizaAlmox.SpeedButton1Click(Sender: TObject);
var
  oAtualEstoque: TAtualizaEstoque;


  velhoCursor: TCursor;
  oestoqueatual: TAtualizaEstoqueServer; // versao local sem o servico
begin
  // local
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  try



    oAtualEstoque := TAtualizaEstoque.Create(self);
    oAtualEstoque.AtualizePeriodo(dtData1.DateTime, dtData2.DateTime,rgEscolhas.ItemIndex);


 {
   StoreProcedure 271 --
  [dbo].[InsumosAtualize_Novo]
	-- Add the parameters for the stored procedure here
    @DATAATUAL date =  GetDate,
	@cod nchar(4) = '',
	@alteraMOVEST int = 1
  }

except
  ShowMessage('Erro Atualização');
  Screen.Cursor := velhoCursor;

end;

Screen.Cursor := velhoCursor;

end;

end.
