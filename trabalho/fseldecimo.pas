unit fseldecimo;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, Mask, ExtCtrls,ufuncoes, Vcl.ComCtrls,funcoes_uti,AdoDb,
  funcoes_server,Funcoes_trab_cliente;

type
  TfrmSelDecimo = class(TForm)
    Panel2: TPanel;
    Label1: TLabel;
    Panel1: TPanel;
    btnOk: TButton;
    btnCancele: TButton;
    RadioGroup1: TRadioGroup;
    rbParcela1: TRadioButton;
    rbSaldo: TRadioButton;
    RadioGroup2: TRadioGroup;
    rbAlfabetico: TRadioButton;
    rbCodigo: TRadioButton;
    dtData1: TDateTimePicker;
    Label2: TLabel;
    dtInicio: TDateTimePicker;
    dtFim: TDateTimePicker;
    procedure btnOkClick(Sender: TObject);
    procedure btnCanceleClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
  private
      oAtualFolha: TAtualizaFolha_Cliente;
     dataanterior : TdateTime;
    { Private declarations }
  public
    { Public declarations }
    DataMes : TDateTime;
    TipoCalc : Boolean;
    adocltponto : TadoDataSet;
  end;

var
  frmSelDecimo: TfrmSelDecimo;

implementation

uses fcltdecimo,u_dmadofinan;

{$R *.DFM}

procedure TfrmSelDecimo.btnOkClick(Sender: TObject);
var
oListPonto : Tlist;
Ano, Mes, DIA:word;
str: string;
velhoCursor : TCursor;
begin

    velhoCursor := Screen.Cursor;
    Screen.Cursor := crHourGlass;

   DecodeDate(dtData1.Date,ano,mes,dia);

  if  (FormatDateTime('yyyymm',dataanterior) <> FormatDateTime('yyyymm',dtData1.Date)) then
  begin
      if  (FormatDateTime('yyyy',dataanterior) <> FormatDateTime('yyyy',dtData1.Date)) then
      begin
        {if (oAtualFolha.ocltpontothread <> nil) then
        begin
              oAtualFolha.ocltpontothread.Terminate();
                 //Verifica se a thread anterior terminou...
              if not (oAtualFolha.ocltpontothread.Finished) then
                  oAtualFolha.ocltpontothread.WaitFor;
              oAtualFolha.ocltpontothread.Free;
              oAtualFolha.ocltpontothread := nil;
        end;
         }
       // oAtualFolha.ocltpontothread :=
        oAtualFolha.AtiveCltPonto
          (EncodeDate(Ano, 01, 01), EncodeDate(Ano,12 , 31) );
      end;
      oAtualFolha.salmin := oAtualFolha.Valor_SalMin(dtData1.Date);
      oAtualFolha.Fgts := oAtualFolha.Valor_TaxaFgts(dtData1.Date);
      oAtualFolha.Enche_TabCodigo;
    Screen.Cursor := velhoCursor;
  end;



_OpenWindow( TFrmDecimo,FrmDecimo);
FrmDecimo.oAtualFolha :=oAtualFolha;
FrmDecimo.Show;
end;

procedure TfrmSelDecimo.btnCanceleClick(Sender: TObject);
begin
 frmseldecimo.Close;
end;

procedure TfrmSelDecimo.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
Action := CAFREE;
end;

procedure TfrmSelDecimo.FormCreate(Sender: TObject);
begin
dtData1.Date := Date();
dtInicio.Date := PrimeiroDiaMes(Date());
dtFim.Date := UltimoDiaMes(Date());
oAtualFolha := TAtualizaFolha_Cliente.Create(self);
dataanterior := 0;
oAtualFolha.diretoriobase := dmadofinan.PATH_BASICO;
oAtualFolha.Gera_Arquivo();
end;

procedure TfrmSelDecimo.FormDestroy(Sender: TObject);
begin
//Manda Terminar....
//Self.oAtualFolha.ocltpontothread.Terminate();
//Verifica se a thread terminou...
//if not (oAtualFolha.ocltpontothread.Finished) then
  // oAtualFolha.ocltpontothread.WaitFor;
//  Self.oAtualFolha.ocltpontothread.Free;
//  Self.oAtualFolha.ocltpontothread := nil;
  oAtualFolha.Destroy;

end;

end.
