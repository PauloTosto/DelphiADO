unit fRazao;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Data.DB, Vcl.Grids, Vcl.DBGrids,
  Vcl.ExtCtrls, nTableAdo, MaskUtils,
  AdoDb,
     funcoes_server, Vcl.ComCtrls, Vcl.StdCtrls;

type
  TfrmRazao = class(TForm)
    Panel1: TPanel;
    pnTop: TPanel;
    DBRazao: TDBGrid;
    dsRazao: TDataSource;
    pnTitulo: TPanel;
    lbTituloConta: TLabel;
    sbTotal: TStatusBar;
    lbSdoInicial: TLabel;
    lbEmpresa: TLabel;
  private
    { Private declarations }


  public
    { Public declarations }
    oFiltro : TAdoFiltroEspecial;
    adoRazao: TAdoDataSet;

  end;

var
  frmRazao: TfrmRazao;

implementation





{$R *.dfm}

end.
STATIC FUNCTION Cria_Brow(oFil,fin,tdata1,tdata2,sdo_ant)

LOCAL  oBro, oTek, i , acum_hor := {0}


oBro := BroNew( , {05,,20,}, "B/W,W+/B" )
/*
 nome
 cab
 pict
 colPos      vetor c/ posicoes das colunas que serao totalizadas
*/
IF fin
  .oBro:Bro_Nome := {{||Compensado()},{||DataLanc()},;
                     {||Ret_Doc()}, {||Ret_Acum_Doc()}, {||acum_hor[1]} }
  .oBro:Bro_Pict := {"XXX","","@! ","@Z 99999,999,999.99","@Z 99999,999,999.99"}
  .oBro:Bro_Cab  := {"   ","Lanc ","Doc","Lancamento Banco",;
                "Saldo      "}
  .oBro:Bro_colPos := {.F., .F.,.F.,.T.,.T. }
ELSE
  .oBro:Bro_Nome := {"DATA","DOC",{||Ret_Valor(.T.)},{||Ret_VALOR(.F.)},;
      {||acum_hor[1]},"HIST",{||Ret_Contra_Partida()} }
  .oBro:Bro_Pict := { "" ,"@! ","@Z 99999,999,999.99",;
      "@Z 99999,999,999.99", "9999,999,999.99","@! ","@!" }
  .oBro:Bro_Cab  := {"Data   "," DOC  ","D e b i t o  " ,"C r e d i t o ",;
             "Saldo      ","Historico","     Contra_Partida         "}
  .oBro:Bro_colPos := { .F.,.F.,.T.,.T.,.F.,.F.,.F. }
ENDIF

.oBro:disp     := .T.  //necessario dar display de totais
.oBro:Cria_Obj()
.oBro:Alinha_Brow()
.oBro:Bro_Obj:Freeze := 1
***
***
***
         // matriz: ( vetor com blocos inicializacao) # (vetor com blcos operacao)
.oBro:Hor := { { {||acum_hor[1] := sdo_Ant} } ,;
             { {|sinal|Soma_Valor(sinal,fin) } } ,;
      { {|valor|IIF(VALTYPE(valor)=="U",acum_hor[1],acum_Hor[1] := valor) } }   }


// Teclas Especiais e Comuns
otek := TekNew( ,,,,,)
.otek:tek_divs :=  {  { K_CTRL_O     } ,; //vetor c/ teclas
                      { {|| Compensa(tdata1,tdata2)}      }     } // vetor com blocos correspondentes aas teclas


.obro:bro_tek := otek

.oFil:AddBro(oBro)

RETURN(NIL)


