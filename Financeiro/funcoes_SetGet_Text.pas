unit funcoes_SetGet_Text;

interface

uses  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,mask,DB,
//  StdCtrls, ComCtrls, ExtCtrls,Db, DBctrls, DBGrids,  funcoes_obj,
 // Buttons, Grids, funcoesfiltro, funcoes_check, NumEdit, dbfuncoes, ufuncoes, funcoes_hist,
  ActnList, funcoes_server, funcoes_conversao;//,Data.Win.ADODB,ntableado,
 // System.Actions,funcoes_apoio_dmadofinan; //funcoes,

type
  TGetSet = class
  public
    class procedure tblServicoTpMovSetText(Sender: TField; const Text: String);
    class procedure tblMovEstCodGetText(Sender: TField; var Text: String;
           DisplayText: Boolean);
    class procedure tblMovEstCentroGetText(Sender: TField; var Text: String;
           DisplayText: Boolean);
    class procedure tblVendasProdGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    class procedure tblFirmaGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    class procedure tblServicoCodSerGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    class  procedure tblModeloCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    class  procedure tblServicoTpMovGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);



  end;


implementation


class procedure TGetSet.tblServicoTpMovSetText(Sender: TField; const Text: String);
begin
  (Sender as TBCDFIELD).asInteger := TipoMovTpMov(text);

end;

class procedure TGetSet.tblServicoTpMovGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
begin
    text := Uppercase(TipoMovDesc((Sender as TBCDFIELD).asInteger));

end;

class procedure TGetSet.tblServicoCodSerGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin

     text := ServicoDesc((Sender as TStringField).value)
end;

class procedure TGetSet.tblVendasProdGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin
     text := ProdutoDesc((Sender as TStringField).value)
end;

class procedure TGetSet.tblFirmaGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

var
i : integer;
begin

     text := NomeFirma((Sender as TStringField).value)
end;



class procedure TGetSet.tblModeloCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin

     text := ModeloDesc((Sender as TStringField).value)
end;

class procedure TGetSet.tblMovEstCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin
     text := EstoqueDesc((Sender as TStringField).value)
end;

class procedure TGetSet.tblMovEstCentroGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin
    text := Ache_Desc2((Sender as TStringField).value)
end;





end.
