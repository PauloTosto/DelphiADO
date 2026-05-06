unit funcoes_get_set;

interface
uses Db,funcoes_server,SysUtils;

      procedure tblServicoCodSerGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

      procedure tblModeloCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
      procedure tblServicoTpMovGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
      procedure tblVendasProdGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
      procedure tblFirmaGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
      procedure tblMovEstCodGetText(Sender: TField; var Text: String;
         DisplayText: Boolean);
      procedure tblMovEstCentroGetText(Sender: TField; var Text: String;
          DisplayText: Boolean);

implementation

procedure tblServicoCodSerGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin

     text := ServicoDesc((Sender as TStringField).value)
end;

procedure tblVendasProdGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin
     text := ProdutoDesc((Sender as TStringField).value)
end;

procedure tblFirmaGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

var
i : integer;
begin

     text := NomeFirma((Sender as TStringField).value)
end;



procedure tblModeloCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin

     text := ModeloDesc((Sender as TStringField).value)
end;

procedure tblMovEstCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin
     text := EstoqueDesc((Sender as TStringField).value)
end;

procedure tblMovEstCentroGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin
    text := Ache_Desc2((Sender as TStringField).value)
end;

procedure tblServicoTpMovGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
begin
    text := Uppercase(TipoMovDesc((Sender as TBCDFIELD).asInteger));

end;




end.
