unit Eventos_SetGet_Text;

interface

uses Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  mask, DB, MaskUtils,
  funcoes_server, funcoes_conversao;

type

  TGetSet = class
  public

    class procedure GetDataVazia(Sender: TField; var Text: String;
      DisplayText: Boolean);
    // Solicitado por CTACENTR  valor de ICODSER
    // SET tabela:TIPOMOV   DESCRICAO -> TPMOV(integer)
    // GET tabela:TIPOMOV   TPMOV(integer) DESCRICAO
    class procedure TpMovSetText(Sender: TField; const Text: String);
    class procedure TpMovGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    class procedure Balancete4GrauNumcontaGetText(Sender: TField;
      var Text: String; DisplayText: Boolean);

    class procedure Balancete4GrauNumcontasemDescricaoGetText(Sender: TField;
      var Text: String; DisplayText: Boolean);

    class procedure Balancete5GrauNumcontaGetText(Sender: TField;
      var Text: String; DisplayText: Boolean);

    class procedure TpProdSetText(Sender: TField; const Text: String);
    class procedure TpProdGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    class procedure MudeData_30121899(Sender: TField; var Text: String;
      DisplayText: Boolean);

    // Solicitado por: Movest
    // GET tabela:CADEST  COD -> DESC  (descricao do Estoque Produto Almoxarifado)
    class procedure EstoqueDescGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    // GEt tabela:PLACON   NUMCONTA -> DESC2
    class procedure PlaconDesc2GetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    class procedure PlaconDescricaoGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    // solicitado por CTACENTR (NUM_MOD)
    // GET tabela:MODELO     NUM->DESC (descrição do modelo)
    class procedure ModeloDescGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    // solicitado por CTACENTR (CODSER)
    // GET tabela:SERVIC     COD>DESC (descrição do servico)
    class procedure ServicoDescGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    // solicitado por VEndas (PROD)
    // GET tabela:CATPROD    COD->DESC
    class procedure ProdutoDescGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    // solicitado por VEndas (FIRMA)
    // GET tabela:FIRMA   CONTABIL->DESC
    class procedure FirmaDescGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    class procedure DepositoDescGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    class procedure CertificadoGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    class procedure CertificadoSetText(Sender: TField; const Text: String);

    class procedure VendaComplementoGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    class procedure VendaComplementoSetText(Sender: TField; const Text: String);

    class procedure COD_SERVICOGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    class procedure NUM_MODGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    class procedure CODCAD_NOMECADGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);



  end;

implementation

class procedure TGetSet.GetDataVazia(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  if (Sender as TDateField).Value = strtodate('30/12/1899') then
    Text := ''
  else
  begin
    // if (uppercase(copy((Sender as TDateField).EditMask,1,1)) = 'H') then
    // Text := FormatDateTime('HH:mm', Sender.Value)
    // else
    Text := FormatDateTime('dd/mm/yyyy', Sender.Value);

  end;
end;

class procedure TGetSet.TpMovSetText(Sender: TField; const Text: String);
begin
  (Sender as TBCDFIELD).asInteger := TipoMovTpMov(Text);
end;

class procedure TGetSet.TpMovGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  Text := Uppercase(TipoMovDesc((Sender as TBCDFIELD).asInteger));
end;

class procedure TGetSet.TpProdGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  (Sender as TField).Alignment := taLeftJustify;
  if ((Sender as TField).isNull) then
    Text := ''
  else
    Text := trim(Uppercase(TipoProdDesc((Sender as TField).asInteger)));
end;

class procedure TGetSet.TpProdSetText(Sender: TField; const Text: String);
begin
  (Sender as TField).asInteger := TipoProdTipo(Text);
end;

{ class procedure TGetSet.TpMovSetText(Sender: TField; const Text: String);
  begin
  try
  (Sender as TBCDFIELD).asInteger := TipoMovTpMov(text);
  except
  try
  (Sender as TFIELD).asInteger := TipoMovTpMov(text);
  finally
  end;
  end;
  end;

  class procedure TGetSet.TpMovGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
  begin
  try
  text := Uppercase(TipoMovDesc((Sender as TBCDFIELD).asInteger));
  except
  try
  text := Uppercase(TipoMovDesc((Sender as TINTEGERFIELD).asInteger));
  finally

  end;
  end;
  end;
}

class procedure TGetSet.ServicoDescGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
var
  i: integer;
begin

  Text := ServicoDesc((Sender as TStringField).Value)
end;

class procedure TGetSet.ProdutoDescGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
var
  i: integer;
begin
  Text := ProdutoDesc((Sender as TStringField).Value)
end;

class procedure TGetSet.FirmaDescGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);

var
  i: integer;
begin

  Text := NomeFirma((Sender as TStringField).Value)
end;

class procedure TGetSet.ModeloDescGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
var
  i: integer;
begin
  Text := ModeloDesc((Sender as TStringField).Value)
end;

class procedure TGetSet.MudeData_30121899(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  begin
    if (Sender as TDateField).Value = strtodate('30/12/1899') then
      Text := ''
    else
    begin
      // if (uppercase(copy((Sender as TDateField).EditMask,1,1)) = 'H') then
      // Text := FormatDateTime('HH:mm', Sender.Value)
      // else
      Text := FormatDateTime('dd/mm/yyyy', Sender.Value);

    end;

  end;

end;

class procedure TGetSet.NUM_MODGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  if ((Sender as TField).isNull) or ((Sender as TField).AsString = '') then
    Text := ''
  else
    Text := trim(ModeloDesc((Sender as TField).Value));

end;

class procedure TGetSet.Balancete4GrauNumcontasemDescricaoGetText
  (Sender: TField; var Text: String; DisplayText: Boolean);
var
  DataSet: TDataSet;
  lit: string;
begin
  lit := '';
  DataSet := (Sender as TField).DataSet;

  //
  if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 6, 3) <> '000') then
    lit := FormatMaskText('9.9.9.99.999;0',
      DataSet.FieldByName('NUMCONTA').AsString)
  else if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 4, 2) <> '00') then
    lit := FormatMaskText('9.9.9.99;0',
      Copy(DataSet.FieldByName('NUMCONTA').AsString, 1, 5))
  else if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 3, 1) <> '0') then
    lit := FormatMaskText('9.9.9;0',
      Copy(DataSet.FieldByName('NUMCONTA').AsString, 1, 3))
  else if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 2, 1) <> '0') then
    lit := FormatMaskText('9.9;0',
      Copy(DataSet.FieldByName('NUMCONTA').AsString, 1, 2))
  else if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 1, 1) <> '0') then
    lit := FormatMaskText('9', Copy(DataSet.FieldByName('NUMCONTA')
      .AsString, 1, 1));

  Text := lit;

end;

class procedure TGetSet.Balancete5GrauNumcontaGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
var
  lit: string;
  n, n1: integer;
  Descricao, resul: string;
  DataSet: TDataSet;
begin
  lit := '';
  DataSet := (Sender as TField).DataSet;

  Descricao := DataSet.FieldByName('DESCRICAO').AsString;

  n := 50;
  n1 := 13;
  // end;

  resul := StringofChar(' ', n); // space(n);
  if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 6, 3) <> '000') then
    lit := FormatMaskText('9.9.9.99.999;0', DataSet.FieldByName('NUMCONTA')
      .AsString) + ' ' + Copy(Descricao, 1, n - n1)
  else if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 4, 2) <> '00') then
    lit := FormatMaskText('9.9.9.99;0',
      Copy(DataSet.FieldByName('NUMCONTA').AsString, 1, 5)) + ' ' +
      Copy(Descricao, 1, n - n1)
  else if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 3, 1) <> '0') then
    lit := FormatMaskText('9.9.9;0',
      Copy(DataSet.FieldByName('NUMCONTA').AsString, 1, 3)) + ' ' +
      Copy(Descricao, 1, n - n1)
  else if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 2, 1) <> '0') then
    lit := FormatMaskText('9.9;0',
      Copy(DataSet.FieldByName('NUMCONTA').AsString, 1, 2)) + ' ' +
      Copy(Descricao, 1, n - n1)
  else if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 1, 1) <> '0') then
    lit := FormatMaskText('9', Copy(DataSet.FieldByName('NUMCONTA').AsString, 1,
      1)) + ' ' + Copy(Descricao, 1, n - n1);
  resul := lit;
  Text := resul;

end;

class procedure TGetSet.Balancete4GrauNumcontaGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
var
  lit: string;
  n, n1: integer;
  Descricao, resul: string;
  DataSet: TDataSet;
begin
  lit := '';
  DataSet := (Sender as TField).DataSet;

  Descricao := DataSet.FieldByName('DESCRICAO').AsString;

  n := 40;
  n1 := 4;

  resul := StringofChar(' ', n); // space(n);
  if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 6, 3) <> '000') then
    lit := FormatMaskText('9.9.9.99.999;0', DataSet.FieldByName('NUMCONTA')
      .AsString) + ' ' + Copy(Descricao, 1, n - n1)
  else if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 4, 2) <> '00') then
    lit := FormatMaskText('9.9.9.99;0',
      Copy(DataSet.FieldByName('NUMCONTA').AsString, 1, 5)) + ' ' +
      Copy(Descricao, 1, n - n1)
  else if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 3, 1) <> '0') then
    lit := FormatMaskText('9.9.9;0',
      Copy(DataSet.FieldByName('NUMCONTA').AsString, 1, 3)) + ' ' +
      Copy(Descricao, 1, n - n1)
  else if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 2, 1) <> '0') then
    lit := FormatMaskText('9.9;0',
      Copy(DataSet.FieldByName('NUMCONTA').AsString, 1, 2)) + ' ' +
      Copy(Descricao, 1, n - n1)
  else if (Copy(DataSet.FieldByName('NUMCONTA').AsString, 1, 1) <> '0') then
    lit := FormatMaskText('9', Copy(DataSet.FieldByName('NUMCONTA').AsString, 1,
      1)) + ' ' + Copy(Descricao, 1, n - n1);
  resul := lit;

  Text := resul;

end;

class procedure TGetSet.CertificadoGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  (Sender as TField).Alignment := taLeftJustify;
  if ((Sender as TField).isNull) then
    Text := ''
  else
    Text := trim(Uppercase(CertificadoDesc((Sender as TField).asInteger)));
end;

class procedure TGetSet.CertificadoSetText(Sender: TField; const Text: String);
begin
  (Sender as TINTEGERFIELD).asInteger := DESC_NCERTIF(Text);
end;

class procedure TGetSet.CODCAD_NOMECADGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  if ((Sender as TField).isNull) or ((Sender as TField).AsString = '') then
    Text := ''
  else
    Text := CLTCAD_NOME((Sender as TField).Value);

end;

class procedure TGetSet.COD_SERVICOGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  if ((Sender as TField).isNull) or ((Sender as TField).AsString = '') then
    Text := ''
  else
    Text := ServicoDesc((Sender as TField).Value);

end;

class procedure TGetSet.VendaComplementoGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
begin
  (Sender as TField).Alignment := taLeftJustify;
  if ((Sender as TField).isNull) then
    Text := ''
  else
    Text := trim(Uppercase(ComplementoDesc((Sender as TField).asInteger)));
end;

class procedure TGetSet.VendaComplementoSetText(Sender: TField;
  const Text: String);
begin
  (Sender as TINTEGERFIELD).asInteger := ComplementoDESC_N(Text);
end;

class procedure TGetSet.DepositoDescGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  Text := (Sender as TStringField).Value + ' ' +
    DepositoDesc((Sender as TStringField).Value);
end;

class procedure TGetSet.EstoqueDescGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
var
  i: integer;
begin
  Text := EstoqueDesc((Sender as TStringField).Value);
end;

class procedure TGetSet.PlaconDesc2GetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
var
  i: integer;
begin
  Text := Ache_Desc2((Sender as TStringField).Value);
end;

class procedure TGetSet.PlaconDescricaoGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
var
  i: integer;
begin
  Text := Ache_Descricao((Sender as TStringField).Value);
end;

end.
