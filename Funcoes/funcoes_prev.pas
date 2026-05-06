unit funcoes_prev;

interface

uses
  Windows, Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  ExtCtrls, DB, ADODB, Grids, Dialogs, funcoes_server,funcoes_conversao; // DBTABLES;
           //dbfuncoes,
type

  TRegistro = class(TObject)
    arq: string;
    num_mod: string;
    chave: string;
    codser: string;
    tp: string;
    unid: string;
    prod: string;
    tipo: string;
    setor: string;
    centro: string;
    quadra: string;
    num: string;
    ListBMark: TList;
  end;

  TSubRegistro = class(TObject)
    data: TDateTime;
    valor: double;
    bMark: TBookMark;
    subvalor: double;
  end;

  { TObjDoc = class(TObject)
    tDoc : string;
    tunid : string;
    ttp   : string;
    ttipo   : string;
    tprod   : string;
    tnum : string;
    end;
  }

procedure PreenchaReceita_Modelo(var cbModelo: TComboBox; PadQr: TAdoDataSet;
  sgPreco: TStringGrid);

procedure PreenchaMod_Modelo(var cbModelo: TComboBox; PadQr: TAdoDataSet;
  sgPreco: TStringGrid);
procedure Preencha_CbPraticas(var cbComboBox: TComboBox; QrModelo: TAdoDataSet;
  tmodelo, tchave: string);

procedure Preencha_CbInsPraticas(var cbComboBox: TComboBox;
  QrInsServ: TAdoDataSet; tmodelo, tchave, tpmat: string);
procedure Preencha_CbMateriais(var cbComboBox: TComboBox;
  qrCadEstoque: TAdoDataSet; tcodser, tpmat: string);

// procedure PrepareQueries(QrInsServ,QrModelo2,QrModelo,QrModeloGeral,QrCadEstoque,
// QrCatProduto:TAdoDataSet);
procedure Preencha_CbTipoMov(var Cbtipo: TComboBox; ttipo: string);

procedure Preencha_CbSetores(var CbSetores: TCustomComboBox);
procedure Preencha_CbCentro(var CbCentro: TCustomComboBox; tsetor: String);
procedure Preencha_CbQuadra(var CbQuadra: TCustomComboBox; tgleba: String);
procedure Preencha_CbNegocio(var CbNegocio: TCustomComboBox);

procedure Preencha_CbModelo(var CbModelo: TCustomComboBox);

procedure SoPreencha_CbSetores(var CbSetores: TCustomComboBox);

function Verifique_Cod(dbCombo: TCustomComboBox; ttext: string): integer;

implementation

uses u_dmadofinan; // dmtrabalho;

procedure PreenchaReceita_Modelo(var cbModelo: TComboBox; PadQr: TAdoDataSet;
  sgPreco: TStringGrid);
var
  guarde: TObjDoc;
  objReg: TRegistro;
begin
  with PadQr do // qrCatProduto
    begin
      First;
      with cbModelo do
        begin
          Items.Clear;
          while not eof do
            begin
              guarde := TObjDoc.Create;
              guarde.tDoc := fieldbyName('COD').AsString;
              guarde.tunid := fieldbyName('UNID_BENE').AsString;
              Items.AddObject(fieldbyName('DESCricao').AsString, guarde);
              next;
            end;
          if sgPreco <> nil then

            begin
              objReg := TRegistro(sgPreco.Objects[1, sgPreco.Row]);
              ItemIndex := Items.IndexOf(ProdutoDesc(objReg.chave));
              if ItemIndex = -1 then
                text := '';
            end;
        end;
    end;

end;

procedure PreenchaMod_Modelo(var cbModelo: TComboBox; PadQr: TAdoDataSet;
  sgPreco: TStringGrid);
var
  guarde: TObjDoc;
  objReg: TRegistro;
begin
  with PadQr do
    begin
      First;
      with cbModelo do
        begin
          Items.Clear;
          while not eof do
            begin
              guarde := TObjDoc.Create;
              guarde.tDoc := fieldbyName('NUM').AsString;
              guarde.ttipo := fieldbyName('TIPO').AsString;
              guarde.tprod := fieldbyName('PROD').AsString;
              Items.AddObject(fieldbyName('DESCricao').AsString, guarde);
              next;
            end;
          if sgPreco <> nil then
            begin
              objReg := TRegistro(sgPreco.Objects[1, sgPreco.Row]);
              ItemIndex := Items.IndexOf(ModeloDesc(objReg.num_mod));
              if ItemIndex = -1 then
                text := '';
            end;
        end;
    end;

end;

procedure Preencha_CbPraticas(var cbComboBox: TComboBox; QrModelo: TAdoDataSet;
  tmodelo, tchave: string);
var
  guarde: TObjDoc;
begin
  cbComboBox.Items.Clear;
  with QrModelo do
    begin
      First;
      cbComboBox.ItemIndex := -1;
      cbComboBox.text := '';
      while (not eof) do
        begin
          if (fieldbyName('Num').AsString = tmodelo) then
            begin
              guarde := TObjDoc.Create;
              guarde.tDoc := fieldbyName('COD').AsString;
              guarde.ttipo := fieldbyName('TIPO').AsString;
              guarde.tprod := fieldbyName('PROD').AsString;
              // acrescentar unidade
              with cbComboBox do
                begin
                  Items.AddObject(fieldbyName('DescServ').AsString, guarde);
                  if (tchave <> '') and (guarde.tDoc = tchave) then
                    ItemIndex := (Items.Count - 1);
                end;
            end;
          next;
        end;

    end;
end;

procedure Preencha_CbInsPraticas(var cbComboBox: TComboBox;
  QrInsServ: TAdoDataSet; tmodelo, tchave, tpmat: string);
var
  guarde: TObjDoc;
begin
  cbComboBox.Items.Clear;
  with QrInsServ do
    begin
      First;
      cbComboBox.ItemIndex := -1;
      cbComboBox.text := '';
      while (not eof) do
        begin
          if (fieldbyName('Num').AsString = tmodelo) then
            begin

              guarde := TObjDoc.Create;
              guarde.tDoc := fieldbyName('COD').AsString;
              guarde.ttp := fieldbyName('CODMAT').AsString;
              with cbComboBox do
                begin
                  Items.AddObject(fieldbyName('DescServ').AsString + ' / ' +
                    fieldbyName('DescMat').AsString, guarde);
                  if (tchave <> '') and (guarde.tDoc = tchave) then
                    begin
                      if tpmat <> '' then
                        begin
                          if tpmat = guarde.ttp then
                            ItemIndex := (Items.Count - 1);
                        end
                      else
                        ItemIndex := (Items.Count - 1);
                    end;
                end;
            end;
          next;
        end;
    end;
end;

procedure Preencha_CbMateriais(var cbComboBox: TComboBox;
  qrCadEstoque: TAdoDataSet; tcodser, tpmat: string);
var
  guarde: TObjDoc;
begin
  cbComboBox.Items.Clear;
  with qrCadEstoque do
    begin
      Close;
      // ParambyName('PTP_MAT').AsString := tpmat;
      OPen;
      cbComboBox.ItemIndex := -1;
      cbComboBox.text := '';
      while (not eof) do
        begin
          guarde := TObjDoc.Create;
          guarde.tDoc := fieldbyName('COD').AsString;
          guarde.ttp := fieldbyName('TP_MAT').AsString;
          guarde.tunid := fieldbyName('UNID').AsString;
          with cbComboBox do
            begin
              Items.AddObject(fieldbyName('Descricao').AsString, guarde);
              if (tcodser <> '') and (guarde.tDoc = tcodser) then
                ItemIndex := (Items.Count - 1);
            end;
          next;
        end;
      Close;
    end;
end;

{
}

procedure Preencha_CbSetores(var CbSetores: TCustomComboBox);
var
  guarde: TObjDoc;
begin
  with CbSetores do
    begin
      Items.Clear;
      dmadofinan.AtualQuery('SETORES');
      dmadofinan.qrSetores.Filtered := false;
      with dmadofinan.qrSetores do
        begin
          First;
          while not eof do
            begin
              guarde := TObjDoc.Create;
              guarde.tDoc := fieldbyName('COD').AsString;
              Items.AddObject(fieldbyName('COD').AsString + ' ' +
                fieldbyName('DESCRI').AsString, guarde);
              next;
            end;
        end;
    end;
end;

procedure Preencha_CbModelo(var CbModelo: TCustomComboBox);
var
  guarde: TObjDoc;
begin
  with Cbmodelo do
    begin
      Items.Clear;
      dmadofinan.AtualQuery('MODELO');
      with dmadofinan.qrModelo do
        begin
          First;
          while not eof do
            begin
              guarde := TObjDoc.Create;
              guarde.tDoc := fieldbyName('NUM').AsString;
              Items.AddObject(fieldbyName('NUM').AsString + ' ' +
                fieldbyName('DESCRICAO').AsString, guarde);
              next;
            end;
        end;
    end;
end;





procedure Preencha_CbTipoMov(var Cbtipo: TComboBox; ttipo: string);
var
  guarde: TObjDoc;

begin
  with Cbtipo do
    begin
      Items.Clear;
      dmadofinan.AtualQuery('TIPOMOV');
      with dmadofinan.QrTipoMov do
        begin
          First;
          while not eof do
            begin
              // if (fieldbyName('DESCRICAO').isnull) then
              // begin
              // next;
              // continue;
              // end;
              guarde := TObjDoc.Create;
              guarde.tDoc := trim(inttostr(fieldbyName('TPMOV').AsInteger));
              Items.AddObject(fieldbyName('DESCRICAO').AsString, guarde);
              if (ttipo <> '') and (guarde.tDoc = trim(ttipo)) then
                ItemIndex := (Items.Count - 1);
              next;
            end;
        end;
    end;
end;

procedure Preencha_CbNegocio(var CbNegocio: TCustomComboBox);
var
  guarde: TObjDoc;

begin
  with CbNegocio do
    begin
      Items.Clear;
      dmadofinan.AtualQuery('NEGOCIO');
      with dmadofinan.qrNegocio do
        begin
          First;
          while not eof do
            begin
              if (fieldbyName('DESCRICAO').isnull) then
                begin
                  next;
                  continue;
                end;
              guarde := TObjDoc.Create;
              guarde.tDoc :=
                Complete(trim(inttostr(fieldbyName('COD').AsInteger)), 2);
              Items.AddObject(guarde.tDoc + ' ' + fieldbyName('DESCRICAO')
                .AsString, guarde);
              next;
            end;
        end;
    end;
end;

procedure SoPreencha_CbSetores(var CbSetores: TCustomComboBox);

begin
  with CbSetores do
    begin
      Items.Clear;
      dmadofinan.AtualQuery('SETORES');
      with dmadofinan.qrSetores do
        begin
          First;
          while not eof do
            begin
              { if not (fieldbyName('FIM').isnull) then
                begin
                next;
                continue;
                end;
                if (fieldbyNamSC').isnull) then
                begin
                next;
                continue;
                end; }
              Items.Add(fieldbyName('COD').AsString);
              next;
            end;
        end;
    end;
end;

procedure Preencha_CbCentro(var CbCentro: TCustomComboBox; tsetor: String);
var
  guarde: TObjDoc;
  // adoglebas : TAdoDataSet;
begin
  dmadofinan.AtualQuery('GLEBAS');
  with CbCentro do
    begin
      Items.Clear;
      if tsetor <> '' then
        begin
          dmadofinan.qrGlebas.Filter := 'SETOR = ''' + tsetor + '''';
          dmadofinan.qrGlebas.Filtered := true;
          // adoglebas := TAdoDataSet.Create(nil);
          // adoglebas.Recordset  := RetornaFiltroAdo('SETOR = '''+tsetor+'''',dmadofinan.qrGlebas);
          with dmadofinan.qrGlebas do
            begin
              while not eof do
                begin
                  if (fieldbyName('FIM').asDateTime > strtodate('01/01/1990'))
                  then
                    begin
                      next;
                      continue;
                    end;

                  guarde := TObjDoc.Create;
                  guarde.tDoc := fieldbyName('COD').AsString;
                  Items.AddObject(fieldbyName('COD').AsString + ' ' +
                    fieldbyName('DESCRI').AsString, guarde);
                  next;
                end;
            end;
          dmadofinan.qrGlebas.Filtered := false;
        end
      else
        with dmadofinan.qrGlebas do
          begin
            First;
            while (not eof) do
              begin
                if (fieldbyName('FIM').asDateTime > strtodate('01/01/1990'))
                then
                  begin
                    next;
                    continue;
                  end;
                guarde := TObjDoc.Create;
                guarde.tDoc := fieldbyName('COD').AsString;
                Items.AddObject(fieldbyName('COD').AsString + ' ' +
                  fieldbyName('DESCRI').AsString, guarde);
                next;
              end;
          end
    end;
end;

procedure Preencha_CbQuadra(var CbQuadra: TCustomComboBox; tgleba: String);
var
  guarde: TObjDoc;
  // adoquadras : TAdoDataSet;
begin
  dmadofinan.AtualQuery('QUADRAS');
  with CbQuadra do
    begin
      Items.Clear;
      dmadofinan.qrQuadras.Filter := 'GLEBA = ''' + tgleba + '''';
      dmadofinan.qrQuadras.Filtered := true;

      with dmadofinan.qrQuadras do
        begin
          First;
          while (not eof) do
            begin
              if (fieldbyName('FIM').asDateTime > strtodate('01/01/1990')) then
                begin

                  next;
                  continue;
                end;
              guarde := TObjDoc.Create;
              guarde.tDoc := fieldbyName('QUA').AsString;
              Items.AddObject(fieldbyName('QUA').AsString, guarde);
              next;
            end;
          Filtered := false;
        end;

    end;

end;

function Verifique_Cod(dbCombo: TCustomComboBox; ttext: string): integer;
var
  i: integer;
begin
  result := -1;
  for i := 0 to dbCombo.Items.Count - 1 do
    if (dbCombo.Items.Objects[i] <> nil) and
      (TObjDoc(dbCombo.Items.Objects[i]).tDoc = ttext) then
      begin
        result := i;
        dbCombo.ItemIndex := i;
        break;
      end;

end;



end.
