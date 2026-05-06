unit funcoes_blocosNovos;

interface

uses

  Windows, Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  DB, Dialogs, ADODB, ADOINT, adoparsept, DBXJSON, variants, funcoes_transf_dbf,
  funcoes_server, funcoes_conversao;

function CrieCampos_AdoBlocoMuda(): TAdoDataSet;
function LeiaTexto(tarquivo: string): TStrings;
function ComeceProcesso(tarquivo: string): Boolean;
function CamposSeparados(tsubvalor: string): TStrings;
function CrieCampos_AdoBlocoArea(): TAdoDataSet;

implementation

uses u_dmadofinan;
{
  function ComeceProcesso(tarquivo: string): Boolean;
  var
  Linhas: TStrings;
  i, j: integer;
  adoBlocos, adoAreas: TAdoDataSet;
  tgleba, tblnovo, tblovelho, tcampo: string;
  area: double;
  posi: integer;
  BlocosVelhos: TStrings;
  begin
  adoBlocos := CrieCampos_AdoBlocoMuda();
  adoAreas := CrieCampos_AdoBlocoArea();
  Linhas := LeiaTexto(tarquivo);
  for i := 0 to Linhas.Count - 1 do
  begin

  tgleba := Complete(trim(copy(Linhas[i], 1, 6)), 4);
  tcampo := trim(copy(Linhas[i], 16, 13));
  area := checkstrtofloat(trim(copy(Linhas[i], 34, 8)));
  posi := Pos('(', tcampo);
  if posi = 0 then
  begin
  tblnovo := Complete(inttostr(strtoint(trim(tcampo))), 3);
  tblovelho := '';
  BlocosVelhos := TStringList.Create;
  BlocosVelhos.Add('');
  end
  else
  begin
  tblnovo :=
  Complete(inttostr(strtoint(trim(copy(tcampo, 1, posi - 1)))), 3);
  tcampo := copy(tcampo, posi + 1);
  posi := Pos(')', tcampo);
  if posi <> 0 then
  tcampo := copy(tcampo, 1, posi - 1);
  BlocosVelhos := CamposSeparados(tcampo)
  end;
  adoAreas.Filter := '(COD = ''' + tblnovo + ''') ';
  adoAreas.Filtered := true;
  if adoAreas.RecordCount < 1 then
  begin
  adoAreas.Insert;
  adoAreas.FieldByName('COD').AsString := tblnovo;
  adoAreas.FieldByName('AREA').asFloat := area;
  GraveRegistro(adoAreas, dmadofinan.PATH_TRABALHO, 'QUA_AREA');
  adoAreas.Post;
  end;

  for j := 0 to BlocosVelhos.Count - 1 do
  begin

  try
  if trim(BlocosVelhos[j]) = '' then
  tblovelho := ''
  else
  tblovelho := Complete(inttostr(strtoint(trim(BlocosVelhos[j]))), 3);
  except
  ShowMessage('Fora Padrao' + BlocosVelhos[j]);
  end;
  if (tblovelho = '') then
  begin

  adoBlocos.Filter := '(COD = ''' + tblnovo + ''') AND ' + '(CODVELHO = null' +
  ')';
  end
  else
  adoBlocos.Filter := '(COD = ''' + tblnovo + ''') AND ' + '(CODVELHO = ''' +
  tblovelho + ''')';
  adoBlocos.Filtered := true;
  if adoBlocos.RecordCount > 0 then
  begin
  adoBlocos.Filtered := false;
  continue;
  end;
  adoBlocos.Insert;
  adoBlocos.FieldByName('COD').AsString := tblnovo;
  adoBlocos.FieldByName('CENTRO').AsString := tgleba;
  adoBlocos.FieldByName('AREA').asFloat := area;
  adoBlocos.FieldByName('CODVELHO').AsString := tblovelho;
  GraveRegistro(adoBlocos, dmadofinan.PATH_TRABALHO, 'QUA_MUDA');
  adoBlocos.Post;
  end;
  end;

  end;
}

function ComeceProcesso(tarquivo: string): Boolean;
var
  Linhas: TStrings;
  i, j: integer;
  adoBlocos, adoAreas: TAdoDataSet;
  tcentro, tblnovo, tblovelho, tcampo: string;
  area, areavelha: double;
  posi: integer;
  BlocosVelhos: TStrings;
  adoSoma: TAdoDataSet;
  totarea, sobra, maior: double;
  Bmark: TBytes;
begin
  adoBlocos := CrieCampos_AdoBlocoMuda();
  adoAreas := CrieCampos_AdoBlocoArea();
  Linhas := LeiaTexto(tarquivo);
  for i := 0 to Linhas.Count - 1 do
    begin

      tcentro := Complete(trim(copy(Linhas[i], 1, 6)), 4);  // gleba
      tblnovo := Complete(trim(copy(Linhas[i], 9, 6)), 3);  // bloco novo
      tblovelho := Complete(trim(copy(Linhas[i], 32, 8)), 3); // bloco
      area := checkstrtofloat(trim(copy(Linhas[i], 17, 9)));   //area nova
      areavelha := checkstrtofloat(trim(copy(Linhas[i], 41, 10)));  // area velha;;

      adoAreas.Filter := '(COD = ''' + tblnovo + ''') ';
      adoAreas.Filtered := true;
      if adoAreas.RecordCount < 1 then
        begin
          adoAreas.Insert;
          adoAreas.FieldByName('COD').AsString := tblnovo;
          adoAreas.FieldByName('AREA').asFloat := area;
          GraveRegistro(adoAreas, dmadofinan.PATH_TRABALHO, 'QUA_AREA');
          adoAreas.Post;
        end;

      adoBlocos.Insert;
      adoBlocos.FieldByName('COD').AsString := tblnovo;
      adoBlocos.FieldByName('CENTRO').AsString := tcentro;
      // adoBlocos.FieldByName('AREA').asFloat := area;
      adoBlocos.FieldByName('CODVELHO').AsString := tblovelho;
      adoBlocos.FieldByName('AREAVELHA').asFloat := areavelha;
      GraveRegistro(adoBlocos, dmadofinan.PATH_TRABALHO, 'QUA_MUDA');
      adoBlocos.Post;
      // end;
    end;
  /// / Calcule Percentual

  adoSoma := TAdoDataSet.Create(nil);
  adoSoma := DevolveQuery
    ('SELECT CODVELHO, SUM(AREAVELHA) as totarea FROM QUA_MUDA ' +
    ' GROUP BY CODVELHO', dmadofinan.PATH_TRABALHO, '', adoSoma);

  adoSoma.Sort := 'CODVELHO';
  adoSoma.First;
  with adoSoma do
    begin
      while not adoSoma.eof do
        begin
          totarea := FieldByName('totArea').asFloat;
          if totarea = 0 then
            begin
              adoSoma.Next;
              Continue;
            end;
          adoBlocos.Filter := 'CODVELHO = ''' + FieldByName('CODVELHO')
            .AsString + '''';
          adoBlocos.Filtered := true;
          sobra := 100;
          maior := 0;
          Bmark := nil;
          while not adoBlocos.eof do
            begin

              adoBlocos.Edit;
              adoBlocos.FieldByName('P_OLD_NEW').asFloat :=
                Round(((adoBlocos.FieldByName('AREAVELHA').asFloat /
                totarea) * 100));
              if (adoBlocos.FieldByName('P_OLD_NEW').asFloat > maior) then
                begin
                  maior := adoBlocos.FieldByName('P_OLD_NEW').asFloat;
                  Bmark := adoBlocos.GetBookmark;
                end;
              sobra := sobra - adoBlocos.FieldByName('P_OLD_NEW').asFloat;
              GraveRegistro(adoBlocos, dmadofinan.PATH_TRABALHO, 'QUA_MUDA');
              adoBlocos.Post;
              adoBlocos.Next;
            end;
          if (sobra <> 0) and (Bmark <> nil) then
            begin
              adoBlocos.GotoBookmark(Bmark);
              adoBlocos.Edit;
              adoBlocos.FieldByName('P_OLD_NEW').asFloat :=
                adoBlocos.FieldByName('P_OLD_NEW').asFloat + sobra;
              GraveRegistro(adoBlocos, dmadofinan.PATH_TRABALHO, 'QUA_MUDA');
              adoBlocos.Post;
            end;
          Next;
        end;
    end;

end;

function CrieCampos_AdoBlocoMuda(): TAdoDataSet;

begin
  result := TAdoDataSet.Create(nil);
  result.Recordset := nil;
  result.FieldDefs.Clear;
  result.Fields.Clear;

  if FileExists(dmadofinan.UD_MAPCLIENTE + '\DADOS\' + 'QUA_MUDA.DBF') then
    begin
      // result := DevolveQuery('SELECT * FROM QUA_MUDA ',
      // dmadofinan.PATH_TRABALHO, '', result);
      // exit;
      DeleteFile(dmadofinan.UD_MAPCLIENTE + '\DADOS\' + 'QUA_MUDA.DBF');

    end;

  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;
  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftString;
      size := 3;
    end;
  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'CENTRO';
      DataType := ftString;
      size := 4;
    end;

  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'CODVELHO';
      DataType := ftString;
      size := 3;
    end;

  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftString;
      size := 2;
    end;
  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'AREA';
      DataType := ftBCD;
    end;
  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'P_OLD_NEW';
      DataType := ftBCD;
    end;
  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'P_NEW_OLD';
      DataType := ftBCD;
    end;

  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'AREAVELHA';
      DataType := ftBCD;
    end;

  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'OBS';
      DataType := ftString;
      size := 40;
    end;

  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;

  result.CreateDataSet;
  CrieTabelaSQL('QUA_MUDA.DBF', dmadofinan.PATH_TRABALHO,
    dmadofinan.UD_MAPCLIENTE + '\DADOS', result);

end;

function CrieCampos_AdoBlocoArea(): TAdoDataSet;

begin
  result := TAdoDataSet.Create(nil);
  result.Recordset := nil;
  result.FieldDefs.Clear;
  result.Fields.Clear;

  if FileExists(dmadofinan.UD_MAPCLIENTE + '\DADOS\' + 'QUA_AREA.DBF') then
    begin
      DeleteFile(dmadofinan.UD_MAPCLIENTE + '\DADOS\' + 'QUA_AREA.DBF');
    end;

  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;
  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftString;
      size := 3;
    end;

  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'CODVELHO';
      DataType := ftString;
      size := 3;
    end;

  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftString;
      size := 2;
    end;
  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'AREA';
      DataType := ftBCD;
    end;
  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'P_OLD_NEW';
      DataType := ftBCD;
    end;
  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'P_NEW_OLD';
      DataType := ftBCD;
    end;

  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'AREAVELHA';
      DataType := ftBCD;
    end;

  with result.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;

  result.CreateDataSet;
  CrieTabelaSQL('QUA_AREA.DBF', dmadofinan.PATH_TRABALHO,
    dmadofinan.UD_MAPCLIENTE + '\DADOS', result);

end;

function LeiaTexto(tarquivo: string): TStrings;
var
  FileStream: TFileStream;
  Buffer: System.RawByteString;
  lidos, i: int64;
  streamleitura: TStringStream;
  geral, tcampo: string;
begin
  if tarquivo = '' then
    exit;
  // caracteres de fim de linha implicito:  #$D #$A
  FileStream := TFileStream.Create(tarquivo, fmOpenRead); // OpenTextFileDialog1
  SetLength(Buffer, FileStream.size + 1);
  try
    lidos := FileStream.Read(Pchar(Buffer)^, FileStream.size);
    streamleitura := TStringStream.Create(Buffer);
    streamleitura.Seek(0, soFromBeginning);
    result := TStringList.Create;
    geral := streamleitura.DataString;
    i := 1;
    while lidos >= i do
      begin
        tcampo := '';
        while ((copy(geral, i, 1) <> chr(13)) and (lidos >= i)) do
          begin
            tcampo := tcampo + copy(geral, i, 1);
            i := i + 1;
          end;
        i := i + 2;
        result.Add(tcampo);
      end;
  finally
  end;
  streamleitura.Free;
  FileStream.Destroy;
end;

function CamposSeparados(tsubvalor: string): TStrings;
var
  ind, i: integer;
begin
  result := TStringList.Create;
  ind := Pos('/', tsubvalor);
  while (ind <> 0) do
    begin
      result.Add(copy(tsubvalor, 1, (ind - 1)));
      delete(tsubvalor, 1, ind);
      ind := Pos('/', tsubvalor);
    end;
  if tsubvalor <> '' then
    result.Add(tsubvalor);

end;

end.
