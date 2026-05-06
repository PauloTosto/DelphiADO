unit funcoes_Exporta_apoio;

interface

uses Windows, Messages, SysUtils, Variants, Classes, Forms,
  Dialogs, StdCtrls, ExtCtrls, DB, Buttons, FileCtrl, CheckLst, Adodb,
  System.JSON,
  funcoes_server, adoparsept, DBXJSON, funcoes_uti, funcoes_transf_dbf,
  Vcl.ComCtrls, CriaTabelas_Movimento;
// criação de uma nova tabela a partir de uma existente no diretorio principal...
function CrieAdoTabela(nometabela, diretorio: string): Boolean;

// criação de uma nova tabela de saldo ou outra necessidade a partir de uma pesquisa sql
function CrieAdoTabela_Saldo(nometabela, diretorio: string;
  Origem: TadoDataSet): Boolean;

function GraveTabela(Origem: TadoDataSet;
  nometabela, diretorio: string): Boolean;
function GraveTabela_saldo(Origem: TadoDataSet;
  nometabela, diretorio: string): Boolean;

function CrieTabelaFoxPlus_SQL(adodataset: TadoDataSet;
  nometabela: string): string;
function Grave_RecompoeId(nometabeladestino, diretoriodestino: string): Boolean;

function Grave_AtualizandoFast(adodataset: TadoDataSet;
  condicaopesquisa, nometabeladestino, diretoriodestino, nometabelaorigem,
  diretorioorigem: string; crietabelanova: Boolean = false;
  crietabelaInexistente: Boolean = false): Boolean;

function SQLGrave_AtualizandoFast(adodataset: TadoDataSet;
  condicaopesquisa, nometabeladestino, diretoriodestino, nometabelaorigem,
  diretorioorigem: string; crietabelanova: Boolean = false;
  crietabelaInexistente: Boolean = false): Boolean;

function Grave_AtualizandoFast_SemPrepararDiretorioOrigem
  (adodataset: TadoDataSet; condicaopesquisa, nometabeladestino,
  diretoriodestino, nometabelaorigem, diretorioorigem: string;
  crietabelanova: Boolean = false;
  crietabelaInexistente: Boolean = false): Boolean;

function Grave_AtualizandoFast_Join(adodataset: TadoDataSet;
  condicaopesquisa, nometabeladestino, diretoriodestino, nometabelaorigem,
  nometabelajoin, condicaojoin, diretorioorigem: string;
  crietabelanova: Boolean = false): Boolean;

function PrepareDiretorioOrigem(diretorioorigem: string): String;

implementation

uses u_dmadofinan;
/// Grave Rápido  (

function Grave_RecompoeId(nometabeladestino, diretoriodestino: string): Boolean;
var
  strupdate: string;
begin
  strupdate := 'UPDATE  ' + nometabeladestino + ' SET   id = recno() ';
  try
    LocalAdoEdite(diretoriodestino, strupdate);
  except
    ShowMessage('Erro na Inserção da Tabela' + nometabeladestino);
    raise;
  end;

end;

function PrepareDiretorioOrigem(diretorioorigem: string): String;
var
  i: integer;
begin
  i := Pos('DADOS', diretorioorigem);
  if (i = 0) then
  begin
    if Copy(diretorioorigem, length(diretorioorigem), 1) <> '\' then
      diretorioorigem := diretorioorigem + '\';

    diretorioorigem := diretorioorigem + 'DADOS';

  end;
  if Copy(diretorioorigem, length(diretorioorigem), 1) <> '\' then
    diretorioorigem := diretorioorigem + '\';
  result := diretorioorigem;
end;

function Grave_AtualizandoFast(adodataset: TadoDataSet;
  condicaopesquisa, nometabeladestino, diretoriodestino, nometabelaorigem,
  diretorioorigem: string; crietabelanova: Boolean = false;
  crietabelaInexistente: Boolean = false): Boolean;
var
  campos, virgula: string;
  i: integer;
  nome: string;
  strinsereinto: string;
  strdelete: string;
  separador: string;
  caminho_nome_fileexist: string;
begin
  diretorioorigem := PrepareDiretorioOrigem(diretorioorigem);
  separador := '\';
  if Copy(diretoriodestino, length(diretoriodestino), 1) = '\' then
    separador := '';
  caminho_nome_fileexist := diretoriodestino + separador + nometabeladestino;

  if Copy(uppercase(caminho_nome_fileexist), length(caminho_nome_fileexist) - 3)
    <> '.DBF' then
    caminho_nome_fileexist := caminho_nome_fileexist + '.DBF';

  try
    if (crietabelanova = true) then
    begin
      if FileExists(caminho_nome_fileexist) then
      begin
        strdelete := 'DELETE FROM ' + nometabeladestino;
        if (condicaopesquisa <> '') then
        begin
          strdelete := strdelete + ' WHERE ' + condicaopesquisa;
          try
            LocalAdoEditeExclusive(diretoriodestino, strdelete);
          except
            ShowMessage('Erro na Deleção da Tabela' + nometabeladestino);
          end;
          // sem separador "\"
          try
            LocalAdoEditeExclusive(diretoriodestino,
              'PACK ' + nometabeladestino); // sem separador "\"
          except
          end;
        end
        else
        begin
          if not crietabelaInexistente then
            CrieAdoTabela(nometabeladestino,diretoriodestino)
          else
            CrieAdoTabela_Saldo(nometabeladestino, diretoriodestino,
              adodataset);
        end;
      end
      else if not crietabelaInexistente then
        CrieAdoTabela(nometabeladestino, diretoriodestino)
      else
        CrieAdoTabela_Saldo(nometabeladestino, diretoriodestino, adodataset);

    end
    else
    begin
      if not FileExists(caminho_nome_fileexist) then
      begin
        if not crietabelaInexistente then
          CrieAdoTabela(nometabeladestino, diretoriodestino)
        else
          CrieAdoTabela_Saldo(nometabeladestino, diretoriodestino, adodataset);

      end
      else
      begin
        strdelete := 'DELETE FROM ' + nometabeladestino;
        if (condicaopesquisa <> '') then
          strdelete := strdelete + ' WHERE ' + condicaopesquisa;
        try
          LocalAdoEditeExclusive(diretoriodestino, strdelete);
          // sem separador "\"
          try
            LocalAdoEditeExclusive(diretoriodestino,
              'PACK ' + nometabeladestino);
          except
          end;
          // sem separador "\"
        except
          ShowMessage('Erro na Deleção da Tabela' + nometabeladestino);
          raise;
        end;
      end;

    end;

  except
    exit;
  end;

  if not crietabelaInexistente then
  begin
    campos := '';
    virgula := ', ';
    for i := 0 to adodataset.FieldDefs.Count - 1 do
    begin
      nome := adodataset.FieldDefs[i].Name;
      if (nome <> '') then
      begin
        campos := campos + nome + virgula;
      end;
      if (i = (adodataset.FieldDefs.Count - 2)) then
        virgula := ' ';
    end;

    strinsereinto := 'INSERT INTO ' + nometabeladestino + ' ( ' + campos + ' ) '
      + 'SELECT ' + campos + ' FROM ' + '"' + diretorioorigem +
      nometabelaorigem + '" ';
    if (condicaopesquisa <> '') then
      strinsereinto := strinsereinto + ' WHERE ' + condicaopesquisa;
    try
      LocalAdoEdite(diretoriodestino, strinsereinto);
    except
      ShowMessage('Erro na Inserção da Tabela' + nometabeladestino);
      raise;
    end;
  end
  else
  begin
    //
    GraveTabela_saldo(adodataset, nometabeladestino, diretoriodestino);

  end;

end;


function SQLGrave_AtualizandoFast(adodataset:TAdoDataSet;
  condicaopesquisa, nometabeladestino, diretoriodestino, nometabelaorigem,
  diretorioorigem: string; crietabelanova: Boolean = false;
  crietabelaInexistente: Boolean = false): Boolean;
var
  campos, virgula: string;
  i: integer;
  nome: string;
  strinsereinto: string;
  strdelete: string;
  separador: string;
   str: string;
  caminho_nome_fileexist: string;
  oArray:TJSONArray;
  adoOrigem: TadoDataSet;
  oExclua:TStrings;
begin
  diretorioorigem := PrepareDiretorioOrigem(diretorioorigem);
  separador := '\';
  if Copy(diretoriodestino, length(diretoriodestino), 1) = '\' then
    separador := '';
  caminho_nome_fileexist := diretoriodestino + separador + nometabeladestino;

  if Copy(uppercase(caminho_nome_fileexist), length(caminho_nome_fileexist) - 3)
    <> '.DBF' then
    caminho_nome_fileexist := caminho_nome_fileexist + '.DBF';

  try
    if (crietabelanova = true) then
    begin
      if FileExists(caminho_nome_fileexist) then
      begin
        strdelete := 'DELETE FROM ' + nometabeladestino;
        if (condicaopesquisa <> '') then
        begin
          strdelete := strdelete + ' WHERE ' + condicaopesquisa;
          try
            LocalAdoEditeExclusive(diretoriodestino, strdelete);
          except
            ShowMessage('Erro na Deleção da Tabela' + nometabeladestino);
          end;
          // sem separador "\"
          try
            LocalAdoEditeExclusive(diretoriodestino,
              'PACK ' + nometabeladestino); // sem separador "\"
          except
          end;
        end
        else
        begin
          if not crietabelaInexistente then
             CrieATabelapeloNome(nometabeladestino,nometabelaorigem, diretoriodestino)
          else
            CrieAdoTabela_Saldo(nometabeladestino, diretoriodestino,
              adodataset);
        end;
      end
      else if not crietabelaInexistente then
         CrieATabelapeloNome(nometabeladestino,nometabelaorigem, diretoriodestino)

      else
        CrieAdoTabela_Saldo(nometabeladestino, diretoriodestino, adodataset);

    end
    else
    begin
      if not FileExists(caminho_nome_fileexist) then
      begin
        if not crietabelaInexistente then
          CrieATabelapeloNome(nometabeladestino,nometabelaorigem, diretoriodestino)
        else
          CrieAdoTabela_Saldo(nometabeladestino, diretoriodestino, adodataset);

      end
      else
      begin
        strdelete := 'DELETE FROM ' + nometabeladestino;
        if (condicaopesquisa <> '') then
          strdelete := strdelete + ' WHERE ' + condicaopesquisa;
        try
          LocalAdoEditeExclusive(diretoriodestino, strdelete);
          // sem separador "\"
          try
            LocalAdoEditeExclusive(diretoriodestino,
              'PACK ' + nometabeladestino);
          except
          end;
          // sem separador "\"
        except
          ShowMessage('Erro na Deleção da Tabela' + nometabeladestino);
          raise;
        end;
      end;

    end;

  except
    exit;
  end;

  if not crietabelaInexistente then
  begin
    campos := '';
    virgula := ', ';
    for i := 0 to adodataset.FieldDefs.Count - 1 do
    begin
      nome := adodataset.FieldDefs[i].Name;
      if (nome <> '') then
      begin
        campos := campos + nome + virgula;
      end;
      if (i = (adodataset.FieldDefs.Count - 2)) then
        virgula := ' ';
    end;

      oArray := TJSONArray.create;
      // oArray.Add('0');  // marca que vai ser tipo execscript

      strinsereinto :=
       'SELECT * FROM ' + nometabelaorigem;  ;
         if (condicaopesquisa <> '') then
            strinsereinto := strinsereinto + ' WHERE ' + condicaopesquisa;
      adoOrigem := TadoDataSet.Create(nil);
      adoOrigem := DevolveQuery(strinsereinto,'','',adoOrigem);
        if (uppercase(nometabelaOrigem) = 'NOVACLTFOLHA') then
        begin
            oExclua := TStringList.Create;
            oExclua.Add('HORAS_DOM');
            oExclua.Add('HORAS_FER');
            oExclua.Add('VLR_DOM');
            oExclua.Add('VLR_FER');
            oExclua.Add('TXINSS');
            oExclua.Add('IRDEDU');
            oExclua.Add('DIAS');
            oExclua.Add('ULTPONTO');
            oExclua.Add('PODEALTERAR');
       end;
       if (uppercase(nometabelaOrigem) = 'FERIAS') then
        begin
            oExclua := TStringList.Create;
            oExclua.Add('FERIAS_BASE');
            oExclua.Add('FERIAS_MEDIA');
            oExclua.Add('ABONO_TERC');
            oExclua.Add('ABONO_PEC_MEDIA');
            oExclua.Add('ABONO_PEC_BASE');
       end;


      while not adoOrigem.eof do
      begin
        if (uppercase(nometabelaOrigem) = 'NOVACLTFOLHA') or (uppercase(nometabelaOrigem) = 'FERIAS') then
        begin
            str := ConstruaInclusaoINVERSA(adoOrigem, nometabeladestino,oExclua);
        end
        else
            str := ConstruaInclusaoINVERSA(adoOrigem, nometabeladestino);
        oArray.Add(str);
        if oArray.Count > 3 then
        begin

           try
              DBFLOCAL_GenericoAdoEditeDiversos(oArray, diretoriodestino);
           except
               ShowMessage('Erro ao Gravar Registros ');
           end;

           oArray.Destroy;
           oArray := TJSONArray.create;
        end;
        adoOrigem.next;
      end;
      try
        // ShowMessage('numero'+inttostr(oArray.Count)+ ' ' +oArray.Items[0].Value );
        if oArray.Count > 0 then
          DBFLOCAL_GenericoAdoEditeDiversos(oArray, diretoriodestino);

      except

        // ShowMessage('numero'+inttostr(oArray.Count)+ ' ' +oArray.Items[0].Value );
      end;



  end
  else
  begin
  //  GraveTabela_saldo(adodataset, nometabeladestino, diretoriodestino);

  end;

end;



















function Grave_AtualizandoFast_SemPrepararDiretorioOrigem
  (adodataset: TadoDataSet; condicaopesquisa, nometabeladestino,
  diretoriodestino, nometabelaorigem, diretorioorigem: string;
  crietabelanova: Boolean = false;
  crietabelaInexistente: Boolean = false): Boolean;
var
  campos, virgula: string;
  i: integer;
  nome: string;
  strinsereinto: string;
  strdelete: string;
  separador: string;
  caminho_nome_fileexist: string;
begin
  // diretorioorigem := PrepareDiretorioOrigem(diretorioorigem);
  separador := '\';
  if Copy(diretorioorigem, length(diretoriodestino), 1) = '\' then
    separador := '';
  diretorioorigem := diretorioorigem + separador;

  separador := '\';
  if Copy(diretoriodestino, length(diretoriodestino), 1) = '\' then
    separador := '';
  caminho_nome_fileexist := diretoriodestino + separador + nometabeladestino;

  if Copy(uppercase(caminho_nome_fileexist), length(caminho_nome_fileexist) - 3)
    <> '.DBF' then
    caminho_nome_fileexist := caminho_nome_fileexist + '.DBF';

  try
    if (crietabelanova = true) then
    begin
      if FileExists(caminho_nome_fileexist) then
      begin
        strdelete := 'DELETE FROM ' + nometabeladestino;
        if (condicaopesquisa <> '') then
        begin
          strdelete := strdelete + ' WHERE ' + condicaopesquisa;
          try
            LocalAdoEditeExclusive(diretoriodestino, strdelete);
          except
            ShowMessage('Erro na Deleção da Tabela' + nometabeladestino);
          end;
          // sem separador "\"
          try
            LocalAdoEditeExclusive(diretoriodestino,
              'PACK ' + nometabeladestino); // sem separador "\"
          except
          end;
        end
        else
        begin
          if not crietabelaInexistente then
            CrieAdoTabela(nometabeladestino, diretoriodestino)
          else
            CrieAdoTabela_Saldo(nometabeladestino, diretoriodestino,
              adodataset);
        end;
      end
      else if not crietabelaInexistente then
        CrieAdoTabela(nometabeladestino, diretoriodestino)
      else
        CrieAdoTabela_Saldo(nometabeladestino, diretoriodestino, adodataset);

    end
    else
    begin
      if not FileExists(caminho_nome_fileexist) then
      begin
        if not crietabelaInexistente then
          CrieAdoTabela(nometabeladestino, diretoriodestino)
        else
          CrieAdoTabela_Saldo(nometabeladestino, diretoriodestino, adodataset);

      end
      else
      begin
        strdelete := 'DELETE FROM ' + nometabeladestino;
        if (condicaopesquisa <> '') then
          strdelete := strdelete + ' WHERE ' + condicaopesquisa;
        try
          LocalAdoEditeExclusive(diretoriodestino, strdelete);
          // sem separador "\"
          LocalAdoEditeExclusive(diretoriodestino, 'PACK ' + nometabeladestino);
          // sem separador "\"
        except
          ShowMessage('Erro na Deleção da Tabela' + nometabeladestino);
          raise;
        end;
      end;

    end;

  except
    exit;
  end;

  if not crietabelaInexistente then
  begin
    campos := '';
    virgula := ', ';
    for i := 0 to adodataset.FieldDefs.Count - 1 do
    begin
      nome := adodataset.FieldDefs[i].Name;
      if (nome <> '') then
      begin
        campos := campos + nome + virgula;
      end;
      if (i = (adodataset.FieldDefs.Count - 2)) then
        virgula := ' ';
    end;
    strinsereinto := 'INSERT INTO ' + nometabeladestino + ' ( ' + campos + ' ) '
      + 'SELECT ' + campos + ' FROM ' + '"' + diretorioorigem +
      nometabelaorigem + '" ';
    if (condicaopesquisa <> '') then
      strinsereinto := strinsereinto + ' WHERE ' + condicaopesquisa;
    try
      LocalAdoEdite(diretoriodestino, strinsereinto);
    except
      ShowMessage('Erro na Inserção da Tabela' + nometabeladestino);
      raise;
    end;
  end
  else
  begin
    //
    GraveTabela_saldo(adodataset, nometabeladestino, diretoriodestino);

  end;

end;

{ function Grave_AtualizandoFast(adodataset: TadoDataSet;
  condicaopesquisa, nometabeladestino, diretoriodestino, nometabelaorigem,
  diretorioorigem: string; crietabelanova: Boolean = false;
  crietabelaInexistente: Boolean = false): Boolean;
  var
  campos, virgula: string;
  i: integer;
  nome: string;
  strinsereinto: string;
  strdelete: string;
  separador: string;
  caminho_nome_fileexist: string;
  begin
  diretorioorigem := PrepareDiretorioOrigem(diretorioorigem);
  separador := '\';
  if Copy(diretoriodestino, length(diretoriodestino), 1) = '\' then
  separador := '';
  caminho_nome_fileexist := diretoriodestino + separador + nometabeladestino;
  if Copy(uppercase(caminho_nome_fileexist), length(caminho_nome_fileexist) - 3)
  <> '.DBF' then
  caminho_nome_fileexist := caminho_nome_fileexist + '.DBF';

  try
  if (crietabelanova = true) then
  begin
  if FileExists(caminho_nome_fileexist) then
  begin
  strdelete := 'DELETE FROM ' + nometabeladestino;
  if (condicaopesquisa <> '') then
  begin
  strdelete := strdelete + ' WHERE ' + condicaopesquisa;
  try
  LocalAdoEditeExclusive(diretoriodestino, strdelete);
  except
  ShowMessage('Erro na Deleção da Tabela' + nometabeladestino);
  end;
  // sem separador "\"
  try
  LocalAdoEditeExclusive(diretoriodestino,
  'PACK ' + nometabeladestino); // sem separador "\"
  except
  end;
  end
  else
  begin
  if not crietabelaInexistente then
  CrieAdoTabela(nometabeladestino, diretoriodestino)
  else
  CrieAdoTabela_Saldo(nometabeladestino, diretoriodestino,
  adodataset);
  end;
  end
  else if not crietabelaInexistente then
  CrieAdoTabela(nometabeladestino, diretoriodestino)
  else
  CrieAdoTabela_Saldo(nometabeladestino, diretoriodestino, adodataset);

  end
  else
  begin
  if not FileExists(caminho_nome_fileexist) then
  begin
  if not crietabelaInexistente then
  CrieAdoTabela(nometabeladestino, diretoriodestino)
  else
  CrieAdoTabela_Saldo(nometabeladestino, diretoriodestino, adodataset);

  end
  else
  begin
  strdelete := 'DELETE FROM ' + nometabeladestino;
  if (condicaopesquisa <> '') then
  strdelete := strdelete + ' WHERE ' + condicaopesquisa;
  try
  LocalAdoEditeExclusive(diretoriodestino, strdelete);
  // sem separador "\"
  LocalAdoEditeExclusive(diretoriodestino, 'PACK ' + nometabeladestino);
  // sem separador "\"
  except
  ShowMessage('Erro na Deleção da Tabela' + nometabeladestino);
  raise;
  end;
  end;

  end;

  except
  exit;
  end;

  if not crietabelaInexistente then
  begin
  campos := '';
  virgula := ', ';
  for i := 0 to adodataset.FieldDefs.Count - 1 do
  begin
  nome := adodataset.FieldDefs[i].Name;
  if (nome <> '') then
  begin
  campos := campos + nome + virgula;
  end;
  if (i = (adodataset.FieldDefs.Count - 2)) then
  virgula := ' ';
  end;
  strinsereinto := 'INSERT INTO ' + nometabeladestino + ' ( ' + campos + ' ) '
  + 'SELECT ' + campos + ' FROM ' + '"' + diretorioorigem +
  nometabelaorigem + '" ';
  if (condicaopesquisa <> '') then
  strinsereinto := strinsereinto + ' WHERE ' + condicaopesquisa;
  try
  LocalAdoEdite(diretoriodestino, strinsereinto);
  except
  ShowMessage('Erro na Inserção da Tabela' + nometabeladestino);
  raise;
  end;
  end
  else
  begin
  //
  GraveTabela_saldo(AdoDataSet,
  nometabeladestino, diretoriodestino);

  end;

  end;

}

// gravefast com condicao dada...
function Grave_AtualizandoFast_Join(adodataset: TadoDataSet;
  condicaopesquisa, nometabeladestino, diretoriodestino, nometabelaorigem,
  nometabelajoin, condicaojoin, diretorioorigem: string;
  crietabelanova: Boolean = false): Boolean;
var
  campos, camposcondicao, virgula: string;
  i: integer;
  nome: string;
  strinsereinto: string;
  strdelete: string;
  separador: string;
  caminho_nome_fileexist: string;
begin
  diretorioorigem := PrepareDiretorioOrigem(diretorioorigem);
  separador := '\';
  if Copy(diretoriodestino, length(diretoriodestino), 1) = '\' then
    separador := '';
  caminho_nome_fileexist := diretoriodestino + separador + nometabeladestino;
  if Copy(uppercase(caminho_nome_fileexist), length(caminho_nome_fileexist) - 3)
    <> '.DBF' then
    caminho_nome_fileexist := caminho_nome_fileexist + '.DBF';

  try
    if (not crietabelanova) and FileExists(caminho_nome_fileexist) then
    begin
      strdelete := 'DELETE FROM ' + nometabeladestino;
      if (condicaopesquisa <> '') then
        strdelete := strdelete + ' WHERE ' + condicaopesquisa;
      try
        LocalAdoEditeExclusive(diretoriodestino, strdelete);
        // sem separador "\"
      except
        ShowMessage('Erro na Deleção da Tabela' + nometabeladestino);
        raise;
      end;
    end
    else
      CrieAdoTabela(nometabeladestino, diretoriodestino); // sem separador "\"
  except
    exit;
  end;

  campos := '';
  virgula := ', ';
  for i := 0 to adodataset.FieldDefs.Count - 1 do
  begin
    nome := adodataset.FieldDefs[i].Name;
    if (nome <> '') then
    begin
      campos := campos + nome + virgula;
    end;
    if (i = (adodataset.FieldDefs.Count - 2)) then
      virgula := ' ';
  end;

  camposcondicao := '';
  virgula := ', ';
  for i := 0 to adodataset.FieldDefs.Count - 1 do
  begin
    nome := adodataset.FieldDefs[i].Name;
    if (nome <> '') then
    begin
      camposcondicao := camposcondicao + nometabelaorigem + '.' + nome
        + virgula;
    end;
    if (i = (adodataset.FieldDefs.Count - 2)) then
      virgula := ' ';
  end;

  strinsereinto := 'INSERT INTO ' + nometabeladestino + ' ( ' + campos + ' ) ' +
    'SELECT ' + camposcondicao + ' FROM ' + '"' + diretorioorigem +
    nometabelaorigem + '",' + '"' + diretorioorigem + nometabelajoin + '"';
  if (condicaojoin <> '') then
    strinsereinto := strinsereinto + ' WHERE ' + condicaojoin;
  try
    LocalAdoEdite(diretoriodestino, strinsereinto);
  except
    ShowMessage('Erro na Inserção da Tabela ' + nometabeladestino);
    raise;
  end;

end;

{
  INSERT INTO OrdersArchive (order_id, order_date, ship_name) ;
  SELECT order_id, order_date, ship_date FROM Orders ;
  WHERE order_date >= (DATE()-30)
}

function GraveTabela(Origem: TadoDataSet;
  nometabela, diretorio: string): Boolean;
var
  tsetor: string;
  i, icheck, max_id: integer;
  arrayjson: TJSonArray;
  Destino: TadoDataSet;

begin
  result := true;
  if Origem.RecordCount < 1 then
    exit;
  try
    Destino := TadoDataSet.Create(nil);
    Destino := AdoQuery_Desconectado(diretorio, 'Select * from ' + nometabela +
      ' where id = null', Destino);
    max_id := MaxId(diretorio, 'SELECT MAX(ID) FROM ' + nometabela) + 1;
    if Origem.RecordCount > 0 then
      while not Origem.eof do
      begin
        if (uppercase(nometabela) = 'CADEST') and
          (Origem.fieldbyName('ID').asInteger = 335) then
          result := true;
        Destino.Append;
        for i := 0 to Origem.Fields.Count - 1 do
        begin
          if (Destino.FieldDefs.IndexOf(Origem.Fields[i].DisplayName) > -1) then
          begin
            if (Origem.Fields[i].DataType = ftMemo) then
              continue;
            if (Origem.Fields[i].FieldKind = fkdata) then
              Destino.fieldbyName(Origem.Fields[i].DisplayName).value :=
                Origem.Fields[i].value;
          end;

        end;
        try
          GraveRegistroLocalComId(Destino, diretorio, nometabela, max_id);
        except
          ShowMessage('Erro ' + nometabela + ' Registro ID ' +
            Origem.fieldbyName('ID').AsString);
        end;
        max_id := max_id + 1;
        Destino.Post;

        Origem.next;
      end;

  except
    result := false;
  end;
  Destino.Destroy;
end;

// tabela sem ID
function GraveTabela_saldo(Origem: TadoDataSet;
  nometabela, diretorio: string): Boolean;
var
  tsetor: string;
  i, icheck, max_id: integer;
  arrayjson: TJSonArray;
  Destino: TadoDataSet;

begin
  result := true;
  if Origem.RecordCount < 1 then
    exit;
  try
    Destino := TadoDataSet.Create(nil);
    Destino.Clone(Origem);
    Destino.Recordset := nil;
    Destino.Fields.Clear;
    Destino.CreateDataSet;
    // AdoQuery_Desconectado(diretorio, 'Select * from ' + nometabela +
    // ' where id = null', Destino);
    if Origem.RecordCount > 0 then
      while not Origem.eof do
      begin
        Destino.Append;
        for i := 0 to Origem.Fields.Count - 1 do
        begin
          if (Destino.FieldDefs.IndexOf(Origem.Fields[i].DisplayName) > -1) then
          begin
            if (Origem.Fields[i].DataType = ftMemo) then
              continue;
            if (Origem.Fields[i].FieldKind = fkdata) then
              Destino.fieldbyName(Origem.Fields[i].DisplayName).value :=
                Origem.Fields[i].value;
          end;

        end;
        try
          GraveSoIncluaRegistroLocalSemID(Destino, diretorio, nometabela);
          // GraveRegistroLocalComId(Destino, diretorio, nometabela, max_id);
        except
          ShowMessage('Erro ' + nometabela);
        end;

        Destino.Post;

        Origem.next;
      end;

  except
    result := false;
  end;
  Destino.Destroy;
end;

{
  function PackAdoTabela(nometabela, diretorio: string): Boolean;
  var
  i: integer;
  str, caminho: string;
  AdoCommand: TAdoCommand;
  // AdoConection : TAdoConnection;
  Origem: TADODataSet;
  begin
  if Copy(uppercase(nometabela), length(nometabela) - 3) <> '.DBF' then
  nometabela := nometabela + '.DBF';
  Origem := TADODataSet.Create(nil);
  Origem := DevolveQuery('SELECT * FROM ' + nometabela + ' WHERE id = null ',
  dmadofinan.PATH_TRABALHO, '', Origem);
  str := CrieTabelaFoxPlus_SQL(Origem, nometabela);
  if FileExists(diretorio + '\' + nometabela) then
  begin
  if not DeleteFile(diretorio + '\' + nometabela) then
  begin
  ShowMessage('Não foi possivel Criar Tabela ' + nometabela);
  result := false;
  exit;
  end;
  end;
  result := true;
  AdoCommand := TAdoCommand.Create(nil);

  if Copy(diretorio, length(diretorio), 1) <> '\' then
  diretorio := diretorio + '\';

  str := 'execscript([USE ' + nometabela + ']+CHR(13)+CHR(10)+' +
  '[COPY STRUCTURE TO ' + 'STR' + nometabela + ']+CHR(13)+CHR(10)+' + '[USE '
  + 'STR' + nometabela + ']+CHR(13)+CHR(10)+' + '[COPY  TO ' + 'FOX' +
  nometabela + ' TYPE FOXPLUS]+CHR(13)+CHR(10)+' +
  '[CLOSE TABLES]+CHR(13)+CHR(10) )';

  caminho := dmadofinan.UD_MAPCLIENTE + '\' + 'DADOS';
  AdoCommand.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
  caminho + ';'+'Exclusive=Yes;';
  AdoCommand.CommandText := str;
  try
  try
  AdoCommand.Execute;

  caminho := caminho + '\';

  CopyFile(PwideChar(caminho + 'FOX' + nometabela),
  PwideChar(diretorio + nometabela), true);

  except
  result := false;
  end;
  finally
  if FileExists(caminho + 'STR' + nometabela) then
  DeleteFile(caminho + 'STR' + nometabela);

  if FileExists(caminho + 'FOX' + nometabela) then
  DeleteFile(caminho + 'FOX' + nometabela);

  AdoCommand.Destroy;
  end;
  Origem.Destroy;

  end;
}

function CrieAdoTabela(nometabela, diretorio: string): Boolean;
var
  i: integer;
  str, caminho: string;
  AdoCommand: TAdoCommand;
  // AdoConection : TAdoConnection;
  Origem: TadoDataSet;
begin
  if Copy(uppercase(nometabela), length(nometabela) - 3) <> '.DBF' then
    nometabela := nometabela + '.DBF';
  Origem := TadoDataSet.Create(nil);
  Origem := DevolveQuery('SELECT * FROM ' + nometabela + ' WHERE id = null ',
    dmadofinan.PATH_TRABALHO, '', Origem);
  str := CrieTabelaFoxPlus_SQL(Origem, nometabela);
  if FileExists(diretorio + '\' + nometabela) then
  begin
    if not DeleteFile(diretorio + '\' + nometabela) then
    begin
      ShowMessage('Não foi possivel Criar Tabela ' + nometabela);
      result := false;
      exit;
    end;
  end;
  result := true;
  AdoCommand := TAdoCommand.Create(nil);

  if Copy(diretorio, length(diretorio), 1) <> '\' then
    diretorio := diretorio + '\';

  str := 'execscript([USE ' + nometabela + ']+CHR(13)+CHR(10)+' +
    '[COPY STRUCTURE TO ' + 'STR' + nometabela + ']+CHR(13)+CHR(10)+' + '[USE '
    + 'STR' + nometabela + ']+CHR(13)+CHR(10)+' + '[COPY  TO ' + 'FOX' +
    nometabela + ' TYPE FOXPLUS]+CHR(13)+CHR(10)+' +
    '[CLOSE TABLES]+CHR(13)+CHR(10) )';

  caminho := dmadofinan.UD_MAPCLIENTE + '\' + 'DADOS';
  AdoCommand.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
    caminho + ';';
  AdoCommand.CommandText := str;
  try
    try
      AdoCommand.Execute;

      caminho := caminho + '\';

      CopyFile(PwideChar(caminho + 'FOX' + nometabela),
        PwideChar(diretorio + nometabela), true);

    except
      result := false;
    end;
  finally
    if FileExists(caminho + 'STR' + nometabela) then
      DeleteFile(caminho + 'STR' + nometabela);

    if FileExists(caminho + 'FOX' + nometabela) then
      DeleteFile(caminho + 'FOX' + nometabela);

    AdoCommand.Destroy;
  end;
  Origem.Destroy;

end;

function CrieAdoTabela_Saldo(nometabela, diretorio: string;
  Origem: TadoDataSet): Boolean;
var
  i: integer;
  str, caminho: string;
  AdoCommand: TAdoCommand;
  // AdoConection : TAdoConnection;
  // Origem: TadoDataSet;
begin
  if Copy(uppercase(nometabela), length(nometabela) - 3) <> '.DBF' then
    nometabela := nometabela + '.DBF';
  CrieTabelaSQL(nometabela, '', diretorio, Origem)

end;

function CrieTabelaFoxPlus_SQL(adodataset: TadoDataSet;
  nometabela: string): string;
var
  str, nome: string;
  i, Size, precision, scale: integer;
  campo, campos, virgula: string;
begin
  campos := '';
  virgula := ', ';
  for i := 0 to adodataset.FieldDefs.Count - 1 do
  begin
    nome := adodataset.FieldDefs[i].Name;
    Size := adodataset.FieldDefs[i].Size;
    precision := adodataset.FieldDefs[i].precision;
    campo := '';
    case adodataset.FieldDefs[i].DataType of
      ftDate, ftDateTime:
        begin
          campo := nome + ' d ';
        end;
      ftBCD, ftFloat:
        campo := nome + ' n(18,4) ';
      ftLargeInt:
        campo := nome + ' n(10,0) ';

      ftInteger, ftSmallInt:
        campo := nome + ' n(4,0) '; // NTEGER(4)'; // + ' numeric(5,0)';
      ftstring, ftWideString, ftMemo, ftFixedChar:
        campo := nome + ' c(' + inttostr(Size) + ') ';
      ftBoolean:
        campo := nome + ' l ';
    end;
    if (campo <> '') then
    begin
      campos := campos + campo + virgula;

    end;
    if (i = (adodataset.FieldDefs.Count - 2)) then
      virgula := ' ';
  end;

  result := 'CREATE TABLE TempTable ( ' + campos + ' )';

end;

end.
