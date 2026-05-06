unit funcoes_transf_dbf;

interface

uses adodb, SysUtils, DB, funcoes_server, Dialogs, windows, funcoes_uti,
  vcl.Controls, oledb, Classes, DBXJSON;

function CrieAdoTabelaRenomeada(nometabela: string; str_altera_fields: TStrings;
  diretorio, diretoriomapeado: string): Boolean;
function CrieAdoTabelaRenomeada_delete(nometabela: string;
  str_altera_fields: TStrings; diretorio, diretoriomapeado: string)
  : Boolean; overload;

function Altere_TamanhoCampos_Tabelas(nometabela, diretorio, diretoriomapeado
  : string): Boolean;

function Verifique_Tabelas(nometabela, diretorio, diretoriomapeado
  : string): Boolean;

function CrieTabelaFoxPlus2_SQL(adodataset: TADODataSet;
  nometabela: string): string;

// function CrieAdoTabelaRenomeadaServidor(nometabela, str_altera_fields,
// diretorio: string): Boolean; overload;

function StrCrieTabela_SQL(adodataset: TADODataSet; nometabela: string): string;

function CrieTabelaSQL(nometabela, diretorio, diretoriomapeado: string;
  adoVirtual: TADODataSet): Boolean;

function Altera_Tabelas_MudaCodigo(nometabela, diretorio, diretoriomapeado
  : string): Boolean;

function Altera_Tabelas_DeletaMudaCodigo(nometabela, diretorio, diretoriomapeado
  : string): Boolean;

function Crie_Nova_Tabela_DBF(nometabela: string;
  adodataset: TADODataSet): Boolean;

// REFERE-SE A CRIAçÂO DE TABELAS
// function ptCrie_Nova_Tabela_DBF(nometabela, diretorio: string;
 // adoVirtual: TADODataSet): Boolean;




implementation

uses u_dmadofinan;



// altera os tamanhos dos campos_id
function Altere_TamanhoCampos_Tabelas(nometabela, diretorio, diretoriomapeado
  : string): Boolean;
var
  Origem: TADODataSet;
  i: integer;
  tret: Boolean;
  max_id: integer;
  str: string;
  ofield_def: TFieldDef;
  ofield: TField;
  str_altera_fields: TStrings;
  retvaried: Boolean;
begin

  result := false;
  str_altera_fields := TStringList.Create;

 if (nometabela = 'LOT_VENDA') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('ID_VENDA');
    ///  if (TBCDField(ofield_def).Precision > 9) or (TBCDField(ofield_def).size > 8)
 //       then
        tret := false;
    except
      tret := true;
    end;

    if tret then
      exit;

    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_TYPE = ''N'',field_len = 10, field_dec = 0 WHERE FIELD_NAME = ''ID_VENDA'' ');
    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_TYPE = ''N'',field_len = 12, field_dec = 0 WHERE FIELD_NAME = ''ID_LOTE'' ');

 //   str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
  //    ' SET FIELD_TYPE = ''N'',field_len = 8, field_dec = 0 WHERE FIELD_NAME = ''CERTIF'' ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' ( id, id_venda, id_lote, safra, cont, prod, lote, setor, dta_venda, dta_dep,apronte, tipoprod, tipokg, tipovenda, kg_lote, bulk_KG, fino, dalton, vassoura, po, certif, firma, cnpj, dta_evento) '
      + ' SELECT ' +
      'id, id_venda, id_lote, safra, cont, prod, lote, setor, dta_venda, dta_dep,apronte, tipoprod, tipokg, tipovenda, kg_lote, bulk_KG, fino, dalton, vassoura, po, certif, firma, cnpj, dta_evento'
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    exit;
  end;


  ///

  if (nometabela = 'SOBRACALC') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('ID_LOTE');
        tret := false;
    except
      tret := true;
    end;

    if tret then
      exit;

    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_TYPE = ''N'',field_len = 12, field_dec = 0 WHERE FIELD_NAME = ''ID_LOTE'' ');


    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      '(id, id_cmp, id_org, id_lote, setor, lote, safra, prod_tp, prod_tplot, certif, quant_cmp, quant_org, benef, kg_ent, kg_faz, aprove, desapr, bom, peq, mofo, benef_a, kg_faz_a, kg_ent_a, aprove_a, desapr_a, bom_a,'+
     'peq_a, mofo_a, data_alt, kg_lote, bulk_KG, fino, dalton, kg_lote_a, bulk_a, fino_a, dalton_a, kg_rat)'
      + ' SELECT ' +
      'id, id_cmp, id_org, id_lote, setor, lote, safra, prod_tp, prod_tplot, certif, quant_cmp, quant_org, benef, kg_ent, kg_faz, aprove, desapr, bom, peq, mofo, benef_a, kg_faz_a, kg_ent_a, aprove_a, desapr_a, bom_a,'+
     'peq_a, mofo_a, data_alt, kg_lote, bulk_KG, fino, dalton, kg_lote_a, bulk_a, fino_a, dalton_a, kg_rat'
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    exit;
  end;



  if (nometabela = 'VENDACALC') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('ID_LOTE');
        tret := false;
    except
      tret := true;
    end;

    if tret then
      exit;

    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_TYPE = ''N'',field_len = 12, field_dec = 0 WHERE FIELD_NAME = ''ID_LOTE'' ');


    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      '(id, id_cmp, id_org, id_lote, setor, lote, safra, prod_tp, prod_tplot, certif, quant_cmp, quant_org, benef, kg_ent, kg_faz, aprove, desapr, bom, peq, mofo, benef_a, kg_faz_a, kg_ent_a, aprove_a, desapr_a, bom_a,'+
     'peq_a, mofo_a, data_alt, kg_lote, bulk_KG, fino, dalton, kg_lote_a, bulk_a, fino_a, dalton_a, kg_rat)'
      + ' SELECT ' +
      'id, id_cmp, id_org, id_lote, setor, lote, safra, prod_tp, prod_tplot, certif, quant_cmp, quant_org, benef, kg_ent, kg_faz, aprove, desapr, bom, peq, mofo, benef_a, kg_faz_a, kg_ent_a, aprove_a, desapr_a, bom_a,'+
     'peq_a, mofo_a, data_alt, kg_lote, bulk_KG, fino, dalton, kg_lote_a, bulk_a, fino_a, dalton_a, kg_rat'
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    exit;
  end;


  if (nometabela = 'TRIAG_MOV') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('ID_LOTE');
    ///  if (TBCDField(ofield_def).Precision > 9) or (TBCDField(ofield_def).size > 8)
 //       then
        tret := false;
    except
      tret := true;
    end;

    if tret then
      exit;

    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_TYPE = ''N'',field_len = 12, field_dec = 0 WHERE FIELD_NAME = ''ID_LOTE'' ');

 //   str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
  //    ' SET FIELD_TYPE = ''N'',field_len = 8, field_dec = 0 WHERE FIELD_NAME = ''CERTIF'' ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;
     {

 id, id_lote, lote, safra, setor, prod, editado, transp, natura, benef, tipoprod, apronte, kg_faz, dta_ent, kg_ent, dta_aprove, aprove, desaprove, dta_catag, bom, peq, po, dta_mofo, mofo, dta_bulk, dta_res

 }

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      '(id, id_lote, lote, safra, setor, prod, editado, transp, natura, benef, tipoprod, apronte, kg_faz, dta_ent, kg_ent, dta_aprove, aprove, desaprove, dta_catag, bom, peq, po, dta_mofo, mofo, dta_bulk, dta_res)'
      + ' SELECT ' +
      'id, id_lote, lote, safra, setor, prod, editado, transp, natura, benef, tipoprod, apronte, kg_faz, dta_ent, kg_ent, dta_aprove, aprove, desaprove, dta_catag, bom, peq, po, dta_mofo, mofo, dta_bulk, dta_res'
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    exit;
  end;


  if (nometabela = 'FRUTADLT') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('ID_LOTE');
    ///  if (TBCDField(ofield_def).Precision > 9) or (TBCDField(ofield_def).size > 8)
 //       then
        tret := false;
    except
      tret := true;
    end;

    if tret then
      exit;

    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_TYPE = ''N'',field_len = 12, field_dec = 0 WHERE FIELD_NAME = ''ID_LOTE'' ');

 //   str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
  //    ' SET FIELD_TYPE = ''N'',field_len = 8, field_dec = 0 WHERE FIELD_NAME = ''CERTIF'' ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;
    {
     FRUTADLT
  id, id_lote, lote, safra, setor, prod, codprod, tpprod, dtacompra, quant, valor, polpa, contrato, forn

}

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      '(id, id_lote, lote, safra, setor, prod, codprod, tpprod, dtacompra, quant, valor, polpa, contrato, forn)'
      + ' SELECT ' +
      'id, id_lote, lote, safra, setor, prod, codprod, tpprod, dtacompra, quant, valor, polpa, contrato, forn'
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    exit;
  end;

  if (nometabela = 'FERGERAL') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('ID_LOTE');
    ///  if (TBCDField(ofield_def).Precision > 9) or (TBCDField(ofield_def).size > 8)
 //       then
        tret := false;
    except
      tret := true;
    end;

    if tret then
      exit;

    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_TYPE = ''N'',field_len = 12, field_dec = 0 WHERE FIELD_NAME = ''ID_LOTE'' ');

 //   str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
  //    ' SET FIELD_TYPE = ''N'',field_len = 8, field_dec = 0 WHERE FIELD_NAME = ''CERTIF'' ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;
   {
  FERGERAL
    id, id_lote, dta_cocho, inicio_fer, fim_fer, alt_mass, tem_amb, humid_amb, lote, setor, safra, prod, trab, trab2, inicio_sec, fim_sec, tipo_sec
    }


    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      '(id, id_lote, dta_cocho, inicio_fer, fim_fer, alt_mass, tem_amb, humid_amb, lote, setor, safra, prod, trab, trab2, inicio_sec, fim_sec, tipo_sec)'
      + ' SELECT ' +
      'id, id_lote, dta_cocho, inicio_fer, fim_fer, alt_mass, tem_amb, humid_amb, lote, setor, safra, prod, trab, trab2, inicio_sec, fim_sec, tipo_sec'
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    exit;
  end;

  if (nometabela = 'FERDADOS') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('DTA_COCHO');
    except
      tret := false;
    end;

    if tret then
      exit;

        str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''DTA_COCHO'', ''D'', 8, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

 //   str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
   //   ' SET FIELD_TYPE = ''N'',field_len = 12, field_dec = 0 WHERE FIELD_NAME = ''ID_LOTE'' ');


    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

{

   id, id_lote, id_geral, data, hora, superficie, meio, fundo, media, evento, setor, safra, lote, prod
}


    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      '(id, id_lote, id_geral, data, hora, superficie, meio, fundo, media, evento, setor, safra, lote, prod,dta_cocho)'
      + ' SELECT ' +
      'id, id_lote, id_geral, data, hora, superficie, meio, fundo, media, evento, setor, safra, lote, prod, 0 as dta_cocho'
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    exit;
  end;






end;





function Verifique_Tabelas(nometabela, diretorio, diretoriomapeado
  : string): Boolean;
var
  Origem: TADODataSet;
  i: integer;
  tret: Boolean;
  max_id: integer;
  str: string;
  ofield_def: TFieldDef;
  ofield: TField;
  str_altera_fields: TStrings;
  retvaried: Boolean;
begin

  result := false;
  str_altera_fields := TStringList.Create;


  if (nometabela = 'GRATIF') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where num_mod <> '''' ',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('ID');
    except
      tret := false;
    end;

    if tret then
      exit;

       str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''ID'', ''N'', 12, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');




    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido'+
        ' (Alterar estrutura Tabela GRATIF.DBF)');
      exit;
    end;


    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      '(num_mod, codser, setor, percent, vlrdiaria, dta_ini, dta_fim, ini_val, fim_val, '+
        'ID )'
      + ' SELECT ' +
      'num_mod, codser, setor, percent, vlrdiaria, dta_ini, dta_fim, ini_val, fim_val, '+
       ' 0 as ID '
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    exit;
  end;







  if (nometabela = 'MOVFIN') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where mov_id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('ID');
    except
      tret := false;
    end;

    if tret then
      exit;

       str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''ID'', ''N'', 12, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');




    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;


    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      '(data, valor, debito, credito, tipo, tp_fin, tp_ok, doc, hist, tipo_doc, forn, '+
      'venc, doc_dupl, nhist, doc_fisc, emissor, data_emi, obs, mov_id, outro_id, '+
        'serienf, basecalc, isento, outros, icms, livro, codigof,ID )'
      + ' SELECT ' +
      'data, valor, debito, credito, tipo, tp_fin, tp_ok, doc, hist, tipo_doc, '+
        'forn, venc, doc_dupl, nhist, doc_fisc, emissor, data_emi, obs, mov_id, outro_id, '+
        'serienf, basecalc, isento, outros, icms, livro, codigof,'+
       ' 0 as ID '
      + ' FROM    ' + 'R_' + nometabela;



    GenericoAdoEdite(str, dmadofinan.PATH_CONTAB);
    exit;
  end;

 if (nometabela = 'PLACON') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where numconta = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('ID');
    except
      tret := false;
    end;

    if tret then
      exit;

       str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''ID'', ''N'', 12, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');




    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;


    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      '( numconta, grau, descricao, sdo, ant_sdo, desc2, data,'+
                 ' data_ant, val1, val2, val3, val4, indice, taxa,ID)'+
       ' SELECT ' +
      ' numconta, grau, descricao, sdo, ant_sdo, desc2, data,'+
                 ' data_ant, val1, val2, val3, val4, indice, taxa, 0 as ID'+
      ' FROM    ' + 'R_' + nometabela;



    GenericoAdoEdite(str, dmadofinan.PATH_CONTAB);
    exit;
  end;

 if (nometabela = 'BANCOS') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where NBANCO = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('ID');
    except
      tret := false;
    end;

    if tret then
      exit;

       str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''ID'', ''N'', 10, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');




    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;


    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
     ' (nbanco, nome_banco, saldo, desc2, contab, sdo_r, data_ult, sdo_ant, reg_no, reg_ult, ID) '+
     ' SELECT nbanco, nome_banco, saldo, desc2, contab, sdo_r, data_ult, sdo_ant, reg_no,'+
        ' reg_ult, 0 AS ID '
       + ' FROM    ' + 'R_' + nometabela;



    GenericoAdoEdite(str, dmadofinan.PATH_CONTAB);
    exit;
  end;




  if (nometabela = 'FERGERAL') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('ID_COCHO');
    except
      tret := false;
    end;

    if tret then
      exit;

       str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''ID_COCHO'', ''N'', 9, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');




    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;


    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      '(id, id_lote, dta_cocho, inicio_fer, fim_fer, alt_mass, tem_amb, humid_amb, lote, setor, safra, prod, trab, trab2, inicio_sec, fim_sec, tipo_sec,id_cocho)'
      + ' SELECT ' +
      'id, id_lote, dta_cocho, inicio_fer, fim_fer, alt_mass, tem_amb, humid_amb, lote, setor, safra, prod, trab, trab2, inicio_sec, fim_sec, tipo_sec,1 as id_cocho'
      + ' FROM    ' + 'R_' + nometabela;



    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    exit;
  end;





  if (nometabela = 'FERDADOS') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('SUP1');
    except
      tret := false;
    end;

    if tret then
      exit;

       str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''SUP1'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

       str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''SUP2'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

      str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''SUP3'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

      str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''SUP4'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

       str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''SUP5'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

         str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''MEIO1'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

       str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''MEIO2'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

      str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''MEIO3'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

      str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''MEIO4'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

       str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''MEIO5'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');





    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;


    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      '(id, id_lote, id_geral, data, hora, superficie, meio, fundo, media, evento, setor, safra, lote, prod,dta_cocho,sup1,sup2,sup3,sup4,sup5,meio1,meio2,meio3,meio4,meio5)'
      + ' SELECT ' +
      'id, id_lote, id_geral, data, hora, superficie, meio, fundo, media, evento, setor, safra, lote, prod,dta_cocho,'+
     '0 as sup1,0 as sup2,0 as sup3,0 as sup4,0 as sup5,0 as meio1,0 as meio2,0 as meio3,0 as meio4,0 as meio5'
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    exit;
  end;







  if (nometabela = 'VENDAS') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('COMPLEM');
    except
      tret := false;
    end;
    if tret then
      exit;
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''COMPLEM'', ''N'', 8, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');


    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;


    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' ( id, data, safra, prod, cont, quant, valor, preco, doc, firma, mov_id, outro_id, muda_int, prod_tp, certif,complem) '
      + ' SELECT ' +
      ' id, data, safra, prod, cont, quant, valor, preco, doc, firma, mov_id, outro_id, muda_int, prod_tp, certif, 0 as complem '
      + ' FROM    ' + 'R_' + nometabela;


    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    exit;
  end;




  if (nometabela = 'FIRMA') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('CNPJ');
    except
      tret := false;
    end;
    if tret then
      exit;
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''CNPJ'', ''C'', 16, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''IE'', ''C'', 12, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' ( id, cod, DESCRI, contabil, sdo_fis, sdo_cr, ult_atual, sdo_sc, data_sc, ad_conta, ord_conta, '
      + 'estabel,CNPJ, IE ) ' + ' SELECT ' +
      '  id, cod, DESCRI, contabil, sdo_fis, sdo_cr, ult_atual, sdo_sc, data_sc, ad_conta, ord_conta, '
      + 'estabel, '''' as CNPJ, '''' as IE  ' +

      ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    exit;
  end;

  { i, tipo, `local`
  }
  if (nometabela = 'NFE_LOTE') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('FORN_CLI');
    except
      tret := false;
    end;
    if tret then
      exit;
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''FORN_CLI'', ''C'', 8, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''E_ORIG'', ''C'', 8, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''CODIGOF'', ''C'', 5, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' ( id, itensnf_id, lote_id, dta_ent, dta_emi, kg, prod, lote, setor, safra, nfiscal,'
      + ' serie ,forn_cli,e_orig, codigof )' + ' SELECT ' +
      '  id, itensnf_id, lote_id, dta_ent, dta_emi, kg, prod, lote, setor, safra, nfiscal,'
      + ' serie , ''    20  '' as forn_cli, ''    ''+setor as e_orig, ''122'' as codigof '
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    exit;
  end;

  if (nometabela = 'CODFISC') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('CFOP');
    except
      tret := false;
    end;
    if tret then
      exit;
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''CFOP'', ''C'', 4, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela + ' ( id, cod, DESCRI, tipo, `local`,   '
      + ' CFOP )' + ' SELECT ' + 'id, cod, DESCRI, tipo, `local`, '''' as CFOP '
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    exit;
  end;

  if (nometabela = 'NFISCAL') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('PROD_TP');
      if (ofield_def.DataType = ftBCD) or (ofield_def.DataType = ftFloat) then
        tret := false;
    except
      tret := true;
    end;
    if tret then
      exit;
    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_TYPE = ''N'',field_len = 8, field_dec = 0 WHERE FIELD_NAME = ''PROD_TP'' ');

    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_TYPE = ''N'',field_len = 8, field_dec = 0 WHERE FIELD_NAME = ''CERTIF'' ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' ( id, data, valor, vunit, serienf, doc_fisc, doc, emissor, basecalc, isento, outros, data_emi, icms, estab, codigof, tipo, nordem, quant, prod,'
      + ' cont, e_orig, forn_cli, tp_ordem, tp_emissor, mov_id, prod_tp, certif )'
      + ' SELECT ' +
      ' id, data, valor, vunit, serienf, doc_fisc, doc, emissor, basecalc, isento, outros, data_emi, icms, estab, codigof, tipo, nordem, quant, prod,'
      + ' cont, e_orig, forn_cli, tp_ordem, tp_emissor, mov_id, round(prod_tp,0) as prod_tp, round(certif,0) as certif '
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    exit;
  end;

  if (nometabela = 'ITENSFIS') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('PROD_TP');
      if (ofield_def.DataType = ftBCD) or (ofield_def.DataType = ftFloat) then
        tret := false;
    except
      tret := true;
    end;
    if tret then
      exit;
    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_TYPE = ''N'',field_len = 8, field_dec = 0 WHERE FIELD_NAME = ''PROD_TP'' ');

    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_TYPE = ''N'',field_len = 8, field_dec = 0 WHERE FIELD_NAME = ''CERTIF'' ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' (id, e_orig, emissor, doc, codigof, quant, vunit, valor, prod, forn_cli, cont, basecalc, isento, outros, icms,'
      + ' data, data_emi, tipo, tp_emissor, doc_fisc, outro_id, prod_tp, certif) '
      + ' SELECT ' +
      ' id, e_orig, emissor, doc, codigof, quant, vunit, valor, prod, forn_cli, cont, basecalc, isento, outros, icms,'
      + ' data, data_emi, tipo, tp_emissor, doc_fisc, outro_id,' +
      '  round(prod_tp,0) as prod_tp, round(certif,0) as certif ' + ' FROM    '
      + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    exit;
  end;

  //id, id_venda, id_lote, safra, cont, prod, lote, setor, dta_venda, dta_dep,apronte, tipoprod, tipokg, tipovenda, kg_lote, bulk, fino, dalton, vassoura, po, certif, firma, cnpj, dta_evento
 //

  if (nometabela = 'VENDAS') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('PROD_TP');
      if (ofield_def.DataType = ftBCD) or (ofield_def.DataType = ftFloat) then
        tret := false;
    except
      tret := true;
    end;

    if tret then
      exit;

    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_TYPE = ''N'',field_len = 8, field_dec = 0 WHERE FIELD_NAME = ''PROD_TP'' ');

    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_TYPE = ''N'',field_len = 8, field_dec = 0 WHERE FIELD_NAME = ''CERTIF'' ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' ( id, data, safra, prod, cont, quant, valor, preco, doc, firma, mov_id, outro_id, muda_int, prod_tp, certif) '
      + ' SELECT ' +
      ' id, data, safra, prod, cont, quant, valor, preco, doc, firma, mov_id, outro_id, muda_int, round(prod_tp,0) as prod_tp, round(certif,0) as certif '
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    exit;
  end;
   if (nometabela = 'LOTE') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('ID_LOTE');
    except
      tret := false;
    end;

    if tret then
      exit;
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''ID_LOTE'', ''N'', 12, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

   { str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''KG_RESTO'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''KG_BULK'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''DTA_RESTO'', ''D'', 8, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');
    }
    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' (id, setor, prod, safra, lote, u_benef, dta_ent, dta_aprove, natura, benef, transp, '
      + 'apronte, fecha, quant_fr, quant_pa, quant_ri,' +
      ' kg_faz, kg_ent, aprove, desaprove, bom, b_rateio, b_venda, tipoprod,' +
      ' peq, po, mofo, dta_catag, dta_mofo,dta_bulk,dta_res,CONVERSA,kg_resto,'+
      'kg_bulk,dta_resto,id_LOTE ) ' +
      'SELECT id, setor, prod, safra, lote, u_benef, dta_ent, dta_aprove, natura, benef, transp, '
      + 'apronte, fecha, quant_fr, quant_pa, quant_ri,' +
      ' kg_faz, kg_ent, aprove, desaprove, bom, b_rateio, b_venda, tipoprod,' +
      ' peq, po, mofo, dta_catag, dta_mofo,dta_bulk,dta_res,CONVERSA,'+
         ' kg_resto,kg_bulk,dta_resto,'+
         '((VAL(safra) - 1980) * 10000000 + VAL(setor) * 100000 + VAL(lote) * 100 + VAL(prod)) as ID_LOTE'
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    exit;
  end;


  if (nometabela = 'LOTE') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('VLR_PA');
    except
      tret := false;
    end;

    if not tret then
      exit;

    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_NAME = ''DTA_ENT'' WHERE FIELD_NAME = ''DATAINI'' ');
    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_NAME = ''DTA_APROVE'' WHERE FIELD_NAME = ''DATAFIM'' ');

    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_NAME = ''KG_FAZ'' WHERE FIELD_NAME = ''VQUANT_FR'' ');
    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_NAME = ''KG_ENT'' WHERE FIELD_NAME = ''VQUANT_PA'' ');

    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_NAME = ''APROVE'' WHERE FIELD_NAME = ''VLR_FR'' ');
    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_NAME = ''DESAPROVE'' WHERE FIELD_NAME = ''VLR_PA'' ');

    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_NAME = ''BOM'' WHERE FIELD_NAME = ''VLR_RI'' ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''PEQ'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''PO'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''MOFO'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''DTA_CATAG'', ''D'', 8, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''DTA_MOFO'', ''D'', 8, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''DTA_BULK'', ''D'', 8, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''DTA_RES'', ''D'', 8, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''CONVERSA'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' (id, setor, prod, safra, lote, u_benef, dta_ent, dta_aprove, natura, benef, transp, '
      + 'apronte, fecha, quant_fr, quant_pa, quant_ri,' +
      ' kg_faz, kg_ent, aprove, desaprove, bom, b_rateio, b_venda, tipoprod,' +
      ' peq, po, mofo, dta_catag, dta_mofo,dta_bulk,dta_res,CONVERSA ) ' +
      ' SELECT id, setor, prod, safra, lote, u_benef, dataini, datafim, natura, benef, transp, apronte, fecha, quant_fr, quant_pa, quant_ri,'
      + ' vquant_fr, vquant_pa, vlr_fr, vlr_pa, vlr_ri, b_rateio, b_venda, tipoprod , 0 as peq, 0 as po, 0 as mofo, 0 as dta_catag, 0 as dta_mofo, 0 as dta_bulk, 0 as dta_res ,0 as CONVERSA'
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;

  { if (nometabela = 'LOTE') then
    begin
    Origem := TADODataSet.Create(nil);
    try
    Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
    diretorio, '', Origem);
    except
    exit;
    end;
    // Origem.Fields.Clear;
    tret := false;
    try
    ofield_def := Origem.FieldDefs.Find('CONVERSA');
    except
    tret := true;
    end;

    if not tret then
    exit;


    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
    ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
    + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
    + '  table_cmt, field_next, field_step) ' +
    ' VALUES        (''CONVERSA'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');


    if not DirectoryExists(diretoriomapeado) then
    begin
    ShowMessage
    ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
    exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
    diretoriomapeado) then
    exit;
    str := 'INSERT INTO ' + nometabela +
    ' (id, setor, prod, safra, lote, u_benef, dta_ent, dta_aprove, natura, benef, transp, '
    + 'apronte, fecha, quant_fr, quant_pa, quant_ri,' +
    ' kg_faz, kg_ent, aprove, desaprove, bom, b_rateio, b_venda, tipoprod,' +
    ' peq, po, mofo, dta_catag, dta_mofo,dta_bulk,dta_res,CONVERSA ) ' +
    ' SELECT id, setor, prod, safra, lote, u_benef, dta_ent, dta_aprove, natura, benef, transp, ' +
    'apronte, fecha, quant_fr, quant_pa, quant_ri,'
    + '  kg_faz, kg_ent, aprove, desaprove, bom, b_rateio, b_venda, tipoprod , '+
    ' peq, po, mofo, dta_catag, dta_mofo, dta_bulk, dta_res, 0 as CONVERSA '
    + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    end;

  }

  if (nometabela = 'PRODUTO') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('VLR_PA');
    except
      tret := false;
    end;

    if not tret then
      exit;

    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_NAME = ''KG_FAZ'' WHERE FIELD_NAME = ''VQUANT_FR'' ');
    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_NAME = ''KG_ENT'' WHERE FIELD_NAME = ''VQUANT_PA'' ');

    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_NAME = ''APROVE'' WHERE FIELD_NAME = ''VLR_FR'' ');
    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_NAME = ''DESAPROVE'' WHERE FIELD_NAME = ''VLR_PA'' ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''TIPOPROD'', ''N'', 6, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''BOM'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''PEQ'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''PO'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''MOFO'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''DTA_ENT'', ''D'', 8, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''DTA_APROVE'', ''D'', 8, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''DTA_CATAG'', ''D'', 8, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''DTA_MOFO'', ''D'', 8, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''DTA_BULK'', ''D'', 8, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');
    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''DTA_RES'', ''D'', 8, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' (id, setor, gleba, qua, safra, lote, prod, tipo, datae, nquant, quant, quant_fr, quant_pa, quant_ri,'
      + ' kg_faz, kg_ent, aprove, desaprove, datap, codparc, ncontra,' +
      ' tipoprod, bom, peq, po, mofo, dta_ent, dta_aprove, dta_catag, dta_mofo,dta_bulk,dta_res )'
      + ' SELECT  id, setor, gleba, qua, safra, lote, prod, tipo, datae, nquant, quant, quant_fr, quant_pa, quant_ri,'
      + ' vquant_fr, vquant_pa, vlr_fr, vlr_pa, datap, codparc, ncontra, ' +
      ' 0 as tipoprod, 0 as bom, 0 as peq, 0 as po,0 as mofo, 0 as dta_ent, 0 as dta_aprove, 0 as dta_catag, 0 as dta_mofo, 0 as dta_bulk, 0 as dta_res '
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;

  if (uppercase(nometabela) = 'CLASSMAT') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := false;
    try
      ofield_def := Origem.FieldDefs.Find('ICODSER');
    except
      tret := true;
    end;

    if not tret then
      exit; // nao existe muda_int

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''ICODSER'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    // ' VALUES        (''ICODSER'', ''N'', 6, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    if str_altera_fields.Count = 0 then
      exit;

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;

    str := 'INSERT INTO CLASSMAT (  id, cod, nome_mat, nome_cont, ' +
      '  ICODSER     ) ' + ' SELECT    id, cod, nome_mat, nome_cont,' +
      ' 0.0 as ICODSER  ' + ' FROM            R_CLASSMAT ';

    GenericoAdoEdite(str, dmadofinan.PATH_CAMPO);

    exit;
  end;

  result := false;
  str_altera_fields := TStringList.Create;

  if (uppercase(nometabela) = 'LOTE') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := false;
    try
      ofield_def := Origem.FieldDefs.Find('TIPOPROD');
    except
      tret := true;
    end;

    if not tret then
      exit; // nao existe muda_int

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''TIPOPROD'', ''N'', 6, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    if str_altera_fields.Count = 0 then
      exit;

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;

    str := 'INSERT INTO LOTE (  id, setor, prod, safra, lote, u_benef, dataini, datafim, '
      + 'natura, benef, transp, apronte, fecha, quant_fr, quant_pa, quant_ri, vquant_fr,'
      + ' vquant_pa, vlr_fr, vlr_pa, vlr_ri, b_rateio, b_venda,                                 '
      + ' TIPOPROD      ) ' + ' SELECT ' +
      'id, setor, prod, safra, lote, u_benef, dataini, datafim, ' +
      'natura, benef, transp, apronte, fecha, quant_fr, quant_pa, quant_ri, vquant_fr,'
      + ' vquant_pa, vlr_fr, vlr_pa, vlr_ri, b_rateio, b_venda,' +
      ' 0 as TIPOPROD  ' + ' FROM            R_LOTE ';

    GenericoAdoEdite(str, dmadofinan.PATH_CAMPO);

    exit;
  end;

  if (uppercase(nometabela) = 'SEGUE') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := false;
    try
      ofield_def := Origem.FieldDefs.Find('TIPOPROD');
    except
      tret := true;
    end;

    if not tret then
      exit; // nao existe muda_int

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''TIPOPROD'', ''N'', 6, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    if str_altera_fields.Count = 0 then
      exit;

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;

    str := 'INSERT INTO SEGUE (  id, safra, lote, prod, setor, data, quant, scs, '
      + ' TIPOPROD      ) ' + ' SELECT ' +
      'id, safra, lote, prod, setor, data, quant, scs,' +
      ' INT(SCS) as TIPOPROD  ' + ' FROM            R_SEGUE ';

    GenericoAdoEdite(str, dmadofinan.PATH_CAMPO);

    exit;
  end;

  {
    id, safra, lote, prod, setor, data, quant, scs
  }

  if (uppercase(nometabela) = 'PLANTIO') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := false;
    try
      ofield_def := Origem.FieldDefs.Find('NEW_VARIED');
    except
      tret := true;
    end;

    if not tret then
      exit; // nao existe muda_int

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''NEW_VARIED'', ''N'', 6, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    if str_altera_fields.Count = 0 then
      exit;

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;

    str := 'INSERT INTO plantio (  id, qua, cultura, variedade, cavalo, data_plant, dcavalo, quant, data, tipomov, hist, setor, '
      + '  NEW_VARIED     ) ' +
      ' SELECT    id, qua, cultura, variedade, cavalo, data_plant, dcavalo, quant, data, tipomov, hist, setor,'
      + ' 0 as New_varied  ' + ' FROM            R_plantio ';

    GenericoAdoEdite(str, dmadofinan.PATH_CAMPO);
    exit;
  end;

  if (uppercase(nometabela) = 'VARIED') then
  begin

    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := false;
    try
      ofield_def := Origem.FieldDefs.Find('COR');
    except
      tret := true;
    end;

    if tret = false then
      exit; // nao existe muda_int

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''COR'', ''N'', 9, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''ESTILO'', ''N'', 9, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''CORFUNDO'', ''N'', 9, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''CORFRENTE'', ''N'', 9, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;

    str := 'INSERT INTO VARIED ( id, cod, DESCRI, cultura, ciclo_vida, unid, inicio_pro, prod_ha, prod_plant, stand, clonal, '
      + '  CODNOVO,DESCR ,COR,ESTILO,CORFUNDO,CORFRENTE    ) ' +
      ' SELECT   id, cod, DESCRI, cultura, ciclo_vida, unid, inicio_pro, prod_ha, prod_plant, stand, clonal, '
      + '  CODNOVO,DESCR ,0 as COR,0 as ESTILO,0 as CORFUNDO,0 as CORFRENTE ' +
      ' FROM            R_VARIED ';

    GenericoAdoEdite(str, dmadofinan.PATH_CAMPO);
    exit;

  end;
  /// ///////////////////////////////////////
  if (nometabela = 'CLTREAJ') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := false;
    try
      ofield_def := Origem.FieldDefs.Find('PERCCONF');
    except
      tret := true;
    end;

    if not tret then
      exit; // nao existe muda_int

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''VLRSALBASE'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''VLRCONF'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''DATACONF'', ''D'', 8, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''PERCCONF'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''VLRSALMIN'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_DEC = 8 WHERE FIELD_NAME = ''REAJ'' ');

    if str_altera_fields.Count = 0 then
      exit;

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;

    str := 'INSERT INTO cltreaj ( id, data, trab, reaj,VLRSALBASE,VLRCONF,DATACONF,PERCCONF,VLRSALMIN ) '
      + ' SELECT  id, data, trab, reaj,' +
      ' 0 as vlrsalbase, 0 as vlrconf, 0 as dataconf,0 as percconf,0 as vlrsalmin  '
      + ' FROM            R_CLTREAJ ';

    GenericoAdoEdite(str, dmadofinan.PATH_ESCRITOR);
    exit;
  end;

  { if (nometabela = 'CLTREAJ') then
    begin
    Origem := TADODataSet.Create(nil);
    try
    Origem := DevolveQuery('Select * from ' + nometabela +
    ' where id = null', diretorio, '', Origem);
    except
    exit;
    end;
    // Origem.Fields.Clear;
    tret := false;
    try
    ofield_def := Origem.FieldDefs.Find('VLRSALMIN');
    except
    tret := true;
    end;

    if not tret then  exit;// nao existe muda_int

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
    ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'+
    ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'+
    '  table_cmt, field_next, field_step) '+
    ' VALUES        (''VLRSALMIN'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');





    if str_altera_fields.Count = 0 then
    exit;


    if not DirectoryExists(diretoriomapeado) then
    begin
    ShowMessage
    ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
    exit;
    end;








    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
    diretoriomapeado) then
    exit;

    str := 'INSERT INTO cltreaj ( id, data, trab, reaj,VLRSALBASE,VLRCONF,DATACONF,PERCCONF,VLRSALMIN ) '
    + ' SELECT  id, data, trab, reaj,'+
    ' 0 as vlrsalbase, 0 as vlrconf, 0 as dataconf,0 as percconf,0 as vlrsalmin  '+
    ' FROM            R_CLTREAJ ';

    GenericoAdoEdite(str, dmadofinan.PATH_ESCRITOR);
    exit;
    end;


  }

  if (nometabela = 'CLTCAD') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    { ofield_def := Origem.FieldDefs.Find('GRAUINSTRU');
      tret := false;
      if (ofield_def.Size = 3) then
      tret := true;
      if tret then
      str_altera_fields.Add('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_LEN = 2 WHERE FIELD_NAME = ''NUM_MOD'' ');
    }
    tret := false;
    try
      ofield_def := Origem.FieldDefs.Find('GRAUINST');
    except
      tret := true;
    end;

    if tret then // nao existe muda_int
      str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
        ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
        + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
        + '  table_cmt, field_next, field_step) ' +
        ' VALUES        (''GRAUINST'', ''C'', 2, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    if str_altera_fields.Count = 0 then
      exit;

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;

    str := 'INSERT INTO cltcad (id, codcad, nomecad, glecad, setor, sexo, nasc, cod_admi, carttrab, serie, cartident, admi, demi, prazo, salbase, opcao, avulso, depend, inscpis, cta_fgts, ult_atual,'
      + ' cbo, categoria, vlrfgts, dtafgts, mensalista, tipodemi, aviso, salresc, banco1, conta1, agencia1, bcoagcc, banco_ok, cpf, numero, mae, pai, conjuge, emicid, emictrab,'
      + ' emipis, estcivil, cor, ncidade, nuf, titeleitor, reserv, reserv_cat, tpsangue, end_rua, end_cid, end_uf, end_cep, defic, tpdefic, aprendiz, tpmov, irdepend,'
      + ' dtaaviso,GRAUINST) ' +
      ' SELECT  id, codcad, nomecad, glecad, setor, sexo, nasc, cod_admi, carttrab, serie, cartident, admi, demi, prazo, salbase, opcao, avulso, depend, inscpis, cta_fgts, ult_atual,'
      + '  cbo, categoria, vlrfgts, dtafgts, mensalista, tipodemi, aviso, salresc, banco1, conta1, agencia1, bcoagcc, banco_ok, cpf, numero, mae, pai, conjuge, emicid, emictrab,'
      + ' emipis, estcivil, cor, ncidade, nuf, titeleitor, reserv, reserv_cat, tpsangue, end_rua, end_cid, end_uf, end_cep, defic, tpdefic, aprendiz, tpmov, irdepend,'
      + ' dtaaviso, ''  '' as grauinst ' + ' FROM            R_CLTCAD ';

    GenericoAdoEdite(str, dmadofinan.PATH_ESCRITOR);
  end;

  if (nometabela = 'CTACENTR') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    ofield_def := Origem.FieldDefs.Find('NUM_MOD');
    tret := false;
    if (ofield_def.Size = 3) then
      tret := true;
    if tret then
      str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
        ' SET FIELD_LEN = 2 WHERE FIELD_NAME = ''NUM_MOD'' ');

    tret := false;
    try
      ofield_def := Origem.FieldDefs.Find('MUDA_INT');
    except
      tret := true;
    end;

    if tret then // nao existe muda_int
      str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
        ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
        + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
        + '  table_cmt, field_next, field_step) ' +
        ' VALUES        (''MUDA_INT'', ''B'', 1, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    if str_altera_fields.Count = 0 then
      exit;

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    if tret then // não existe muda_int
      str := 'INSERT INTO ctacentr (id, data, doc, setor, gleba, num_mod, codser, perc, valor, tipomov, quant, codmat, mov_id, quadra, dbcr, historico, icodser, muda_int) '
        + ' SELECT        id, data, doc, setor, gleba, substr(num_mod, 1, 2) AS Expr1, codser, perc, valor, tipomov, quant, codmat, mov_id, quadra, dbcr, historico, icodser, 0 as muda_int'
        + ' FROM            R_ctacentr '

    else

      str := 'INSERT INTO ctacentr (id, data, doc, setor, gleba, num_mod, codser, perc, valor, tipomov, quant, codmat, mov_id, quadra, dbcr, historico, icodser, muda_int) '
        + ' SELECT        id, data, doc, setor, gleba, substr(num_mod, 1, 2) AS Expr1, codser, perc, valor, tipomov, quant, codmat, mov_id, quadra, dbcr, historico, icodser, muda_int'
        + ' FROM            R_ctacentr ';

    GenericoAdoEdite(str, dmadofinan.PATH_ESCRITOR);
  end;
  if (nometabela = 'MOV_FIN') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    ofield_def := Origem.FieldDefs.Find('OBS');
    tret := false;
    if (ofield_def.Size = 20) then
      tret := true;
    if tret then
      str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
        ' SET FIELD_LEN = 40 WHERE FIELD_NAME = ''OBS'' ');

    tret := false;
    try
      ofield_def := Origem.FieldDefs.Find('MUDA_INT');
    except
      tret := true;
    end;

    if tret then // nao existe muda_int
      str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
        ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
        + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
        + '  table_cmt, field_next, field_step) ' +
        ' VALUES        (''MUDA_INT'', ''B'', 1, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    if str_altera_fields.Count = 0 then
      exit;

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;

    if tret then
      str := 'INSERT INTO MOV_FIN (id, data, valor, debito, credito, tipo, tp_fin, tp_ok, doc, hist, tipo_doc, forn, venc, '
        + 'doc_dupl, nhist, doc_fisc, emissor, data_emi, obs, mov_id, outro_id, serienf,'
        + ' basecalc, isento, outros, icms, livro, codigof, muda_int )' +
        ' SELECT  id, data, valor, debito, credito, tipo, tp_fin, tp_ok, doc, hist, tipo_doc, forn, venc, '
        + 'doc_dupl, nhist, doc_fisc, emissor, data_emi, obs, mov_id, outro_id, serienf,'
        + ' basecalc, isento, outros, icms, livro, codigof, 0 as muda_int ' +
        ' FROM            R_MOV_FIN '
    else

      str := 'INSERT INTO MOV_FIN (id, data, valor, debito, credito, tipo, tp_fin, tp_ok, doc, hist, tipo_doc, forn, venc, '
        + 'doc_dupl, nhist, doc_fisc, emissor, data_emi, obs, mov_id, outro_id, serienf,'
        + ' basecalc, isento, outros, icms, livro, codigof, muda_int )' +
        ' SELECT  id, data, valor, debito, credito, tipo, tp_fin, tp_ok, doc, hist, tipo_doc, forn, venc, '
        + 'doc_dupl, nhist, doc_fisc, emissor, data_emi, obs, mov_id, outro_id, serienf,'
        + ' basecalc, isento, outros, icms, livro, codigof, muda_int ' +
        ' FROM            R_MOV_FIN ';

    GenericoAdoEdite(str, dmadofinan.PATH_ESCRITOR);
  end;
  if (nometabela = 'RATEIODB') or (nometabela = 'RATEIOCR') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    ofield_def := Origem.FieldDefs.Find('NUM_MOD');
    tret := false;
    if (ofield_def.Size = 3) then
      tret := true;
    if not tret then
      exit;

    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_LEN = 2 WHERE FIELD_NAME = ''NUM_MOD'' ');
    str_altera_fields.ADD('UPDATE ' + 'STR' + nometabela +
      ' SET FIELD_LEN = 2 WHERE FIELD_NAME = ''NUM_MOD_CR'' ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' (id, rat_id, data, prod, doc, hist, setor, centro,' +
      ' tipo, num_mod, codser, icodser, quant, valor, baserat, parc, setor_cre, centro_cre,'
      + ' num_mod_cr, codser_cre, lote,quant_fr, vlr_fr, baserat_fr, quant_pa, vlr_pa, baserat_pa )'
      + ' SELECT  id, rat_id, data, prod, doc, hist, setor, centro,' +
      ' tipo, substr(num_mod,1,2), codser, icodser, quant, valor, baserat, parc, setor_cre, centro_cre,'
      + ' substr(num_mod_cr,1,2), codser_cre, lote,quant_fr, vlr_fr, baserat_fr, quant_pa, vlr_pa, baserat_pa '
      + ' FROM            ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;
  if (nometabela = 'NOVACLTFOLHA') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := false;
    // Origem.Active := false;
    try
      ofield_def := Origem.FieldDefs.Find('FALTAS');
      if ofield_def = nil then
        tret := true;
      // ofield := Origem.Fields.FindField('LOTE');
    except
      tret := true;
    end;

    if not tret then
      exit;

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''FALTAS'', ''N'', 6, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    // .f. = 0
    // '  (FIELD_NAME,FIELD_TYPE) VALUES (''FALTAS'',''I'') ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' ( id, data, setor, centro, quadra, trab, tipo, num_mod, codser, quant, salario, vlr_hxs,'
      + ' vlr_hxa, vlr_hxn, fgts, salfam, inss, ferias, decimo, fgts_fe, fgts_dec, educ, terc,'
      + '  educ_fe, educ_dec, multa_fgts, hx, hxs, hxa, hxn, hefetiva, ponto, irfonte, gratif,FALTAS )'
      + ' SELECT id, data, setor, centro, quadra, trab, tipo, num_mod, codser, quant, salario, vlr_hxs,'
      + ' vlr_hxa, vlr_hxn, fgts, salfam, inss, ferias, decimo, fgts_fe, fgts_dec, educ, terc,'
      + '  educ_fe, educ_dec, multa_fgts, hx, hxs, hxa, hxn, hefetiva, ponto, irfonte, gratif,0 as faltas '
      + ' FROM    ' + 'R_' + nometabela;
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;
  if (nometabela = 'CLTDECIM') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    // Origem.Fields.Clear;
    tret := false;
    // Origem.Active := false;
    try
      ofield_def := Origem.FieldDefs.Find('OBS');
      if ofield_def = nil then
        tret := true;
      // ofield := Origem.Fields.FindField('LOTE');
    except
      tret := true;
    end;

    if not tret then
      exit;

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''IRFONTE'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''ADIANT'', ''N'', 19, 4, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''OBS'', ''C'', 60, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''NPER_DEC'', ''N'', 6, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');
    // .f. = 0
    // '  (FIELD_NAME,FIELD_TYPE) VALUES (''FALTAS'',''I'') ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' ( id, data, tipo, tipo2, cod, centro, aquis_ini, aquis_fim, salbase, media, dias, vlr, inss, vlrbase, educ, terc, fgts,irfonte,adiant,obs,NPER_DEC)'
      + ' SELECT  id, data, tipo, tipo2, cod, centro, aquis_ini, aquis_fim, salbase, media, dias, vlr, inss, vlrbase, educ, terc, fgts,0 as irfonte ,0 as adiant,'''' as obs, 0 as nperc_dec  '
      + ' FROM    ' + 'R_' + nometabela;
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;

  if (nometabela = 'RESCISAO') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      // se não existe será criado em frescisaonovo....
      if not FileExists(dmadofinan.UD_MAPCLIENTE + '\DADOS\' + 'RESCISAO.DBF')
      then
        exit;

      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := false;
    try
      ofield_def := Origem.FieldDefs.Find('CENTRO');
      if ofield_def = nil then
        tret := true;
    except
      tret := true;
    end;

    if not tret then
      exit;

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''CENTRO'', ''C'', 4, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    { str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'+
      ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'+
      '  table_cmt, field_next, field_step) '+
      ' VALUES        (''MMDECAVIZ'', ''N'', 5, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');
    }                                         // .f. = 0
    // '  (FIELD_NAME,FIELD_TYPE) VALUES (''FALTAS'',''I'') ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' ( id, outro_id, trab, nome, setor, tipodemi, tpdemi_str, salmed, salmed_dec, salmed_fer, salmed_pro, sdosalresc, salario, adiant_sdo, fgts_sdo, salfam_sdo,'
      + ' inss_sdo, terc_sdo, decimo, totdecimo, inss_dec, terc_dec, fgts_dec, adiant_dec, inss06, fgts07, fgts11, ferias, feriasprop, feriasterc, avisoindz, fgts_avndz,'
      + ' avisodec, fgts_avdec, multafgts, fgtsmesant, avndzferia, avndzfeter, aviso, anosindz, admi, demi, aquis_ini, aquis_fim, gratif, dias, adiant, salfam, horas, vlrhoras,'
      + ' domingos, vlrdomingo, mmferiaspr, nperdec, aviso_mese, vl_inden, isind, nfilhos, diasdemi, irfonte, salmesant,mmfeaviz,mmdecaviz ,centro)'
      + ' SELECT   id, outro_id, trab, nome, setor, tipodemi, tpdemi_str, salmed, salmed_dec, salmed_fer, salmed_pro, sdosalresc, salario, adiant_sdo, fgts_sdo, salfam_sdo,'
      + ' inss_sdo, terc_sdo, decimo, totdecimo, inss_dec, terc_dec, fgts_dec, adiant_dec, inss06, fgts07, fgts11, ferias, feriasprop, feriasterc, avisoindz, fgts_avndz,'
      + ' avisodec, fgts_avdec, multafgts, fgtsmesant, avndzferia, avndzfeter, aviso, anosindz, admi, demi, aquis_ini, aquis_fim, gratif, dias, adiant, salfam, horas, vlrhoras,'
      + ' domingos, vlrdomingo, mmferiaspr, nperdec, aviso_mese, vl_inden, isind, nfilhos, diasdemi, irfonte, salmesant,mmfeaviz,mmdecaviz,'''' as centro  '
      + ' FROM    ' + 'R_' + nometabela;
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;





  // id, rat_id, data, prod, doc, hist, setor, centro, tipo, num_mod, codser, icodser, quant, valor, baserat, parc, setor_cre, centro_cre, num_mod_cr, codser_cre, lote,
  // quant_fr, vlr_fr, baserat_fr, quant_pa, vlr_pa, baserat_pa

end;

function Altera_Tabelas_MudaCodigo(nometabela, diretorio, diretoriomapeado
  : string): Boolean;
var
  Origem: TADODataSet;
  i: integer;
  tret: Boolean;
  max_id: integer;
  str: string;
  ofield_def: TFieldDef;
  ofield: TField;
  str_altera_fields: TStrings;
begin

  result := false;
  str_altera_fields := TStringList.Create;
  if (nometabela = 'PRODUTO') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := false;
    try
      ofield_def := Origem.FieldDefs.Find('CODVELHO');
      if ofield_def = nil then
        tret := true;
    except
      tret := true;
    end;

    if not tret then
      exit;

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''CODVELHO'', ''C'', 3, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    // .f. = 0
    // '  (FIELD_NAME,FIELD_TYPE) VALUES (''FALTAS'',''I'') ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    { str := 'INSERT INTO ' + nometabela +
      ' (   id, setor, gleba, qua, safra, lote, prod, tipo, datae, nquant, quant, quant_fr, quant_pa, quant_ri,'
      + 'vquant_fr, vquant_pa, vlr_fr, vlr_pa, datap, codparc, ncontra,codvelho  )'
      + ' SELECT  id, setor, gleba, qua, safra, lote, prod, tipo, datae, nquant, quant, quant_fr, quant_pa, quant_ri,'
      + 'vquant_fr, vquant_pa, vlr_fr, vlr_pa, datap, codparc, ncontra,qua as codvelho '
      + ' FROM    ' + 'R_' + nometabela; }

    str := 'INSERT INTO ' + nometabela +
      ' ( id, setor, gleba, qua, safra, lote, prod, tipo, datae, nquant, quant, quant_fr, '
      + 'quant_pa, quant_ri, kg_faz, kg_ent, aprove, desaprove, datap, codparc, ncontra,'
      + ' tipoprod, bom, peq, po, mofo, dta_ent, dta_aprove, ' +
      '   dta_catag, dta_mofo, dta_bulk, dta_res, CODVELHO )' +
      ' SELECT id, setor, gleba, qua, safra, lote, prod, tipo, datae, nquant, quant, quant_fr, '
      + 'quant_pa, quant_ri, kg_faz, kg_ent, aprove, desaprove, datap, codparc, ncontra,'
      + ' tipoprod, bom, peq, po, mofo, dta_ent, dta_aprove, ' +
      '   dta_catag, dta_mofo, dta_bulk, dta_res,qua as  CODVELHO' + ' FROM    '
      + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;
  if (nometabela = 'QUADRAS') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := false;
    try
      ofield_def := Origem.FieldDefs.Find('CODVELHO');
      if ofield_def = nil then
        tret := true;
    except
      tret := true;
    end;

    if not tret then
      exit;

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''CODVELHO'', ''C'', 3, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    // .f. = 0
    // '  (FIELD_NAME,FIELD_TYPE) VALUES (''FALTAS'',''I'') ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;

    str := 'INSERT INTO ' + nometabela +
      '(id, qua, DESCRI, inicio, fim, gleba, glebaant, glebapos, setor ,codvelho)'
      + ' SELECT id, qua, DESCRI, inicio, fim, gleba, glebaant, glebapos, setor, '
      + ' qua as  CODVELHO' + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;

  if (nometabela = 'NOVACLTFOLHA') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := false;
    try
      ofield_def := Origem.FieldDefs.Find('CODVELHO');
      if ofield_def = nil then
        tret := true;
    except
      tret := true;
    end;

    if not tret then
      exit;

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''CODVELHO'', ''C'', 3, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    // .f. = 0
    // '  (FIELD_NAME,FIELD_TYPE) VALUES (''FALTAS'',''I'') ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' (     id, data, setor, centro, quadra, trab, tipo, num_mod, codser, quant, salario, vlr_hxs, vlr_hxa, vlr_hxn, fgts, salfam, inss,'
      + ' ferias, decimo, fgts_fe, fgts_dec, educ, terc, educ_fe, educ_dec, multa_fgts, hx, hxs,'
      + ' hxa, hxn, hefetiva, ponto, irfonte, gratif, faltas,codvelho ) ' +
      ' SELECT     id, data, setor, centro, quadra, trab, tipo, num_mod, codser, quant, salario, vlr_hxs, vlr_hxa, vlr_hxn, fgts, salfam, inss,'
      + ' ferias, decimo, fgts_fe, fgts_dec, educ, terc, educ_fe, educ_dec, multa_fgts, hx, hxs,'
      + ' hxa, hxn, hefetiva, ponto, irfonte, gratif, faltas,quadra as codvelho  '
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;

  if (nometabela = 'MOVEST') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := false;
    try
      ofield_def := Origem.FieldDefs.Find('CODVELHO');
      if ofield_def = nil then
        tret := true;
    except
      tret := true;
    end;

    if not tret then
      exit;

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''CODVELHO'', ''C'', 3, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    // .f. = 0
    // '  (FIELD_NAME,FIELD_TYPE) VALUES (''FALTAS'',''I'') ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' (id, data, cod, tipo, quant, punit, deposito, forn, setor, gleba, quadra, valor, doc,'
      + ' datac, tipo2, codser, tipo_cat, prod, num_mod, centro, obs, mov_id, quant_pa,'
      + '               quant_fr, vlr_pa, vlr_fr, muda_int, numero,CODVELHO ) '
      + ' SELECT id, data, cod, tipo, quant, punit, deposito, forn, setor, gleba, quadra, valor, doc,'
      + ' datac, tipo2, codser, tipo_cat, prod, num_mod, centro, obs, mov_id, quant_pa,'
      + '               quant_fr, vlr_pa, vlr_fr, muda_int, numero,QUADRA as CODVELHO  '
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;

  if (nometabela = 'CTACENTR') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := false;
    try
      ofield_def := Origem.FieldDefs.Find('CODVELHO');
      if ofield_def = nil then
        tret := true;
    except
      tret := true;
    end;

    if not tret then
      exit;

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''CODVELHO'', ''C'', 3, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    // .f. = 0
    // '  (FIELD_NAME,FIELD_TYPE) VALUES (''FALTAS'',''I'') ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' (id, data, doc, setor, gleba, num_mod, codser, perc, valor, tipomov, quant, '
      + 'codmat, mov_id, quadra, dbcr, historico, icodser, muda_int,CODVELHO ) '
      + ' SELECT id, data, doc, setor, gleba, num_mod, codser, perc, valor, tipomov, quant, '
      + 'codmat, mov_id, quadra, dbcr, historico, icodser, muda_int,QUADRA AS CODVELHO  '
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;

  if (nometabela = 'PLANTIO') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := false;
    try
      ofield_def := Origem.FieldDefs.Find('CODVELHO');
      if ofield_def = nil then
        tret := true;
    except
      tret := true;
    end;

    if not tret then
      exit;

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''CODVELHO'', ''C'', 3, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    // .f. = 0
    // '  (FIELD_NAME,FIELD_TYPE) VALUES (''FALTAS'',''I'') ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' ( id, qua, cultura, variedade, cavalo, data_plant, dcavalo, quant, data, tipomov, hist, setor, new_varied,'
      + ' CODVELHO ) ' +
      ' SELECT  id, qua, cultura, variedade, cavalo, data_plant, dcavalo, quant, data, tipomov, hist, setor,new_varied,qua as codvelho '
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;

  if (nometabela = 'CLTPONTO') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := false;
    try
      ofield_def := Origem.FieldDefs.Find('CODVELHO');
      if ofield_def = nil then
        tret := true;
    except
      tret := true;
    end;

    if not tret then
      exit;

    str_altera_fields.ADD('INSERT INTO ' + 'STR' + nometabela +
      ' (field_name, field_type, field_len, field_dec, field_null,field_nocp, field_defa,'
      + ' field_rule, field_err, table_rule, table_err, table_name, ins_trig, upd_trig, del_trig,'
      + '  table_cmt, field_next, field_step) ' +
      ' VALUES        (''CODVELHO'', ''C'', 3, 0, 1,0,'''','''','''','''','''','''','''','''','''','''',0,0) ');

    // .f. = 0
    // '  (FIELD_NAME,FIELD_TYPE) VALUES (''FALTAS'',''I'') ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada(nometabela, str_altera_fields, diretorio,
      diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' (id, data, setor, fazmov, trab, tipomov, num_mod, codser, quant, semana, valor, bl, ok,'
      + ' diaria, dia1, dia2, dia3, dia4, dia5, dia6, dia7, dta_ini, dta_fim, obs, noturno, nreg, CODVElHO )'
      + ' SELECT id, data, setor, fazmov, trab, tipomov, num_mod, codser, quant, semana, valor, bl, ok,'
      + ' diaria, dia1, dia2, dia3, dia4, dia5, dia6, dia7, dta_ini, dta_fim, obs, noturno, nreg,BL as CODVElHO'
      + ' FROM    ' + 'R_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;

end;

function Altera_Tabelas_DeletaMudaCodigo(nometabela, diretorio, diretoriomapeado
  : string): Boolean;
var
  Origem: TADODataSet;
  i: integer;
  tret: Boolean;
  max_id: integer;
  str: string;
  ofield_def: TFieldDef;
  ofield: TField;
  str_altera_fields: TStrings;
begin

  result := false;
  str_altera_fields := TStringList.Create;
  if (nometabela = 'PRODUTO') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('CODVELHO');
      if ofield_def = nil then
        tret := false;
    except
      tret := false;
    end;

    if not tret then
      exit;

    str_altera_fields.ADD('DELETE FROM ' + 'STR' + nometabela +
      ' WHERE FIELD_NAME = ''CODVELHO'' ');


    // .f. = 0
    // '  (FIELD_NAME,FIELD_TYPE) VALUES (''FALTAS'',''I'') ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada_delete(nometabela, str_altera_fields,
      diretorio, diretoriomapeado) then
      exit;
    { str := 'INSERT INTO ' + nometabela +
      ' (   id, setor, gleba, qua, safra, lote, prod, tipo, datae, nquant, quant, quant_fr, quant_pa, quant_ri,'
      + 'vquant_fr, vquant_pa, vlr_fr, vlr_pa, datap, codparc, ncontra  )' +
      ' SELECT  id, setor, gleba, qua, safra, lote, prod, tipo, datae, nquant, quant, quant_fr, quant_pa, quant_ri,'
      + 'vquant_fr, vquant_pa, vlr_fr, vlr_pa, datap, codparc, ncontra ' +
      ' FROM    ' + 'W_' + nometabela; }

    str := 'INSERT INTO ' + nometabela +
      ' ( id, setor, gleba, qua, safra, lote, prod, tipo, datae, nquant, quant, quant_fr, '
      + 'quant_pa, quant_ri, kg_faz, kg_ent, aprove, desaprove, datap, codparc, ncontra,'
      + ' tipoprod, bom, peq, po, mofo, dta_ent, dta_aprove, ' +
      '   dta_catag, dta_mofo, dta_bulk, dta_res )' +
      ' SELECT id, setor, gleba, qua, safra, lote, prod, tipo, datae, nquant, quant, quant_fr, '
      + 'quant_pa, quant_ri, kg_faz, kg_ent, aprove, desaprove, datap, codparc, ncontra,'
      + ' tipoprod, bom, peq, po, mofo, dta_ent, dta_aprove, ' +
      '   dta_catag, dta_mofo, dta_bulk, dta_res' + ' FROM    ' + 'W_' +
      nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;

  if (nometabela = 'NOVACLTFOLHA') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('CODVELHO');
      if ofield_def = nil then
        tret := false;
    except
      tret := false;
    end;

    if not tret then
      exit;

    str_altera_fields.ADD('DELETE FROM ' + 'STR' + nometabela +
      ' WHERE FIELD_NAME = ''CODVELHO'' ');


    // .f. = 0
    // '  (FIELD_NAME,FIELD_TYPE) VALUES (''FALTAS'',''I'') ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada_delete(nometabela, str_altera_fields,
      diretorio, diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' (     id, data, setor, centro, quadra, trab, tipo, num_mod, codser, quant, salario, vlr_hxs, vlr_hxa, vlr_hxn, fgts, salfam, inss,'
      + ' ferias, decimo, fgts_fe, fgts_dec, educ, terc, educ_fe, educ_dec, multa_fgts, hx, hxs,'
      + ' hxa, hxn, hefetiva, ponto, irfonte, gratif, faltas ) ' +
      ' SELECT     id, data, setor, centro, quadra, trab, tipo, num_mod, codser, quant, salario, vlr_hxs, vlr_hxa, vlr_hxn, fgts, salfam, inss,'
      + ' ferias, decimo, fgts_fe, fgts_dec, educ, terc, educ_fe, educ_dec, multa_fgts, hx, hxs,'
      + ' hxa, hxn, hefetiva, ponto, irfonte, gratif, faltas  ' + ' FROM    ' +
      'W_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;

  if (nometabela = 'MOVEST') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('CODVELHO');
      if ofield_def = nil then
        tret := false;
    except
      tret := false;
    end;

    if not tret then
      exit;
    str_altera_fields.ADD('DELETE FROM ' + 'STR' + nometabela +
      ' WHERE FIELD_NAME = ''CODVELHO'' ');



    // '  (FIELD_NAME,FIELD_TYPE) VALUES (''FALTAS'',''I'') ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada_delete(nometabela, str_altera_fields,
      diretorio, diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' (id, data, cod, tipo, quant, punit, deposito, forn, setor, gleba, quadra, valor, doc,'
      + ' datac, tipo2, codser, tipo_cat, prod, num_mod, centro, obs, mov_id, quant_pa,'
      + '               quant_fr, vlr_pa, vlr_fr, muda_int, numero ) ' +
      ' SELECT id, data, cod, tipo, quant, punit, deposito, forn, setor, gleba, quadra, valor, doc,'
      + ' datac, tipo2, codser, tipo_cat, prod, num_mod, centro, obs, mov_id, quant_pa,'
      + '               quant_fr, vlr_pa, vlr_fr, muda_int, numero  ' +
      ' FROM    ' + 'W_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;

  if (nometabela = 'CTACENTR') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('CODVELHO');
      if ofield_def = nil then
        tret := false;
    except
      tret := false;
    end;

    if not tret then
      exit;

    str_altera_fields.ADD('DELETE FROM ' + 'STR' + nometabela +
      ' WHERE FIELD_NAME = ''CODVELHO'' ');



    // .f. = 0
    // '  (FIELD_NAME,FIELD_TYPE) VALUES (''FALTAS'',''I'') ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada_delete(nometabela, str_altera_fields,
      diretorio, diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' (id, data, doc, setor, gleba, num_mod, codser, perc, valor, tipomov, quant, '
      + 'codmat, mov_id, quadra, dbcr, historico, icodser, muda_int ) ' +
      ' SELECT id, data, doc, setor, gleba, num_mod, codser, perc, valor, tipomov, quant, '
      + 'codmat, mov_id, quadra, dbcr, historico, icodser, muda_int  ' +
      ' FROM    ' + 'W_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;

  if (nometabela = 'PLANTIO') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('CODVELHO');
      if ofield_def = nil then
        tret := false;
    except
      tret := false;
    end;

    if not tret then
      exit;

    str_altera_fields.ADD('DELETE FROM ' + 'STR' + nometabela +
      ' WHERE FIELD_NAME = ''CODVELHO'' ');


    // .f. = 0
    // '  (FIELD_NAME,FIELD_TYPE) VALUES (''FALTAS'',''I'') ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada_delete(nometabela, str_altera_fields,
      diretorio, diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' ( id, qua, cultura, variedade, cavalo, data_plant, dcavalo, quant, data, tipomov, hist, setor,new_varied ) '
      + ' SELECT  id, qua, cultura, variedade, cavalo, data_plant, dcavalo, quant, data, tipomov, hist, setor,new_varied '
      + ' FROM    ' + 'W_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;

  if (nometabela = 'CLTPONTO') then
  begin
    Origem := TADODataSet.Create(nil);
    try
      Origem := DevolveQuery('Select * from ' + nometabela + ' where id = null',
        diretorio, '', Origem);
    except
      exit;
    end;
    tret := true;
    try
      ofield_def := Origem.FieldDefs.Find('CODVELHO');
      if ofield_def = nil then
        tret := false;
    except
      tret := false;
    end;

    if not tret then
      exit;

    str_altera_fields.ADD('DELETE FROM ' + 'STR' + nometabela +
      ' WHERE FIELD_NAME = ''CODVELHO'' ');


    // .f. = 0
    // '  (FIELD_NAME,FIELD_TYPE) VALUES (''FALTAS'',''I'') ');

    if not DirectoryExists(diretoriomapeado) then
    begin
      ShowMessage
        ('Para esta operação Preciso de um Diretorio Mapeado Válido (Alterar estrutura Tabela CTACENTR.DBF)');
      exit;
    end;

    if not CrieAdoTabelaRenomeada_delete(nometabela, str_altera_fields,
      diretorio, diretoriomapeado) then
      exit;
    str := 'INSERT INTO ' + nometabela +
      ' (id, data, setor, fazmov, trab, tipomov, num_mod, codser, quant, semana, valor, bl, ok,'
      + ' diaria, dia1, dia2, dia3, dia4, dia5, dia6, dia7, dta_ini, dta_fim, obs, noturno, nreg )'
      + ' SELECT id, data, setor, fazmov, trab, tipomov, num_mod, codser, quant, semana, valor, bl, ok,'
      + ' diaria, dia1, dia2, dia3, dia4, dia5, dia6, dia7, dta_ini, dta_fim, obs, noturno, nreg'
      + ' FROM    ' + 'W_' + nometabela;

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
  end;

end;

function CrieAdoTabelaRenomeada(nometabela: string; str_altera_fields: TStrings;
  diretorio, diretoriomapeado: string): Boolean; overload;
var
  i: integer;
  str, strtabela, caminho: string;
  AdoCommand: TAdoCommand;
  AdoConnection: TadoConnection;
  tabelatemp: string;
  adostruct: TADODataSet;
  nometabelacdx: string;
  str_extendido: string;
  prefixorenomeado: string;
begin
  prefixorenomeado := 'R_';
  result := false;
  if copy(diretoriomapeado, length(diretoriomapeado) - 1, 1) <> '\' then
    diretoriomapeado := diretoriomapeado + '\';
  caminho := diretoriomapeado;
  adostruct := TADODataSet.Create(nil);

  // faça a conexão
  AdoConnection := TadoConnection.Create(nil);
  AdoConnection.LoginPrompt := false;

  AdoConnection.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
    caminho + ';Collating Sequence=machine';
  AdoConnection.Open();

  // use a tabela
  // copie a estrutura
  // modifique a tabelaestrutura
  // feche as tabelas
  AdoCommand := TAdoCommand.Create(nil);
  AdoCommand.Connection := AdoConnection;
  AdoCommand.CommandType := cmdText;
  str_extendido := '';

  // for i := 0 to str_altera_fields.Count -1  do
  // str_extendido := str_extendido + '[' + str_altera_fields[i] + ']+CHR(13)+CHR(10)+';

  str := 'execscript([USE ' + nometabela + ']+CHR(13)+CHR(10)+' +
    '[COPY STRUCTURE EXTENDED TO ' + 'STR' + nometabela + ']+CHR(13)+CHR(10)+' +
  // str_extendido+
  // '[' + str_altera_fields + ']+CHR(13)+CHR(10)+ ' +
    '[CLOSE TABLES]+CHR(13)+CHR(10) )';

  AdoCommand.CommandText := str;
  try
    try
      AdoCommand.Execute;
      for i := 0 to str_altera_fields.Count - 1 do
      begin
        str_extendido := str_altera_fields[i];
        AdoCommand.CommandText := str_extendido;
        AdoCommand.Execute;
      end;


      // selecione a  estrutura
      // contrua uma "CREATE TABLE BK..." através da funcao CrieTabelaFoxPlus2_SQL

      adostruct := DevolveQuery('SELECT * FROM ' + 'STR' + nometabela,
        diretorio, '', adostruct);
      str := CrieTabelaFoxPlus2_SQL(adostruct, nometabela);
      AdoCommand.CommandText := str;
      AdoCommand.Execute;

      // use a tabela recem criada de formato visualfoxpro e cria uma de formato dbaseIII com o prefixo 'FOX'
      str := 'execscript([CLoSE TABLES ]+CHR(13)+CHR(10)+' + '[USE BK' +
        nometabela + ']+CHR(13)+CHR(10)+' + '[COPY  TO ' + 'FOX' + nometabela +
        ' TYPE FOXPLUS]+CHR(13)+CHR(10)+' + '[CLoSE TABLES ]+CHR(13)+CHR(10))';

      AdoCommand.CommandText := str;
      AdoCommand.Execute;
      nometabela := uppercase(nometabela + '.DBF');

      { str := 'execscript([ ' + 'RENAME ' + caminho + nometabela + ' TO ' +
        caminho + 'R_' + nometabela + ' ]+CHR(13)+CHR(10))';

        AdoCommand.CommandText := str;
        AdoCommand.Execute;
      }

      AdoConnection.Close;
      // delete as tabelas STR+nometabela, BK+nometabela
      // renomei a tabela original para R_+NomeTabela
      //

      if FileExists(caminho + prefixorenomeado + nometabela) then
      begin
        if MessageDlg('Tabela Renomeada já Existe:' + nometabela + '  Deleta?',
          mtConfirmation, [mbOk], 0) = mroK then
        begin
          if not DeleteFile(PWideChar(caminho + prefixorenomeado + nometabela))
          then
          begin
            ShowMessage('Nao Deletei tabela Renomeada');
            exit;
          end;

        end;
      end;
      if not RenameFile(caminho + nometabela, caminho + prefixorenomeado +
        nometabela) then
      begin
        ShowMessage('Nao Pude  Renomear tabela ');
        exit;
      end;
      if not CopyFile(PWideChar(caminho + 'FOX' + nometabela),
        PWideChar(caminho + nometabela), true) then
      begin
        ShowMessage('Nao Pude  copiar tabela fox para nova ');
        exit;
      end;
      if FileExists(caminho + ChangeFileExt(nometabela, '.CDX')) then
        DeleteFile(PWideChar(caminho + ChangeFileExt(nometabela, '.CDX')));

    except
      result := false;
    end;

  finally
    if FileExists(caminho + 'STR' + nometabela) then
      DeleteFile(PWideChar(caminho + 'STR' + nometabela));

    if FileExists(caminho + 'FOX' + nometabela) then
      DeleteFile(PChar(caminho + 'FOX' + nometabela));
    if FileExists(caminho + 'BK' + nometabela) then
      DeleteFile(PChar(caminho + 'BK' + nometabela));

    result := true;

    AdoCommand.Destroy;
  end;

end;

function CrieAdoTabelaRenomeada_delete(nometabela: string;
  str_altera_fields: TStrings; diretorio, diretoriomapeado: string)
  : Boolean; overload;
var
  i: integer;
  str, strtabela, caminho: string;
  AdoCommand: TAdoCommand;
  AdoConnection: TadoConnection;
  tabelatemp: string;
  adostruct: TADODataSet;
  nometabelacdx: string;
  str_extendido: string;
  prefixorenomeado: string;
begin
  prefixorenomeado := 'W_';
  result := false;
  if copy(diretoriomapeado, length(diretoriomapeado) - 1, 1) <> '\' then
    diretoriomapeado := diretoriomapeado + '\';
  caminho := diretoriomapeado;
  adostruct := TADODataSet.Create(nil);

  // faça a conexão
  AdoConnection := TadoConnection.Create(nil);
  AdoConnection.LoginPrompt := false;

  AdoConnection.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
    caminho + ';Collating Sequence=machine';
  AdoConnection.Open();

  // use a tabela
  // copie a estrutura
  // modifique a tabelaestrutura
  // feche as tabelas
  AdoCommand := TAdoCommand.Create(nil);
  AdoCommand.Connection := AdoConnection;
  AdoCommand.CommandType := cmdText;
  str_extendido := '';

  // for i := 0 to str_altera_fields.Count -1  do
  // str_extendido := str_extendido + '[' + str_altera_fields[i] + ']+CHR(13)+CHR(10)+';

  str := 'execscript([USE ' + nometabela + ']+CHR(13)+CHR(10)+' +
    '[COPY STRUCTURE EXTENDED TO ' + 'STR' + nometabela + ']+CHR(13)+CHR(10)+' +
  // str_extendido+
  // '[' + str_altera_fields + ']+CHR(13)+CHR(10)+ ' +
    '[CLOSE TABLES]+CHR(13)+CHR(10) )';

  AdoCommand.CommandText := str;
  try
    try
      AdoCommand.Execute;
      for i := 0 to str_altera_fields.Count - 1 do
      begin
        str_extendido := str_altera_fields[i];
        AdoCommand.CommandText := str_extendido;
        AdoCommand.Execute;
      end;


      // selecione a  estrutura
      // contrua uma "CREATE TABLE BK..." através da funcao CrieTabelaFoxPlus2_SQL

      adostruct := DevolveQuery('SELECT * FROM ' + 'STR' + nometabela,
        diretorio, '', adostruct);
      str := CrieTabelaFoxPlus2_SQL(adostruct, nometabela);
      AdoCommand.CommandText := str;
      AdoCommand.Execute;

      // use a tabela recem criada de formato visualfoxpro e cria uma de formato dbaseIII com o prefixo 'FOX'
      str := 'execscript([CLoSE TABLES ]+CHR(13)+CHR(10)+' + '[USE BK' +
        nometabela + ']+CHR(13)+CHR(10)+' + '[COPY  TO ' + 'FOX' + nometabela +
        ' TYPE FOXPLUS]+CHR(13)+CHR(10)+' + '[CLoSE TABLES ]+CHR(13)+CHR(10))';

      AdoCommand.CommandText := str;
      AdoCommand.Execute;
      nometabela := uppercase(nometabela + '.DBF');

      { str := 'execscript([ ' + 'RENAME ' + caminho + nometabela + ' TO ' +
        caminho + 'R_' + nometabela + ' ]+CHR(13)+CHR(10))';

        AdoCommand.CommandText := str;
        AdoCommand.Execute;
      }

      AdoConnection.Close;
      // delete as tabelas STR+nometabela, BK+nometabela
      // renomei a tabela original para R_+NomeTabela
      //

      if FileExists(caminho + prefixorenomeado + nometabela) then
      begin
        if MessageDlg('Tabela Renomeada já Existe:' + nometabela + '  Deleta?',
          mtConfirmation, [mbOk], 0) = mroK then
        begin
          if not DeleteFile(PWideChar(caminho + prefixorenomeado + nometabela))
          then
          begin
            ShowMessage('Nao Deletei tabela Renomeada');
            exit;
          end;

        end;
      end;
      if not RenameFile(caminho + nometabela, caminho + prefixorenomeado +
        nometabela) then
      begin
        ShowMessage('Nao Pude  Renomear tabela ');
        exit;
      end;
      if not CopyFile(PWideChar(caminho + 'FOX' + nometabela),
        PWideChar(caminho + nometabela), true) then
      begin
        ShowMessage('Nao Pude  copiar tabela fox para nova ');
        exit;
      end;
      if FileExists(caminho + ChangeFileExt(nometabela, '.CDX')) then
        DeleteFile(PWideChar(caminho + ChangeFileExt(nometabela, '.CDX')));

    except
      result := false;
    end;

  finally
    if FileExists(caminho + 'STR' + nometabela) then
      DeleteFile(PWideChar(caminho + 'STR' + nometabela));

    if FileExists(caminho + 'FOX' + nometabela) then
      DeleteFile(PChar(caminho + 'FOX' + nometabela));
    if FileExists(caminho + 'BK' + nometabela) then
      DeleteFile(PChar(caminho + 'BK' + nometabela));

    result := true;

    AdoCommand.Destroy;
  end;

end;

function CrieTabelaSQL(nometabela, diretorio, diretoriomapeado: string;
  adoVirtual: TADODataSet): Boolean;

var
  AdoCommand: TAdoCommand;
  AdoConnection: TadoConnection;
  tabelatemp: string;
  adostruct: TADODataSet;
  nometabelacdx: string;
  str, caminho: string;
begin
  result := false;
  if copy(diretoriomapeado, length(diretoriomapeado) - 1, 1) <> '\' then
    diretoriomapeado := diretoriomapeado + '\';
  caminho := diretoriomapeado;
  adostruct := TADODataSet.Create(nil);

  // faça a conexão
  AdoConnection := TadoConnection.Create(nil);
  AdoConnection.LoginPrompt := false;

  AdoConnection.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
    caminho + ';Collating Sequence=machine';
  AdoConnection.Open();

  // use a tabela
  // copie a estrutura
  // modifique a tabelaestrutura
  // feche as tabelas
  AdoCommand := TAdoCommand.Create(nil);
  AdoCommand.Connection := AdoConnection;
  AdoCommand.CommandType := cmdText;

  result := true;

  // nometabela := uppercase(nometabela + '.DBF');

  try
    try

      str := StrCrieTabela_SQL(adoVirtual, nometabela);
      // GenericoAdoEdite(str, diretorio);
      AdoCommand.CommandText := str;
      AdoCommand.Execute;

      // use a tabela recem criada de formato visualfoxpro e cria uma de formato dbaseIII com o prefixo 'FOX'
      str := 'execscript([CLoSE TABLES ]+CHR(13)+CHR(10)+' + '[USE BK' +
        nometabela + ']+CHR(13)+CHR(10)+' + '[COPY  TO  ' + nometabela +
        ' TYPE FOXPLUS]+CHR(13)+CHR(10)+' + '[CLoSE TABLES ]+CHR(13)+CHR(10))';
      AdoCommand.CommandText := str;
      AdoCommand.Execute;

      // GenericoAdoEdite(str, diretorio);

    except
      result := false;
    end;

  finally
    if FileExists(caminho + 'STR' + nometabela) then
      DeleteFile(PWideChar(caminho + 'STR' + nometabela));

    if FileExists(caminho + 'FOX' + nometabela) then
      DeleteFile(PChar(caminho + 'FOX' + nometabela));
    if FileExists(caminho + 'BK' + nometabela) then
      DeleteFile(PChar(caminho + 'BK' + nometabela));

  end;

end;

{

  /// sem mapeamento...
  function CrieAdoTabelaRenomeadaServidor(nometabela, str_altera_fields,
  diretorio: string): Boolean; overload;
  var
  i: integer;
  str, strtabela, caminho: string;
  AdoCommand: TAdoCommand;
  // AdoConection : TAdoConnection;
  AdoConnection: TadoConnection;
  // oledbconnection : Toledbconnection;
  tabelatemp: string;
  adostruct: TADODataSet;
  begin
  // system.data.
  result := false;
  adostruct := TADODataSet.Create(nil);

  str := 'execscript([USE ' + nometabela + ']+CHR(13)+CHR(10)+' +
  '[COPY STRUCTURE EXTENDED TO ' + 'STR' + nometabela + ']+CHR(13)+CHR(10)+' +
  '[' + str_altera_fields + ']+CHR(13)+CHR(10)+ ' +
  '[CLOSE TABLES]+CHR(13)+CHR(10) )';

  try
  try
  GenericoAdoEdite(str, dmadofinan.PATH_ESCRITOR);
  // selecione a  estrutura
  // contrua uma "CREATE TABLE BK..." através da funcao CrieTabelaFoxPlus2_SQL

  adostruct := DevolveQuery('SELECT * FROM ' + 'STR' + nometabela,
  diretorio, '', adostruct);
  str := CrieTabelaFoxPlus2_SQL(adostruct, nometabela);
  GenericoAdoEdite(str, dmadofinan.PATH_ESCRITOR);
  // AdoCommand.CommandText := str;
  // AdoCommand.Execute;

  // use a tabela recem criada de formato visualfoxpro e cria uma de formato dbaseIII com o prefixo 'FOX'
  str := 'execscript([CLoSE TABLES ]+CHR(13)+CHR(10)+' + '[USE BK' +
  nometabela + ']+CHR(13)+CHR(10)+' + '[COPY  TO ' + 'FOX' + nometabela +
  ' TYPE FOXPLUS]+CHR(13)+CHR(10)+' + '[CLoSE TABLES ]+CHR(13)+CHR(10))';
  GenericoAdoEdite(str, dmadofinan.PATH_ESCRITOR);


  nometabela := uppercase(nometabela + '.DBF');

  str := 'execscript([CLoSE TABLES ]+CHR(13)+CHR(10)+' + '[USE BK' +
  nometabela + ']+CHR(13)+CHR(10)+' + '[COPY  TO ' + 'FOX' + nometabela +
  ' TYPE FOXPLUS]+CHR(13)+CHR(10)+' +
  // '[CLoSE TABLES ]+CHR(13)+CHR(10))';
  '[CLoSE TABLES ]+CHR(13)+CHR(10)+' + '[RENAME TABLE ' + nometabela +
  ' TO R_' + nometabela + ' ]+CHR(13)+CHR(10))';
  GenericoAdoEdite(str, dmadofinan.PATH_ESCRITOR);

  if FileExists(caminho + 'R_' + nometabela) then
  begin
  if MessageDlg('Tabela Renomeada já Existe:' + nometabela +
  '  Deleta?', mtConfirmation, [mbOk], 0) = mroK then
  begin
  if not DeleteFile(PWideChar(caminho + 'R_' + nometabela)) then
  begin
  ShowMessage('Nao Deletei tabela Renomeada');
  exit;
  end;

  end;
  end;
  if not RenameFile(caminho + nometabela, caminho + 'R_' + nometabela) then
  begin
  ShowMessage('Nao Pude  Renomear tabela ');
  exit;
  end;
  if not CopyFile(PWideChar(caminho + 'FOX' + nometabela),
  PWideChar(caminho + nometabela), true) then
  begin
  ShowMessage('Nao Pude  copiar tabela fox para nova ');
  exit;
  end;

  except
  result := false;
  end;

  finally
  if FileExists(caminho + 'STR' + nometabela) then
  DeleteFile(PWideChar(caminho + 'STR' + nometabela));

  if FileExists(caminho + 'FOX' + nometabela) then
  DeleteFile(PChar(caminho + 'FOX' + nometabela));
  if FileExists(caminho + 'BK' + nometabela) then
  DeleteFile(PChar(caminho + 'BK' + nometabela));

  result := true;

  AdoCommand.Destroy;
  end;

  end;
}

// Cria Tabela FoxPlus (comandos SQL) a partir da estrutura de uma Tabela existente
function CrieTabelaFoxPlus2_SQL(adodataset: TADODataSet;
  nometabela: string): string;
var
  str, nome, tipo: string;
  i, Size, precision, scale: integer;
  campo, campos, virgula: string;
begin
  campos := '';
  virgula := ', ';
  while not adodataset.eof do

  begin
    nome := adodataset.fieldbyName('Field_Name').asString;
    tipo := adodataset.fieldbyName('Field_Type').asString;
    Size := adodataset.fieldbyName('Field_Len').asInteger;
    precision := adodataset.fieldbyName('Field_dec').asInteger;
    campo := '';
    campo := trim(nome) + ' ' + trim(tipo);
    if Size > 0 then
    begin
      campo := campo + '(' + inttostr(Size);
      if precision > 0 then
        campo := campo + ',' + inttostr(precision);
      campo := campo + ') ';
    end
    else
      campo := campo + ' ';
    adodataset.next;
    if adodataset.eof then
      virgula := ' ';

    if (campo <> '') then
    begin
      campos := campos + campo + virgula;

    end;

  end;
  result := 'CREATE TABLE BK' + nometabela + ' ( ' + campos + ' )';

end;

function StrCrieTabela_SQL(adodataset: TADODataSet; nometabela: string): string;
var
  str, nome, tipo: string;
  i, Size, precision, scale: integer;
  campo, campos, virgula: string;
begin
  campos := '';
  virgula := ', ';
  for i := 0 to adodataset.FieldDefs.Count - 1 do

  begin
    nome := adodataset.FieldDefs[i].Name;
    if (adodataset.FieldDefs[i].DataType = ftstring) or
      (adodataset.FieldDefs[i].DataType = ftFixedChar) then
    begin
      tipo := 'C';
      Size := adodataset.FieldDefs[i].Size;
      precision := 0;
    end
    else if adodataset.FieldDefs[i].DataType = ftBoolean then
    begin
      tipo := 'L';
      Size := 1;
      precision := 0;
    end
    else if (adodataset.FieldDefs[i].DataType = ftDateTime) or
      (adodataset.FieldDefs[i].DataType = ftDate) then
    begin
      tipo := 'D';
      Size := 8;
      precision := 0;
    end
    else if (adodataset.FieldDefs[i].DataType = ftInteger) or
      (adodataset.FieldDefs[i].DataType = ftSmallInt) then
    begin
      tipo := 'N';
      Size := 6;
      precision := 0;

    end
    else if (adodataset.FieldDefs[i].DataType = ftBCD) then
    begin
      tipo := 'N';
      Size := 20;
      precision := 4;

    end
    else if (adodataset.FieldDefs[i].DataType = ftFloat) then
    begin
      tipo := 'N';
      Size := 20;
      precision := 8;
    end;
    campo := '';
    campo := trim(nome) + ' ' + trim(tipo);
    if Size > 0 then
    begin
      campo := campo + '(' + inttostr(Size);
      if precision > 0 then
        campo := campo + ',' + inttostr(precision);
      campo := campo + ') ';
    end
    else
      campo := campo + ' ';
    adodataset.next;
    if i = (adodataset.FieldDefs.Count - 1) then
      virgula := ' ';

    if (campo <> '') then
    begin
      campos := campos + campo + virgula;

    end;

  end;
  result := 'CREATE TABLE BK' + nometabela + ' ( ' + campos + ' )';

end;

function Crie_Nova_Tabela_DBF(nometabela: string;
  adodataset: TADODataSet): Boolean;
var
  testeado: TADODataSet;
begin
  try
    testeado := TADODataSet.Create(nil);
    DevolveQuery('SELECT * FROM ' + nometabela + ' WHERE ID = null',
      dmadofinan.PATH_TRABALHO, '', testeado);
  except
    CrieTabelaSQL(nometabela, dmadofinan.PATH_TRABALHO, dmadofinan.UD_MAPCLIENTE
      + '\DADOS', adodataset);
  end;

end;










end.

{

  {
  function CrieAdoTabela(nometabela, diretorio: string): Boolean;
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
  if not DeleteFile(PWideChar(diretorio + '\' + nometabela)) then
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

  caminho := dmadofinan.UD_MAPCLIENTE + '\' + 'TRABALHO';
  AdoCommand.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
  caminho + ';';
  AdoCommand.CommandText := str;
  try
  try
  AdoCommand.Execute;

  caminho := caminho + '\';

  CopyFile(PwideChar(caminho + 'FOX' + nometabela),
  PwideChar(diretorio + '\' + nometabela), true);

  except
  result := false;
  end;
  finally
  if FileExists(caminho + 'STR' + nometabela) then
  DeleteFile(PWideChar(caminho + 'STR' + nometabela));

  if FileExists(caminho + 'FOX' + nometabela) then
  DeleteFile(PWideChar(caminho + 'FOX' + nometabela));

  AdoCommand.Destroy;
  end;
  Origem.Destroy;

  end;
}

{
execscript([CREATE CURSOR PONTO (DATAM D, DIA C(2) )]+CHR(13)+CHR(10)+
 [INSERT INTO PONTO (DATAM,DIA) SELECT DATA+1 as datam,DIA2 FROM CLTPONTO WHERE  (DATA > CTOD('01/01/2016') )  and dia2 <> ' '      ]
+CHR(13)+CHR(10)+
 [INSERT INTO PONTO (DATAM,DIA) SELECT DATA as datam,DIA1 FROM CLTPONTO WHERE  (DATA > CTOD('01/01/2016') )  and dia1 <> ' '      ]
+CHR(13)+CHR(10)+
[SELECT * FROM PONTO where dia = 'X ']+CHR(13)+CHR(10)
   )



}
{
execscript([CREATE CURSOR PONTO (DATAM D, DIA C(2),HORAS N(6) )]+CHR(13)+CHR(10)+
 [INSERT INTO PONTO (DATAM,DIA,HORAS) SELECT DATA+1 as datam,DIA2,CLTCODIG.HORAS FROM CLTPONTO,CLTCODIG WHERE
 cltcodig.indcod = cltponto.DIA2 and
(DATA > CTOD('01/01/2016') )  and dia2 <> ' '      ]
+CHR(13)+CHR(10)+
 [INSERT INTO PONTO (DATAM,DIA) SELECT DATA as datam,DIA1 FROM CLTPONTO WHERE  (DATA > CTOD('01/01/2016') )  and dia1 <> ' '      ]
+CHR(13)+CHR(10)+
[INSERT INTO PONTO (DATAM,DIA) SELECT DATA+2 as datam,DIA3 FROM CLTPONTO WHERE  (DATA > CTOD('01/01/2016') )  and dia3 <> ' '      ]
+CHR(13)+CHR(10)+
[INSERT INTO PONTO (DATAM,DIA) SELECT DATA+3 as datam,DIA4 FROM CLTPONTO WHERE  (DATA > CTOD('01/01/2016') )  and dia4 <> ' '      ]
+CHR(13)+CHR(10)+
[INSERT INTO PONTO (DATAM,DIA) SELECT DATA+4 as datam,DIA5 FROM CLTPONTO WHERE  (DATA > CTOD('01/01/2016') )  and dia5 <> ' '      ]
+CHR(13)+CHR(10)+
[INSERT INTO PONTO (DATAM,DIA) SELECT DATA+5 as datam,DIA6 FROM CLTPONTO WHERE  (DATA > CTOD('01/01/2016') )  and dia6 <> ' '      ]
+CHR(13)+CHR(10)+
[SELECT * FROM PONTO ]+CHR(13)+CHR(10)
   );



}
