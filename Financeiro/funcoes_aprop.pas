unit funcoes_aprop;

interface

uses // dbTables,     , Ntable1 funcoesfiltro,
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, ComCtrls, ExtCtrls, Db, DBctrls, DBGrids, funcoes_obj,
  Buttons, mask, Grids, funcoes_check, NumEdit,// dbfuncoes,
  funcoes_prev, // funcoes,
  fPadraoOk, ufuncoes, variants, nTableAdo, ADODB, funcoes_server,
  funcoes_novas, funcoes_conversao, funcoes_parceria;

type
  TRegCentro = Class(TObject)
    Data: TDateTime;
    NUM: string;
    CODSER: String;
    SETOR: string;
    Centro: String;
    Quadra: String;
    Tipo: Integer;
    Historico: string;
    Valor: Currency;
    Quant: Currency;
    ValorCalc: Currency;
    nreg: LongInt;

  end;

  TRegEstoque = Class(TObject)
    Data: TDateTime;
    Item: string;
    Valor: Currency;
    Quant: Currency;
    ValorCalc: Currency;
    DEPOSITO: String;
    // Centro : String;
    nreg: LongInt;
    NUM_mod: string;
    CODSER: String;
    SETOR: string;
    Centro: String;

  end;

  TRegMovFin = Class(TObject)
    Data: TDateTime;
    Conta: string;
    HIST: String;
    Tipo: string; // 'D' ou 'C'
    Valor: Currency;
    DocFisc: string;
    ValorCalc: Currency;
    Obs: string;
    nreg: LongInt;
  end;

  TOBJReg = Class(TObject)
    ListReg: TList;
    regAprop: LongInt;
    Aprop_Est: Integer;
    vlr_Ap, VlrFiltro_Ap: Currency;
  end;

  TOBJFIN_APROP = class(TObject)
    ListObjReg: TList;
    tvalorMestre, tValorFin: Currency;
    // RegFin,RegMestre : LongInt;
    Ent_Sai: Integer;
    Data: TDateTime;
    RegMovFin: TRegMovFin;
  end;

  TMeses = class(TObject)
    dataini: Tdate;
    datafim: Tdate;
  end;

  TobjProd = Class(TObject)
    cod: string;
    Natura: string;
    Unid_bene: string;
    Conversao: double;
    Parceria: double;
    Reinvest: double;
  end;

  TFuncaoGrave = record
    SETOR, Centro, Quadra, NUM, CODSER, anomes, tproduto: string;
    ttipomov, tipoarq, Ent_Sai: Integer;
    Valor, Quant, VLR_CAC: double;
    totarea: double;
    acumulado, Prev: boolean;
  end;

  TAcumProd = Class(TObject)
    Total: array of double;
    // Perc :  array of double;
    Vendas: array of double;
    Valor: array of double;
    Sdo: array of double;
    ograve: TFuncaoGrave;
  end;

  TGerencialRelat = class(TWinControl)
    ListAprop: TStrings;
    ObjFinAprop: TOBJFIN_APROP;
    FrmFinAprop: TCustomFOrm;
    TableProv: TAdoDataSet;
    private
      Function PreencheTabProv: boolean;
      Function NovoPreencheTabProv: boolean; // trabalhar
      procedure FiltroFinanBreve(oPagar, oReceber: TAdoFiltroEspecial;
        tdata1, tdata2: TDateTime);
      procedure rbRelatorioClick(Sender: TObject);

    public
      oFinPagar, oFinReceber: TAdoFiltroEspecial;
      // periodo do relatorio
      Data0Fin, Data1Fin, Data2Fin: Tdate;
      TipoRelatorio: Integer;
      IFinanceiro, IPrevisto, ITrabCLT, ISoTrabCLT, IForaNoLanc, ICoop, IAssoc,
        IGerencial, IEncargos, IEncargosSeparados: boolean;
      NaoPegPrev: boolean;

      CrieReceitaCacau: boolean;
      PrecoMedio: double;

      constructor Create(AOwner: TComponent); override;
      destructor Destroy; override;
      function Execute: boolean;
      procedure AbreRelatorio;
      function AbreGerencialRelatorio: boolean;

      function ExecuteSimples: boolean;

      procedure PrepareTabelaCube;
      Function PrepareCompleto: boolean;
      // trabalha como o CrieTabProvisoria para o relatorio gerencial completo

      Function CrieTabProvisoria: boolean;
      Function CrieTabProvGerencial: boolean; // para o relatorio gerencial
      // Function CrieTabPrevisao:boolean;  // para o relatorio gerencial

      // Previsao
      Function AbrePrevisaoRelatorio: boolean;
      Function CrieTabPrevGerencial: boolean;
      Function PreparePrevCompleto: boolean; //

      Function AbrePrevRealRelatorio: boolean;
      Function CrieTabPrevRealGerencial: boolean;
      function PreparePrevrealCompleto: boolean; // Gerencial

  end;

function Fin_Aprop(DataSet: TDataSet; tdetalhe1: Integer; tdata: TDateTime;
  Ent_Sai: Integer; tvalordet: Currency; oPesquisa: Tpesquisa): TOBJFIN_APROP;
function ErroFin_Aprop(DataSet: TDataSet; Ent_Sai: Integer;
  oPesquisa: Tpesquisa): TOBJFIN_APROP;

function PrecoItemsPrg(NUM_mod, arq, chave, CODSER: string; tdata: Tdate;
  tsetor, tgleba: String): double;

implementation

uses U_dmAdoFinan, FFinAprop, u_DmAdo; // dmtrabalho

function Fin_Aprop(DataSet: TDataSet; tdetalhe1: Integer; tdata: TDateTime;
  Ent_Sai: Integer; tvalordet: Currency; oPesquisa: Tpesquisa): TOBJFIN_APROP;

  function RateieValoresContabil(ObjFin_Aprop: TOBJFIN_APROP): TOBJFIN_APROP;
  var
    objReg: TOBJReg;
    RegCentro: TRegCentro;
    RegEstoque: TRegEstoque;
    RegMovFin: TRegMovFin;
    i, j: Integer;
    base, resto: Currency;
    TotalRateio: Currency;

  begin

    result := ObjFin_Aprop;
    // o valorgeral apropriado é comparado com o mestre para
    // que possamos avaliar se todo o lançamento foi apropriado;
    // Se houver diferença o menor valor servirá de base do rateio,
    // desde que seja um valor maior ou igual ao valor do lançamento no financeiro;
    // if  result.tvalorMestre >= result.GeralAprop then
    // Base := result.tvalorMestre
    // else

    base := result.tvalorMestre;

    if (result.ListObjReg.Count = 0) or (base = 0) then
      begin
        result.Free;
        result := nil;
        exit;
      end;

    // repete o processo para o contabil

    // o valor daquele pagamento em foco em relacao ao valor do lancamento que o originou

    // 1. analise =>avaliacao em relacao aos centros e ao estoque

    // compara os vlrs  apropriados com a parcela de pagamento
    TotalRateio := 0;
    for i := 0 to result.ListObjReg.Count - 1 do
      begin
        objReg := result.ListObjReg[i];
        if (objReg.Aprop_Est = 3) then
          TotalRateio := TotalRateio + objReg.vlr_Ap;
      end;

    if base = result.tValorFin then
      begin // nao 'e necessario ratear;
        for i := 0 to result.ListObjReg.Count - 1 do
          begin
            objReg := result.ListObjReg[i];
            for j := 0 to objReg.ListReg.Count - 1 do
              begin
                if objReg.Aprop_Est = 3 then
                  begin // centros
                    RegMovFin := objReg.ListReg[j];
                    RegMovFin.ValorCalc := RegMovFin.Valor;
                    objReg.ListReg[j] := RegMovFin;
                  end;
              end;
            result.ListObjReg[i] := objReg;
          end;
        exit;
      end;

    // resto := totalRateio;

    resto := ptround((TotalRateio * (result.tValorFin / base)), 2);
    if TotalRateio = base then
      resto := result.tValorFin;

    for i := 0 to result.ListObjReg.Count - 1 do
      begin
        objReg := result.ListObjReg[i];
        for j := 0 to objReg.ListReg.Count - 1 do
          begin
            if objReg.Aprop_Est = 3 then
              begin // centros
                RegMovFin := objReg.ListReg[j];
                RegMovFin.ValorCalc :=
                  ptround((RegMovFin.Valor * (result.tValorFin / base)), 2);
                resto := resto - RegMovFin.ValorCalc;
                objReg.ListReg[j] := RegMovFin;
              end;

          end;
        result.ListObjReg[i] := objReg;
      end;

    if resto <> 0 then
      for i := 0 to result.ListObjReg.Count - 1 do
        begin
          objReg := result.ListObjReg[i];
          for j := 0 to objReg.ListReg.Count - 1 do
            begin
              if objReg.Aprop_Est = 3 then
                begin // centros
                  RegMovFin := objReg.ListReg[j];
                  RegMovFin.ValorCalc := RegMovFin.ValorCalc + resto;
                  resto := 0;
                  objReg.ListReg[j] := RegMovFin;
                end;
              if resto = 0 then
                break;
            end;
          result.ListObjReg[i] := objReg;
          if resto = 0 then
            break;
        end;

  end;

  function RateieValores(ObjFin_Aprop: TOBJFIN_APROP): TOBJFIN_APROP;
  var
    objReg: TOBJReg;
    RegCentro: TRegCentro;
    RegEstoque: TRegEstoque;
    RegMovFin: TRegMovFin;
    i, j: Integer;
    base, resto: Currency;
    TotalRateio: Currency;

  begin

    result := ObjFin_Aprop;
    // o valorgeral apropriado é comparado com o mestre(lancamento NÀo financeiro / original)  para
    // que possamos avaliar se todo o lançamento foi apropriado ou não;
    // Se não foi totalmente Apropriado, o valor que servirá de base para lançar no mes
    // a parte da apropriação relativa ao pagamento daquele mes será o valor do mestre.
    // se a apropriacao for maior que o vlr mestre é um erro grave.
    // Como também é um erro grave se a parcela financeira for maior que
    // o valor mestre.

    base := result.tvalorMestre;

    if (result.ListObjReg.Count = 0) or (base = 0) then
      begin
        result.Free;
        result := nil;
        exit;
      end;



    // o valor daquele pagamento em foco em relacao ao valor do lancamento que o originou

    // 1. analise =>avaliacao em relacao aos centros e ao estoque

    // compara os vlrs  apropriados com a parcela de pagamento
    TotalRateio := 0;
    for i := 0 to result.ListObjReg.Count - 1 do
      begin
        objReg := result.ListObjReg[i];
        // valores para aprops gerenciais
        if (objReg.Aprop_Est = 1) then
          TotalRateio := TotalRateio + objReg.vlr_Ap;
        if (objReg.Aprop_Est = 2) then
          TotalRateio := TotalRateio + objReg.vlr_Ap;
      end;

    // if totalrateio < base then   base := totalrateio; // significa que nem todo o mestre foi lancado nos gerenciais
    // ou é conseguencia de um filtro

    if base = result.tValorFin then
      begin // nao 'e necessario ratear;
        for i := 0 to result.ListObjReg.Count - 1 do
          begin
            objReg := result.ListObjReg[i];
            for j := 0 to objReg.ListReg.Count - 1 do
              begin
                if objReg.Aprop_Est = 1 then
                  begin // centros
                    RegCentro := objReg.ListReg[j];
                    RegCentro.ValorCalc := RegCentro.Valor;
                    objReg.ListReg[j] := RegCentro;
                  end;
                if objReg.Aprop_Est = 2 then
                  begin // estoque
                    RegEstoque := objReg.ListReg[j];
                    RegEstoque.ValorCalc := RegEstoque.Valor;
                    objReg.ListReg[j] := RegEstoque;
                  end;
              end;
            result.ListObjReg[i] := objReg;
          end;
        result := RateieValoresContabil(result);
        exit;
      end;

    // o total rateado deve fechar com o total apropriado
    { if result.tvalorFin > totalrateio
      resto :=   totalrateio
      else
      resto := result.tvalorFin; }

    resto := ptround((TotalRateio * (result.tValorFin / base)), 2);
    if TotalRateio = base then
      resto := result.tValorFin;

    for i := 0 to result.ListObjReg.Count - 1 do
      begin
        objReg := result.ListObjReg[i];
        for j := 0 to objReg.ListReg.Count - 1 do
          begin
            if objReg.Aprop_Est = 1 then
              begin // centros
                RegCentro := objReg.ListReg[j];
                RegCentro.ValorCalc :=
                  ptround((RegCentro.Valor * (result.tValorFin / base)), 2);
                resto := resto - RegCentro.ValorCalc;
                objReg.ListReg[j] := RegCentro;
              end
            else if objReg.Aprop_Est = 2 then
              begin // Estoque
                RegEstoque := objReg.ListReg[j];
                RegEstoque.ValorCalc :=
                  ptround((RegEstoque.Valor * (result.tValorFin / base)), 2);
                resto := resto - RegEstoque.ValorCalc;
                objReg.ListReg[j] := RegEstoque;
              end;
          end;
        result.ListObjReg[i] := objReg;
      end;

    if resto <> 0 then
      for i := 0 to result.ListObjReg.Count - 1 do
        begin
          objReg := result.ListObjReg[i];
          for j := 0 to objReg.ListReg.Count - 1 do
            begin
              if objReg.Aprop_Est = 1 then
                begin // centros
                  RegCentro := objReg.ListReg[j];
                  RegCentro.ValorCalc := RegCentro.ValorCalc + resto;
                  resto := 0;
                  objReg.ListReg[j] := RegCentro;
                end
              else if objReg.Aprop_Est = 2 then
                begin // Estoque
                  RegEstoque := objReg.ListReg[j];
                  RegEstoque.ValorCalc := RegEstoque.ValorCalc + resto;
                  resto := 0;
                  objReg.ListReg[j] := RegEstoque;
                end;
              if resto = 0 then
                break;
            end;
          result.ListObjReg[i] := objReg;
          if resto = 0 then
            break;
        end;

    result := RateieValoresContabil(result);

  end;

  Function PegRegMovFin(tmov_id: Integer; Ent_Sai: Integer;
    oPesquisa: Tpesquisa): TRegMovFin;
  var
    tindexName: string;
    tret: boolean;
    i: Integer;
    qrPegNum: TAdoDataSet;
    datastring: string;
  begin
    datastring := '';
    if (oPesquisa <> nil) and (oPesquisa.Pagina['Contab'] <> nil) then
      datastring := oPesquisa.Criterio['Contab'].dump;
    if datastring <> '' then
      datastring := ' AND ' + datastring;

    qrPegNum := TAdoDataSet.Create(dmAdoFinan);
    qrPegNum := DevolveQuery('SELECT * FROM MOV_FIN WHERE (MOV_ID = ' +
      inttostr(tmov_id) + ') ' + datastring, dmAdoFinan.PATH_ESCRITOR, 'IPGRC7',
      qrPegNum);
    result := TRegMovFin.Create;
    try
      with qrPegNum do
        begin
          if (eof) then
            exit;
          First;
          if Ent_Sai = 1 then
            begin
              result.Tipo := 'D';
              result.Conta := FieldbyName('DEBITO').asString;
            end
          else
            begin
              result.Tipo := 'C';
              result.Conta := FieldbyName('CREDITO').asString;
            end;
          result.Valor := FieldbyName('Valor').asFloat;
          result.HIST := FieldbyName('HIST').asString;
          result.Data := FieldbyName('Data').asDateTime;
          result.DocFisc := FieldbyName('DOC_FISC').asString;
        end
    except
      result := nil;
    end;
  end;

var

  tmestre: Integer;

  objReg: TOBJReg;

  RegCentro: TRegCentro;
  RegEstoque: TRegEstoque;
  RegMovFin: TRegMovFin;
  i: Integer;
  tret: boolean;
  ret_aprop, ret_contab, ret_estoque: boolean;
  BMark: TBookMark;
  tindexName: string;
  qrEstoque: TAdoDataSet;
  qrAprop: TAdoDataSet;
  qrContab: TAdoDataSet;
  datastring: string;
begin

  ret_aprop := false;
  ret_contab := false;
  ret_estoque := false;

  if (oPesquisa <> nil) and (oPesquisa.Pagina['Aprop'] <> nil) then
    with oPesquisa.Pagina['Aprop'] do
      begin
        for i := 0 to NumLinhas - 1 do
          begin
            if checked[i] and (variavel[i, 0] <> '') then
              begin
                ret_aprop := true;
                ret_estoque := true;
                break;
              end;
          end;
      end;
  if (oPesquisa <> nil) and (oPesquisa.Pagina['Contab'] <> nil) then
    with oPesquisa.Pagina['Contab'] do
      begin
        for i := 0 to NumLinhas - 1 do
          begin
            if checked[i] and (variavel[i, 0] <> '') then
              begin
                ret_contab := true;
                break;
              end;
          end;
      end;
  if (oPesquisa <> nil) and (oPesquisa.Pagina['Estoque'] <> nil) then
    with oPesquisa.Pagina['Estoque'] do
      begin
        for i := 0 to NumLinhas - 1 do
          begin
            if checked[i] and (variavel[i, 0] <> '') then
              begin
                ret_estoque := true;
                break;
              end;
          end;
      end;

  if (ret_aprop = false) and (ret_contab = false) and (ret_estoque = false) then
    begin
      ret_aprop := true;
      ret_contab := true;
      ret_estoque := true;
    end;
  result := nil;

  if tdetalhe1 = 0 then
    begin
      if (ret_aprop) and (ret_contab) and (ret_estoque) then
        begin
          // if oPesquisa = nil then exit;
          result := ErroFin_Aprop(DataSet, Ent_Sai, oPesquisa);
          result.tValorFin := tvalordet;
          result.Data := tdata;
          result.RegMovFin.Obs := 'Não foi Lancado no Pagar e Receber';
        end;
      exit;
    end;

  { if tDetalhe1 = 0 then
    begin
    if (ret_aprop) and (ret_contab) and (ret_estoque) then
    showMessage('Registro Não Apropriado em:'+datetostr(tdata)+ ', valor:'+checkfloattostr(tvalordet));
    exit;
    end;
  }
  tmestre := tdetalhe1;

  RegMovFin := PegRegMovFin(tmestre, Ent_Sai, nil);
  // registro mestre originador
  if RegMovFin = nil then
    exit;

  result := TOBJFIN_APROP.Create;
  result.ListObjReg := TList.Create;
  result.tvalorMestre := RegMovFin.Valor; // valor original do mestre

  result.tValorFin := tvalordet; // valor do pagamento especifico
  result.Data := tdata;

  with RegMovFin do
    begin
      if Ent_Sai = 1 then
        begin
          Tipo := 'D';
          Conta := DataSet.FieldbyName('DEBITO').asString;
        end
      else
        begin
          Tipo := 'C';
          Conta := DataSet.FieldbyName('CREDITO').asString;
        end;
      Valor := DataSet.FieldbyName('Valor').asFloat;
      HIST := DataSet.FieldbyName('HIST').asString;
      Data := DataSet.FieldbyName('Data').asDateTime;
      DocFisc := DataSet.FieldbyName('DOC_FISC').asString;
    end;

  result.RegMovFin := RegMovFin;

  result.Ent_Sai := Ent_Sai;
  objReg := nil;

  if ret_aprop then
    begin

      datastring := '';
      if (oPesquisa <> nil) and (oPesquisa.Pagina['Aprop'] <> nil) then
        datastring := oPesquisa.Criterio['Aprop'].dump;
      if datastring <> '' then
        datastring := ' AND ' + datastring;
      qrAprop := TAdoDataSet.Create(dmAdoFinan);
      qrAprop := DevolveQuery('SELECT * from ctacentr WHERE (MOV_ID = ' +
        inttostr(tmestre) + ') ' + datastring, dmAdoFinan.PATH_ESCRITOR,
        'ICTAC4', qrAprop);

      with qrAprop do
        begin
          objReg := nil;
          if (active = false) then
            active := true;
          First;
          while not eof do
            begin
              if FieldbyName('VALOR').asFloat = 0 then
                begin
                  next;
                  continue;
                end;

              if objReg = nil then
                begin
                  objReg := TOBJReg.Create;
                  with objReg do
                    begin
                      ListReg := TList.Create;
                      vlr_Ap := 0;
                      VlrFiltro_Ap := 0;
                      objReg.Aprop_Est := 1;
                    end;
                end;
              objReg.vlr_Ap := objReg.vlr_Ap + FieldbyName('VALOR').asFloat;
              objReg.VlrFiltro_Ap := objReg.VlrFiltro_Ap +
                FieldbyName('VALOR').asFloat;
              RegCentro := TRegCentro.Create;
              RegCentro.Data := FieldbyName('DATA').asDateTime;
              RegCentro.NUM := FieldbyName('NUM_MOD').asString;
              RegCentro.CODSER := FieldbyName('CODSER').asString;
              RegCentro.SETOR := FieldbyName('SETOR').asString;
              RegCentro.Centro := FieldbyName('GLEBA').asString;
              RegCentro.Quadra := FieldbyName('QUADRA').asString;
              RegCentro.Valor := FieldbyName('VALOR').asFloat;
              RegCentro.Quant := FieldbyName('QUANT').asFloat;
              RegCentro.Tipo := FieldbyName('ICODSER').asInteger;
              RegCentro.Historico := FieldbyName('HISTORICO').asString;
              RegCentro.nreg := RECNO;
              objReg.ListReg.Add(RegCentro);
              next;
            end;
          qrAprop.Destroy;
          // end;
        end;
      if objReg <> nil then
        begin
          result.ListObjReg.Add(objReg);
          objReg := nil;
        end;

      if ret_estoque then
        begin

          datastring := '';
          if (oPesquisa <> nil) and (oPesquisa.Pagina['Aprop'] <> nil) then
            datastring := oPesquisa.Criterio['Aprop'].dump;
          if datastring <> '' then
            datastring := ' AND ' + datastring;
          if (oPesquisa <> nil) and (oPesquisa.Pagina['Estoque'] <> nil) then
            begin
              if (oPesquisa.Criterio['Estoque'].dump <> '') then
                if datastring <> '' then
                  datastring := datastring + ' AND ' + oPesquisa.Criterio
                    ['Estoque'].dump;
            end;
          qrEstoque := TAdoDataSet.Create(dmAdoFinan);
          qrEstoque := DevolveQuery('SELECT * from MOVEST WHERE (MOV_ID = ' +
            inttostr(tmestre) + ') ' + datastring, dmAdoFinan.PATH_ESCRITOR,
            'IMES6', qrEstoque);

          with qrEstoque do
            begin
              if (active = false) then
                active := true;
              First;
              while not eof do
                begin
                  if FieldbyName('VALOR').asFloat = 0 then
                    begin
                      next;
                      continue;
                    end;

                  if objReg = nil then
                    begin
                      objReg := TOBJReg.Create;
                      with objReg do
                        begin
                          ListReg := TList.Create;
                          vlr_Ap := 0;
                          VlrFiltro_Ap := 0;
                          objReg.Aprop_Est := 2;
                        end;
                    end;
                  objReg.vlr_Ap := objReg.vlr_Ap + FieldbyName('VALOR').asFloat;

                  objReg.VlrFiltro_Ap := objReg.VlrFiltro_Ap +
                    FieldbyName('VALOR').asFloat;
                  RegEstoque := TRegEstoque.Create;
                  RegEstoque.Data := FieldbyName('DATA').asDateTime;
                  RegEstoque.Valor := FieldbyName('VALOR').asFloat;
                  RegEstoque.Quant := FieldbyName('QUANT').asFloat;
                  RegEstoque.Item := FieldbyName('COD').asString;
                  RegEstoque.DEPOSITO := FieldbyName('DEPOSITO').asString;
                  RegEstoque.NUM_mod := FieldbyName('NUM_MOD').asString;
                  RegEstoque.CODSER := FieldbyName('CODSER').asString;
                  RegEstoque.SETOR := FieldbyName('SETOR').asString;
                  RegEstoque.Centro := FieldbyName('GLEBA').asString;
                  RegEstoque.nreg := RECNO;
                  objReg.ListReg.Add(RegEstoque);
                  next;
                end;
              qrEstoque.Destroy;
            end;
        end;

      if objReg <> nil then
        begin
          result.ListObjReg.Add(objReg);
          objReg := nil;
        end;
      if ret_contab then
        begin

          qrContab := TAdoDataSet.Create(dmAdoFinan);
          qrContab := DevolveQuery('SELECT * from MOV_APRO WHERE (OUTRO_ID = ' +
            inttostr(tmestre) + ') ', dmAdoFinan.PATH_ESCRITOR,
            'IMES6', qrAprop);

          with qrContab do
            begin
              if (active = false) then
                active := true;
              First;

              while (not eof) do
                begin
                  RegMovFin := TRegMovFin.Create;
                  with RegMovFin do
                    begin
                      if FieldbyName('DEBITO').asString <> '' then
                        begin
                          Conta := FieldbyName('DEBITO').asString;
                          Tipo := 'D';
                        end
                      else
                        begin
                          Tipo := 'C';
                          Conta := FieldbyName('CREDITO').asString;
                        end;
                      Valor := FieldbyName('Valor').asFloat;
                      HIST := FieldbyName('HIST').asString;
                      Data := FieldbyName('Data').asDateTime;
                      DocFisc := FieldbyName('DOC_FISC').asString;
                    end;
                  if objReg = nil then
                    begin
                      objReg := TOBJReg.Create;
                      with objReg do
                        begin
                          ListReg := TList.Create;
                          vlr_Ap := 0;
                          VlrFiltro_Ap := 0;
                          objReg.Aprop_Est := 3;
                        end;
                    end;
                  objReg.ListReg.Add(RegMovFin);
                  objReg.vlr_Ap := objReg.vlr_Ap + RegMovFin.Valor;
                  objReg.VlrFiltro_Ap := objReg.VlrFiltro_Ap + RegMovFin.Valor;
                  next;
                end;
              qrContab.active := false;
              qrContab.Destroy();
            end;
        end;
      if objReg <> nil then
        begin
          result.ListObjReg.Add(objReg);
          objReg := nil;
        end;
    end;
  // caso geral e em que nenhum registro foi apropriado
  if (ret_aprop and ret_contab and ret_estoque) then
    if (result.ListObjReg.Count = 0) then
      exit;

  result := RateieValores(result);
end;

function ErroFin_Aprop(DataSet: TDataSet; Ent_Sai: Integer;
  oPesquisa: Tpesquisa): TOBJFIN_APROP;
var
  tmestre: Integer;
  RegMovFin: TRegMovFin;
  i: Integer;
  tret: boolean;
  ret_aprop, ret_contab, ret_estoque: boolean;
begin
  result := nil;
  ret_aprop := false;
  ret_contab := false;
  ret_estoque := false;
  if (oPesquisa <> nil) and (oPesquisa.Pagina['Aprop'] <> nil) then
    with oPesquisa.Pagina['Aprop'] do
      begin
        for i := 0 to NumLinhas - 1 do
          begin
            if checked[i] and (variavel[i, 0] <> '') then
              begin
                ret_aprop := true;
                break;
              end;
          end;
      end;
  if (oPesquisa <> nil) and (oPesquisa.Pagina['Contab'] <> nil) then
    with oPesquisa.Pagina['Contab'] do
      begin
        for i := 0 to NumLinhas - 1 do
          begin
            if checked[i] and (variavel[i, 0] <> '') then
              begin
                ret_contab := true;
                break;
              end;
          end;
      end;
  if (oPesquisa <> nil) and (oPesquisa.Pagina['Estoque'] <> nil) then
    with oPesquisa.Pagina['Estoque'] do
      begin
        for i := 0 to NumLinhas - 1 do
          begin
            if checked[i] and (variavel[i, 0] <> '') then
              begin
                ret_estoque := true;
                break;
              end;
          end;
      end;

  if (ret_aprop = false) and (ret_contab = false) and (ret_estoque = false) then
    begin
      ret_aprop := true;
      ret_contab := true;
      ret_estoque := true;
    end
  else
    exit;

  result := TOBJFIN_APROP.Create;
  result.ListObjReg := TList.Create;
  result.RegMovFin := TRegMovFin.Create;

  result.Ent_Sai := Ent_Sai;

  with DataSet do
    begin
      if result.Ent_Sai = 2 then
        begin
          result.RegMovFin.Tipo := 'D';
          result.RegMovFin.Conta := FieldbyName('DEBITO').asString;
        end
      else
        begin
          result.RegMovFin.Tipo := 'C';
          result.RegMovFin.Conta := FieldbyName('CREDITO').asString;
        end;
      result.RegMovFin.Valor := FieldbyName('Valor').asFloat;
      result.RegMovFin.HIST := FieldbyName('HIST').asString;
      result.RegMovFin.Data := FieldbyName('Data').asDateTime;
      result.RegMovFin.DocFisc := FieldbyName('DOC_FISC').asString;

      result.RegMovFin.Obs := 'Não Foi Lançado no Pagar e Receber';
      result.Data := result.RegMovFin.Data;

    end;

end;

constructor TGerencialRelat.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  PrecoMedio := 0;
  CrieReceitaCacau := false;
  IFinanceiro := false;
  IPrevisto := false;
  ITrabCLT := false;
  ISoTrabCLT := false;
  IForaNoLanc := false;
  ICoop := false;
  IAssoc := false;
  IGerencial := false;
  IEncargos := false;
  IEncargosSeparados := false;
  NaoPegPrev := false;
  ListAprop := TSTringList.Create;
  TableProv := TAdoDataSet.Create(self);
end;

destructor TGerencialRelat.Destroy;
var
  i, j: Integer;
begin
  // liberar objetos criados
  for i := 0 TO ListAprop.Count - 1 do
    begin
      if ListAprop.Objects[i] <> nil then
        begin
          if TOBJFIN_APROP(ListAprop.Objects[i]).ListObjReg <> nil then
            begin
              for j := 0 to TOBJFIN_APROP(ListAprop.Objects[i])
                .ListObjReg.Count - 1 do
                begin
                  if TOBJFIN_APROP(ListAprop.Objects[i]).ListObjReg[j] <> nil
                  then
                    TObject(TOBJFIN_APROP(ListAprop.Objects[i])
                      .ListObjReg[j]).Free;
                end;
              TOBJFIN_APROP(ListAprop.Objects[i]).ListObjReg.Free;
            end;
          TOBJFIN_APROP(ListAprop.Objects[i]).Free;
        end;
    end;
  ListAprop.Free;
  inherited Destroy;
end;

function TGerencialRelat.Execute: boolean;
var
  objReg: TOBJReg;
  // tRecno : LongInt;
  Ent_Sai, i, j: Integer;
  oPesquisa: Tpesquisa;
  Form: TForm;
  TpRelatorio: TRadioGroup;
  Inicio: TPoint;
  velhocursor: TCursor;
  tcampodetalhe: string;
  BMark, bMark2: TBookMark;
  AnaliticoSintetico: string;
  checkConta, checkConta2, checkConta3, checkConta4, checkConta5: TCheckBox;
  maskEdit1, maskEdit2, maskEdit3, maskEdit4, maskEdit5, MaskEdit6: TMaskEdit;
begin
  result := false;

  tcampodetalhe := 'OUTRO_ID';

{$IFNDEF Versao2}
  tcampodetalhe := 'MOV_ID';
{$ENDIF}
  Inicio := (self.owner as TWinControl).ClientOrigin; //
  Application.CreateForm(TFrmPadraoOk, Form);
  with Form do
    begin
      Align := alnone;
      ClientWidth := 450;
      ClientHeight := 420;
      Left := Inicio.x + 50;
      Top := Inicio.y + 50;
      KeyPreview := false;
    end;

  TpRelatorio := TRadioGroup.Create(Form);
  TpRelatorio.Parent := Form;
  with TpRelatorio do
    begin
      Items.Add('Analitico');
      Items.Add('Sintetico');
      Columns := 2;
      ItemIndex := 0;
      width := Form.ClientWidth - 2;
      Height := 43;
      Align := alBottom;
      Left := 0;
      taborder := 1;
      onclick := rbRelatorioClick;
    end;

  oPesquisa := Tpesquisa.Create(Form);
  oPesquisa.Parent := Form;
  oPesquisa.taborder := 0;
  oPesquisa.Left := 0;
  oPesquisa.Top := 0;
  oPesquisa.width := Form.ClientWidth - 2;
  oPesquisa.Height := (Form.ClientHeight - TpRelatorio.Height - 185);

  maskEdit1 := TMaskEdit.Create(oPesquisa);
  with maskEdit1 do
    begin
      width := 272;
      Visible := false;
    end;
  maskEdit2 := TMaskEdit.Create(oPesquisa);
  with maskEdit2 do
    begin
      width := 272;
      Visible := false;
    end;
  maskEdit3 := TMaskEdit.Create(oPesquisa);
  with maskEdit3 do
    begin
      width := 272;
      Visible := false;
    end;
  maskEdit4 := TMaskEdit.Create(oPesquisa);
  with maskEdit4 do
    begin
      width := 272;
      Visible := false;
    end;
  maskEdit5 := TMaskEdit.Create(oPesquisa);
  with maskEdit5 do
    begin
      width := 272;
      Visible := false;
    end;
  MaskEdit6 := TMaskEdit.Create(oPesquisa);
  with MaskEdit6 do
    begin
      width := 272;
      Visible := false;
    end;
  oPesquisa.Linhas.Clear;
  oPesquisa.Linhas.Add('SETOR');
  oPesquisa.Linhas.Cabecalho[oPesquisa.Linhas.Count - 1, 0] := 'Peq.Empresa';

  oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count - 1, 0] := maskEdit1;

  oPesquisa.Linhas.Add('GLEBA');
  oPesquisa.Linhas.Cabecalho[oPesquisa.Linhas.Count - 1, 0] := 'Centro';
  oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count - 1, 0] := maskEdit2;

  oPesquisa.Linhas.Add('NUM_MOD');
  oPesquisa.Linhas.Cabecalho[oPesquisa.Linhas.Count - 1, 0] := 'Modelo';
  oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count - 1, 0] := maskEdit5;

  oPesquisa.Linhas.Add('CODSER');
  oPesquisa.Linhas.Cabecalho[oPesquisa.Linhas.Count - 1, 0] := 'Atividade';
  oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count - 1, 0] := MaskEdit6;

  oPesquisa.NovaPagina('Aprop');
  oPesquisa.Pagina['Aprop'].Caption := '&1) Gerencial e Estoque';

  oPesquisa.Linhas.Clear;
  oPesquisa.Linhas.Add('DEPOSITO');
  oPesquisa.Linhas.Cabecalho[oPesquisa.Linhas.Count - 1, 0] := 'Deposito';

  oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count - 1, 0] := maskEdit4;

  oPesquisa.NovaPagina('Estoque');
  oPesquisa.Pagina['Estoque'].Caption := '&2)Estoque ';
  oPesquisa.ActivePage := oPesquisa.Pagina['Aprop'];

  oPesquisa.Linhas.Clear;
  oPesquisa.Linhas.Add('DEBITO/CREDITO');
  oPesquisa.Linhas.Cabecalho[oPesquisa.Linhas.Count - 1, 0] :=
    'Conta Apropriada';

  oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count - 1, 0] := maskEdit3;

  oPesquisa.NovaPagina('Contab');
  oPesquisa.Pagina['Contab'].Caption := '&3) Aprop.Contabil';

  oPesquisa.ActivePageIndex := 0;

  checkConta := TCheckBox.Create(Form);
  checkConta.Parent := Form;
  with checkConta do
    begin
      Name := 'CHECKCONTA';
      checked := true;
      Caption := '&c/ Folhas';
      width := 60;
      Height := 17;
      Left := 20;
      Top := oPesquisa.Top + oPesquisa.Height + 6;
      Visible := false;
    end;

  checkConta2 := TCheckBox.Create(Form);
  checkConta2.Parent := Form;
  with checkConta2 do
    begin
      Name := 'CHECKCONTA2';
      checked := false;
      Caption := '&Só Folhas';
      width := 60;
      Height := 17;
      Left := 120;
      Top := oPesquisa.Top + oPesquisa.Height + 6;
      Visible := false;
    end;

  checkConta3 := TCheckBox.Create(Form);
  checkConta3.Parent := Form;
  with checkConta3 do
    begin
      Name := 'CHECKCONTA3';
      checked := false;
      Caption := '&Exclui Não Classif.';
      width := 150;
      Height := 17;
      Left := 220;
      Top := oPesquisa.Top + oPesquisa.Height + 6;
      Visible := false;
    end;

  checkConta4 := TCheckBox.Create(Form);
  checkConta4.Parent := Form;
  with checkConta4 do
    begin
      Name := 'CHECKCONTA4';
      checked := true;
      Caption := '&Incluir Encargos';
      width := 60;
      Height := 17;
      Left := 120;
      Top := oPesquisa.Top + oPesquisa.Height + 40;
      Visible := false;
    end;
  checkConta5 := TCheckBox.Create(Form);
  checkConta5.Parent := Form;
  with checkConta5 do
    begin
      Name := 'CHECKCONTA5';
      checked := false;
      Caption := '&Encargos Separados';
      width := 150;
      Height := 17;
      Left := 220;
      Top := oPesquisa.Top + oPesquisa.Height + 40;
      Visible := false;
    end;

  if Form.ShowModal = mrCancel then
    begin
      maskEdit1.Destroy;
      maskEdit2.Destroy;
      maskEdit3.Destroy;
      maskEdit4.Destroy;
      maskEdit5.Destroy;
      MaskEdit6.Destroy;
      TpRelatorio.Destroy;
      checkConta.Destroy;
      checkConta2.Destroy;
      checkConta3.Destroy;
      checkConta4.Destroy;
      checkConta5.Destroy;

      oPesquisa.Destroy;
      Form.Destroy;
      (self.owner as TCustomFOrm).refresh;
      exit;
    end;
  (self.owner as TCustomFOrm).refresh;

  TipoRelatorio := TpRelatorio.ItemIndex;
  try
    velhocursor := Screen.Cursor;
    Screen.Cursor := crHourGlass;

    // Liberar objetos associados
    for i := 0 TO ListAprop.Count - 1 do
      begin
        if ListAprop.Objects[i] <> nil then
          begin
            if TOBJFIN_APROP(ListAprop.Objects[i]).ListObjReg <> nil then
              begin
                for j := 0 to TOBJFIN_APROP(ListAprop.Objects[i])
                  .ListObjReg.Count - 1 do
                  begin
                    TObject(TOBJFIN_APROP(ListAprop.Objects[i])
                      .ListObjReg[j]).Free;
                  end;
                TOBJFIN_APROP(ListAprop.Objects[i]).ListObjReg.Free;
              end;
            TOBJFIN_APROP(ListAprop.Objects[i]).Free;
          end;
      end;
    ListAprop.Clear;

    (ListAprop as TSTringList).sorted := false;

    if (not oFinReceber.oTable.eof) then
      begin
        with oFinReceber.oTable do
          begin
            BMark := GetBookMark;
            DisableControls;
            First;
            Ent_Sai := 1;
            while not eof do
              begin
                if FieldbyName(tcampodetalhe).asInteger = 0 then
                  ObjFinAprop := ErroFin_Aprop(oFinReceber.oTable, Ent_Sai,
                    oPesquisa)
                else
                  ObjFinAprop := Fin_Aprop(oFinReceber.oTable,
                    FieldbyName(tcampodetalhe).asInteger,
                    FieldbyName('DATA').asDateTime, Ent_Sai,
                    FieldbyName('VALOR').asFloat, oPesquisa);
                if ObjFinAprop <> nil then
                  begin
                    ListAprop.AddObject(FormatDateTime('yyyymmdd',
                      FieldbyName('DATA').asDateTime) + inttostr(Ent_Sai),
                      ObjFinAprop);
                  end;
                next;
              end;
            if BMark <> nil then
              begin
                GotoBookMark(BMark);
                FreeBookMark(BMark);
              end;
            EnableControls;
          end;
      end;

    if (not oFinPagar.oTable.eof) then
      begin
        with oFinPagar.oTable do
          begin
            bMark2 := GetBookMark;
            DisableControls;
            First;
            Ent_Sai := 2;
            while not eof do
              begin // Funçao em dmfinan
                if FieldbyName(tcampodetalhe).asInteger = 0 then
                  ObjFinAprop := ErroFin_Aprop(oFinPagar.oTable, Ent_Sai,
                    oPesquisa)
                else
                  ObjFinAprop := Fin_Aprop(oFinPagar.oTable,
                    FieldbyName(tcampodetalhe).asInteger,
                    FieldbyName('DATA').asDateTime, Ent_Sai,
                    FieldbyName('VALOR').asFloat, oPesquisa);
                if ObjFinAprop <> nil then
                  begin
                    ListAprop.AddObject(FormatDateTime('yyyymmdd',
                      FieldbyName('DATA').asDateTime) + inttostr(Ent_Sai),
                      ObjFinAprop);
                  end;
                next;
              end;
            if bMark2 <> nil then
              begin
                GotoBookMark(BMark);
                FreeBookMark(bMark2);
              end;

            EnableControls;
          end;
      end;

    (ListAprop as TSTringList).sorted := true;
    maskEdit1.Destroy;
    maskEdit2.Destroy;
    maskEdit3.Destroy;
    maskEdit4.Destroy;
    maskEdit5.Destroy;
    MaskEdit6.Destroy;

    if checkConta.checked then
      ITrabCLT := true
    else
      ITrabCLT := false;

    if checkConta2.checked then
      ISoTrabCLT := true
    else
      ISoTrabCLT := false;

    if checkConta3.checked then
      IForaNoLanc := true
    else
      IForaNoLanc := false;
    if checkConta4.checked then
      IEncargos := true
    else
      IEncargos := false;

    if checkConta5.checked then
      IEncargosSeparados := true
    else
      IEncargosSeparados := false;

    TipoRelatorio := TpRelatorio.ItemIndex;

    TpRelatorio.Destroy;
    checkConta.Destroy;
    checkConta2.Destroy;
    checkConta3.Destroy;
    checkConta4.Destroy;
    checkConta5.Destroy;

    oPesquisa.Destroy;
    Form.Destroy;

  finally
    Screen.Cursor := velhocursor;
  end;
  if ListAprop.Count > 0 then
    result := true;

end;

procedure TGerencialRelat.rbRelatorioClick(Sender: TObject);
var
  rbcheck, rbcheck2, rbcheck3, rbcheck4, rbcheck5: TCheckBox;
begin

  with Sender as TRadioGroup do
    begin
      rbcheck := TCheckBox((Parent as TForm).FindChildControl('CHECKCONTA'));
      rbcheck2 := TCheckBox((Parent as TForm).FindChildControl('CHECKCONTA2'));
      rbcheck3 := TCheckBox((Parent as TForm).FindChildControl('CHECKCONTA3'));
      rbcheck4 := TCheckBox((Parent as TForm).FindChildControl('CHECKCONTA4'));
      rbcheck5 := TCheckBox((Parent as TForm).FindChildControl('CHECKCONTA5'));

      if rbcheck = nil then
        exit;
      if ItemIndex = 1 then
        BEGIN
          rbcheck.Visible := true;
          rbcheck2.Visible := true;
          rbcheck3.Visible := true;
          rbcheck4.Visible := true;
          rbcheck5.Visible := true;
        END
      else
        BEGIN
          rbcheck.Visible := false;
          rbcheck2.Visible := false;
          rbcheck3.Visible := false;
          rbcheck4.Visible := false;
          rbcheck5.Visible := false;
        END;
    end;

end;

function TGerencialRelat.ExecuteSimples: boolean;
var
  objReg: TOBJReg;
  // tRecno : LongInt;
  Ent_Sai, i, j: Integer;
  oPesquisa: Tpesquisa;
  TpRelatorio: TRadioGroup;
  Inicio: TPoint;
  velhocursor: TCursor;
  tcampodetalhe: string;
  BMark, bMark2: TBookMark;
  AnaliticoSintetico: string;
  checkConta, checkConta2, checkConta3, checkConta4, checkConta5: TCheckBox;
  maskEdit1, maskEdit2, maskEdit3, maskEdit4, maskEdit5, MaskEdit6: TMaskEdit;
begin
  result := false;

  tcampodetalhe := 'OUTRO_ID';

{$IFNDEF Versao2}
  tcampodetalhe := 'MOV_ID';
{$ENDIF}
  // inicio := (self.owner as TwinControl).ClientOrigin; //

  // TipoReLatorio := TpRelatorio.ItemIndex;
  try
    velhocursor := Screen.Cursor;
    Screen.Cursor := crHourGlass;

    // Liberar objetos associados
    for i := 0 TO ListAprop.Count - 1 do
      begin
        if ListAprop.Objects[i] <> nil then
          begin
            if TOBJFIN_APROP(ListAprop.Objects[i]).ListObjReg <> nil then
              begin
                for j := 0 to TOBJFIN_APROP(ListAprop.Objects[i])
                  .ListObjReg.Count - 1 do
                  begin
                    TObject(TOBJFIN_APROP(ListAprop.Objects[i])
                      .ListObjReg[j]).Free;
                  end;
                TOBJFIN_APROP(ListAprop.Objects[i]).ListObjReg.Free;
              end;
            TOBJFIN_APROP(ListAprop.Objects[i]).Free;
          end;
      end;
    ListAprop.Clear;

    (ListAprop as TSTringList).sorted := false;

    if (not oFinReceber.oTable.eof) then
      begin
        with oFinReceber.oTable do
          begin
            BMark := GetBookMark;
            DisableControls;
            First;
            Ent_Sai := 1;
            while not eof do
              begin
                if FieldbyName(tcampodetalhe).asInteger = 0 then
                  ObjFinAprop := ErroFin_Aprop(oFinReceber.oTable, Ent_Sai, nil)
                  // ,oPesquisa
                else
                  ObjFinAprop := Fin_Aprop(oFinReceber.oTable,
                    FieldbyName(tcampodetalhe).asInteger,
                    FieldbyName('DATA').asDateTime, Ent_Sai,
                    FieldbyName('VALOR').asFloat, nil); // ,oPesquisa
                if ObjFinAprop <> nil then
                  begin
                    ListAprop.AddObject(FormatDateTime('yyyymmdd',
                      FieldbyName('DATA').asDateTime) + inttostr(Ent_Sai),
                      ObjFinAprop);
                  end;
                next;
              end;
            if BMark <> nil then
              begin
                GotoBookMark(BMark);
                FreeBookMark(BMark);
              end;
            EnableControls;
          end;
      end;

    if (not oFinPagar.oTable.eof) then
      begin
        with oFinPagar.oTable do
          begin
            bMark2 := GetBookMark;
            DisableControls;
            First;
            Ent_Sai := 2;
            while not eof do
              begin // Funçao em dmfinan
                if FieldbyName(tcampodetalhe).asInteger = 0 then
                  ObjFinAprop := ErroFin_Aprop(oFinPagar.oTable, Ent_Sai, nil)
                  // oPesquisa)
                else
                  ObjFinAprop := Fin_Aprop(oFinPagar.oTable,
                    FieldbyName(tcampodetalhe).asInteger,
                    FieldbyName('DATA').asDateTime, Ent_Sai,
                    FieldbyName('VALOR').asFloat, nil); // oPesquisa);
                if ObjFinAprop <> nil then
                  begin
                    ListAprop.AddObject(FormatDateTime('yyyymmdd',
                      FieldbyName('DATA').asDateTime) + inttostr(Ent_Sai),
                      ObjFinAprop);
                  end;
                next;
              end;
            if bMark2 <> nil then
              begin
                GotoBookMark(BMark);
                FreeBookMark(bMark2);
              end;

            EnableControls;
          end;
      end;

    (ListAprop as TSTringList).sorted := true;

    { if checkConta.Checked then ITrabClt := true
      else
      ITrabClt := false;

      if checkConta2.Checked then ISoTrabClt := true
      else
      ISoTrabClt := false;

      if checkConta3.Checked then IForaNoLanc := true
      else
      IForaNoLanc := false;
      if checkConta4.Checked then IEncargos := true
      else
      IEncargos := false;

      if checkConta5.Checked then IEncargosSeparados := true
      else
      IEncargosSeparados := false;


      TipoRelatorio := TpRelatorio.ItemIndex;
    }

  finally
    Screen.Cursor := velhocursor;
  end;
  if ListAprop.Count > 0 then
    result := true;

end;

procedure TGerencialRelat.AbreRelatorio;
begin

  if ListAprop.Count > 0 then
    begin
      if TipoRelatorio = 1 then
        begin
          if not CrieTabProvisoria then
            exit;
          try
            PreencheTabProv;
          except
            ShowMessage('Problemas no Sintetico');
            exit;
          end;
        end;
      if ExisteForm(TFrmFinAprop, FrmFinAprop) then
        begin
          TFrmFinAprop(FrmFinAprop).TipoRelatorio := TipoRelatorio;
          TFrmFinAprop(FrmFinAprop).ListAprop := ListAprop;
          TFrmFinAprop(FrmFinAprop).Data1Fin := Data1Fin;
          TFrmFinAprop(FrmFinAprop).Data2Fin := Data2Fin;
          TFrmFinAprop(FrmFinAprop).tblRelSint := TableProv;
          TFrmFinAprop(FrmFinAprop).ReConstrua1.Click;
          FrmFinAprop.show;
        end
      else
        begin
          _OpenWindow(TFrmFinAprop, FrmFinAprop);
          TFrmFinAprop(FrmFinAprop).TipoRelatorio := TipoRelatorio;
          TFrmFinAprop(FrmFinAprop).ListAprop := ListAprop;
          TFrmFinAprop(FrmFinAprop).Data1Fin := Data1Fin;
          TFrmFinAprop(FrmFinAprop).Data2Fin := Data2Fin;
          TFrmFinAprop(FrmFinAprop).tblRelSint := TableProv;
          TFrmFinAprop(FrmFinAprop).ReConstrua1.Click;
          TFrmFinAprop(FrmFinAprop).windowstate := wsNormal;
        end;

    end;

end;

procedure TGerencialRelat.PrepareTabelaCube;
begin
  ShowMessage('Este Relatorio Está em De USO');
  // transformar procedure abaixo;;
end;
{

  procedure TGerencialRelat. PrepareTabelaCube;
  var
  oReceber,oPagar :TAdoFiltroEspecial;

  ent_sai : integer;
  tcampodetalhe : string;
  otable : TTable;
  oQuery : TQuery;
  begin

  // Financeiro
  oQuery := TQuery.Create(self);
  tipoRelatorio := 3;
  if not iSotrabCLT then
  begin
  if IGerencial then
  begin
  if IFinanceiro then
  begin
  tcampodetalhe := 'OUTRO_ID';
  oTable := dmfinan.tblMOV_FIN;

  oReceber := TFiltro.create(self);
  oPagar := TFiltro.create(self);

  with oPagar.oTable do
  begin

  DataBaseName := TTable1(oTable).DataBaseName;
  TableName := TTable1(oTable).TableName;
  IndexFiles := TTable1(oTable).IndexFiles;
  FieldDefs := TTable1(oTable).FieldDefs;
  end;
  with oreceber.oTable do
  begin
  DataBaseName := TTable1(oTable).DataBaseName;
  TableName := TTable1(oTable).TableName;
  IndexFiles := TTable1(oTable).IndexFiles;
  FieldDefs := TTable1(oTable).FieldDefs;
  end;

  FiltroFinanBreve(oPagar,oReceber,data1Fin,data2Fin);
  oReceber.normal := false;
  oPagar.normal := false;

  if oReceber.ListRecord.Count > 0 then
  with oReceber.oTable do
  begin
  First;
  ent_sai := 1;
  while not eof do
  begin
  if FieldByName(tcampoDetalhe).asInteger <> 0 then
  begin
  objFinAprop := Fin_Aprop(oReceber.oTable,FieldByName(tcampoDetalhe).asInteger,
  FieldByName('DATA').asDAteTime, ent_sai,
  FieldByName('VALOR').asFloat,nil);


  if objFinAprop <> nil then
  begin
  ListAprop.AddObject(FormatDateTime('yyyymmdd',FieldByName('DATA').asDAteTime)+inttostr(ent_sai),ObjFinAprop);
  end;
  end;

  next;
  end;
  end;
  if oPagar.ListRecord.Count > 0 then
  with oPagar.oTable do
  begin
  First;
  ent_sai := 2;
  while not eof do
  begin
  if FieldByName(tcampoDetalhe).asInteger <> 0 then
  begin
  objFinAprop := Fin_Aprop(oPagar.oTable,FieldByName(tcampoDetalhe).asInteger,
  FieldByName('DATA').asDAteTime, ent_sai,
  FieldByName('VALOR').asFloat,nil);
  if objFinAprop <> nil then
  begin
  ListAprop.AddObject(FormatDateTime('yyyymmdd',FieldByName('DATA').asDAteTime)+inttostr(ent_sai),ObjFinAprop);
  end;
  end;
  next;
  end;
  end;
  (ListAprop as TStringList).sorted := true;
  with oReceber do
  begin
  oTable.Active := false;
  Destroy;
  end;
  with oPagar do
  begin
  oTable.Active := false;
  Destroy;
  end;
  try
  NovoPreencheTabProv;  // prepara  para as dimensoes necessarias
  except
  ShowMessage('Problemas no Sintetico');
  oReceber.Destroy;
  oPagar.Destroy;
  oQuery.Destroy;
  exit;
  end;
  end
  else
  begin

  end;
  end;
  end;

  if (ITrabCLT or ISotrabCLT) then
  begin
  with tableProv do
  begin
  if active = true then active := false;
  active := true;
  end;
  with oQuery do
  begin
  active := false;
  DataBaseName := 'DBTRABALHO';
  Params.Clear;
  Params.CreateParam(ftDate,'PDATA1',ptunKnown);
  Params.CreateParam(ftDate,'PDATA2',ptunKnown);
  With SQL do
  begin
  Clear;
  Add('SELECT SETOR,CENTRO,NUM_MOD, SUM(SALARIO) as tsaL, SUM(GRATIF) as tgratif ,SUM(VLR_HXA) as thxa, SUM(VLR_HXN) as tHXN,  SUM(VLR_HXS) as thxs , SUM(SALFAM) tsalfam, SUM(INSS) as tinss,');
  Add(' SUM(QUANT) as QrQuant, SUM(EDUC) as teduc, SUM(TERC) as tTerc, SUM(FGTS) as tfgts');
  Add('  FROM CLTFOLHA');  //SUM(FERIAS+DECIMO+FGTS_FE+FGTS_DEC) as QrProvGerais
  Add(' where ');
  Add(' (DATA <= :PDATA2)');
  Add(' and ( DATA >= :PDATA1)');
  Add(' group by Setor,Num_mod,Centro');
  Add(' order by Setor,Num_mod,Centro');
  end;
  ParambyName('PDATA1').asDate := DAta1Fin;
  ParambyName('PDATA2').asDate := UltimodiaMes(Data1Fin);
  active := true;
  first;
  while not eof do
  begin
  with TableProv do
  begin
  Append;
  FieldbyName('SETOR').asString := oQuery.FieldbyName('SETOR').asString;
  FieldbyName('NEGOCIO').asInteger := NegocioAtual(oQuery.FieldbyName('SETOR').asString);
  FieldbyName('CENTRO').asString := oQuery.FieldbyName('CENTRO').asString;
  FieldbyName('NUM_MOD').asString := oQuery.FieldbyName('NUM_MOD').asString;
  FieldbyName('CULT').asString := ModeloCultura(oQuery.FieldbyName('NUM_MOD').asString);
  FieldbyName('NATUREZA').asString := ModeloNatureza(oQuery.FieldbyName('NUM_MOD').asString);
  // FieldbyName('CODSER').asString := oQuery.FieldbyName('CODSER').asString;
  FieldbyName('ICODSER').asInteger := 2;// mão de obra//tTipomov;  //
  FieldbyName('QUANT').asFloat    := oQuery.FieldbyName('QRQUANT').asFloat;
  FieldbyName('ORIGEM').asInteger := 4;  // cta_centro = 1
  FieldbyName('ENCARGOS').asCurrency := oQuery.FieldbyName('tfgts').asFloat;
  FieldbyName('SAIDA').asCurrency := oQuery.FieldbyName('tSAL').asFloat +
  oQuery.FieldbyName('tgratif').asFloat +
  oQuery.FieldbyName('tHXA').asFloat+oQuery.FieldbyName('tHXN').asFloat+
  oQuery.FieldbyName('tHXS').asFloat + ( oQuery.FieldbyName('tsalfam').asFloat -
  oQuery.FieldbyName('tinss').asFLoat );
  FieldbyName('SALDO').asCurrency := 0 - FieldbyName('SAIDA').asCurrency;
  post;
  end;
  oquery.Next;
  end;
  active := false;
  Params.Clear;
  Sql.Clear;
  end;
  end;
  oQuery.Destroy;

  end;
}

Function TGerencialRelat.CrieTabProvisoria: boolean;
begin
  result := false;
  with TableProv do
    begin
      // close;
      // active := false;
      // DataBaseName := 'DBESCRITOR';
      // TABLEName := 'PROVREL1.DBF';
      // TableType := ttFoxPro;
      // close;
      // active := false;
      Name := 'PROVREL1';

      RecordSet := nil;
      Fields.Clear;
      with FieldDefs do
        begin
          Clear;
          Add('CONTA', ftString, 40, false);
          Add('DBCR', ftString, 1, false);
          Add('ORIGEM', ftSmallInt, 0, false); // origem
          // 0 - Pag/Rec não apropriado
          // 1 - Aprop Gerencial (ctacentro)
          // 2 - aPROP mOVeST (COMPRA)
          // 3 - aPROP Contabil
          // 4 - CLT
          // 5 - COOP
          // 6 - Associados
          Add('SAIDA', ftFloat, 0, false);
          Add('ENTRADA', ftFloat, 0, false);
          Add('SALDO', ftFloat, 0, false);
          Add('QUANT', ftFloat, 0, false);
          Add('ENCARGOS', ftFloat, 0, false);
          Add('NEGOCIO', ftSmallInt, 0, false);
          Add('SETOR', ftString, 2, false);
          Add('CENTRO', ftString, 4, false);
          Add('NUM_MOD', ftString, 2, false);
          Add('CODSER', ftString, 3, false);
          Add('CULT', ftString, 3, false); // coorresponde à PROD no modelo.dbf
          Add('PROD', ftString, 3, false); // coorresponde à CULT no modelo.dbf
          Add('NATUREZA', ftString, 13, false); // Invest, custeio,man.in
          Add('ICODSER', ftiNTEGER, 0, false); // insumo, m.o.
          Add('HISTORICO', ftString, 70, false);
        end;

      { with IndexDefs do begin
        Clear;
        Add('IPROREL1','CONTA',[]);

        end;
      }

      // if exists then
      // DeleteTable;
      try
        CreateDataSet;
      except
        ShowMessage('Erro ao Criar Tabela ' + Name);
        exit;
      end;
      // active := true;

    end;
  result := true;
end;

Function TGerencialRelat.NovoPreencheTabProv: boolean;

  function PesqeGrave(oTable: TAdoDataSet;
    tsetor, tcentro, tnum, tcodser: string; ttipomov, tipoarq, Ent_Sai: Integer;
    Valor, tquant: double; thistorico: string): boolean;

  begin
    result := true;

    with oTable do
      begin
        Append;
        FieldbyName('SETOR').asString := tsetor;
        FieldbyName('NEGOCIO').asInteger := NegocioAtual(tsetor);
        FieldbyName('CENTRO').asString := tcentro;
        FieldbyName('NUM_MOD').asString := tnum;
        FieldbyName('CULT').asString := ModeloCultura(tnum);
        FieldbyName('NATUREZA').asString := ModeloNatureza(tnum);
        FieldbyName('CODSER').asString := tcodser;
        FieldbyName('ICODSER').asInteger := ttipomov; //
        FieldbyName('HISTORICO').asString := thistorico; //
        if ttipomov = 2 then
          FieldbyName('QUANT').asFloat := tquant;

        FieldbyName('ORIGEM').asInteger := tipoarq; // cta_centro = 1
        if Ent_Sai = 1 then
          begin
            FieldbyName('ENTRADA').asCurrency := Valor;
            FieldbyName('SALDO').asCurrency := Valor;
          end
        else
          begin
            FieldbyName('SAIDA').asCurrency := Valor;
            FieldbyName('SALDO').asCurrency := 0 - Valor;
          end;
        post;
      end;

  end;

var
  i, j, z: Integer;
  ind1, ind2, ind3: Integer;
  ponto: TPoint;
  ObjFinAprop: TOBJFIN_APROP;
  tconta: String;
  objReg: TOBJReg;
  RegCentro: TRegCentro;
  RegEstoque: TRegEstoque;
  RegMovFin: TRegMovFin;
  ObjSint: TObjSint;

begin
  result := false;

  with TableProv do
    begin
      if active = false then
        active := true;
      indexName := 'IPROREL1';
      indexdefs.Update;
      for z := 0 to ListAprop.Count - 1 do
        begin
          ObjFinAprop := TOBJFIN_APROP(ListAprop.Objects[z]);
          if ObjFinAprop.ListObjReg.Count = 0 then
            begin
              next;
              continue;

            end
          else
            begin
              for i := 0 to ObjFinAprop.ListObjReg.Count - 1 do
                begin
                  objReg := ObjFinAprop.ListObjReg[i];
                  for j := 0 to objReg.ListReg.Count - 1 do
                    begin
                      if objReg.Aprop_Est = 1 then
                        begin
                          RegCentro := objReg.ListReg[j];

                          PesqeGrave(TableProv, RegCentro.SETOR,
                            RegCentro.Centro, RegCentro.NUM, RegCentro.CODSER,
                            RegCentro.Tipo, objReg.Aprop_Est,
                            ObjFinAprop.Ent_Sai, RegCentro.ValorCalc,
                            RegCentro.Quant, RegCentro.Historico)
                        end
                      else if objReg.Aprop_Est = 2 then
                        begin
                          RegEstoque := objReg.ListReg[j];
                          if RegEstoque.SETOR <> '' then
                            begin
                              PesqeGrave(TableProv, RegEstoque.SETOR,
                                RegEstoque.Centro, RegEstoque.NUM_mod,
                                RegEstoque.CODSER, 2, objReg.Aprop_Est,
                                ObjFinAprop.Ent_Sai, RegEstoque.ValorCalc,
                                RegEstoque.Quant, '')
                            end
                          else
                            begin
                              next;
                              continue;
                              { tconta := 'Almox:'+RegEstoque.Deposito;
                                setkey;
                                FieldbyName('CONTA').asString := tconta;
                                if not GotoKey then
                                begin
                                Append;
                                FieldbyName('CONTA').asString := tconta;
                                FieldbyName('SAIDA').asCurrency := 0;
                                FieldbyName('ORIGEM').asInteger := ObjReg.Aprop_Est;

                                end
                                else
                                Edit;
                                if ObjFinAprop.Ent_Sai = 1 then
                                FieldbyName('ENTRADA').asCurrency := FieldbyName('ENTRADA').asCurrency + RegEstoque.ValorCalc
                                else
                                FieldbyName('SAIDA').asCurrency := FieldbyName('SAIDA').asCurrency + RegEstoque.ValorCalc;
                                post; }
                            end;
                        end;
                    end;
                end;
            end;
        end;
    end;
  result := true;
end;

function TGerencialRelat.PreencheTabProv: boolean;

  function PesqeGrave(oTable: TAdoDataSet;
    tsetor, tcentro, tnum, tcodser: string; ttipomov, tipoarq, Ent_Sai: Integer;
    Valor: double; thistorico: string): boolean;
  var
    tconta: string;
  begin
    result := true;
    if Valor = 0 then
      exit;

    with oTable do
      begin
        tconta := complete(tsetor, 2) + complete('', 13);
        Filter := 'CONTA = ''' + tconta + '''';
        Filtered := true;
        // FieldbyName('CONTA').asString := tconta;
        if REcordCount < 1 then
          begin
            Append;
            FieldbyName('CONTA').asString := tconta;
            FieldbyName('SAIDA').asCurrency := 0;
            FieldbyName('ENTRADA').asCurrency := 0;
            FieldbyName('ORIGEM').asInteger := tipoarq;
            FieldbyName('SETOR').asString := tsetor;

          end
        else
          Edit;

        if Ent_Sai = 1 then
          FieldbyName('ENTRADA').asCurrency := FieldbyName('ENTRADA')
            .asCurrency + Valor
        else
          FieldbyName('SAIDA').asCurrency := FieldbyName('SAIDA')
            .asCurrency + Valor;
        post;

        tconta := complete(tsetor, 2) + complete(tcentro, 4) + complete('', 9);

        if trim(tcentro) <> '' then
          begin
            Filter := 'CONTA = ''' + tconta + '''';
            Filtered := true;

            // setkey;
            // FieldbyName('CONTA').asString := tconta;
            if REcordCount < 1 then
              begin
                Append;
                FieldbyName('CONTA').asString := tconta;
                FieldbyName('SAIDA').asCurrency := 0;
                FieldbyName('ENTRADA').asCurrency := 0;
                FieldbyName('SETOR').asString := tsetor;
                FieldbyName('CENTRO').asString := tcentro;
                FieldbyName('ORIGEM').asInteger := tipoarq;
              end
            else
              Edit;
            if Ent_Sai = 1 then
              FieldbyName('ENTRADA').asCurrency := FieldbyName('ENTRADA')
                .asCurrency + Valor
            else
              FieldbyName('SAIDA').asCurrency := FieldbyName('SAIDA')
                .asCurrency + Valor;
            post;
          end;

        tconta := complete(tsetor, 2) + complete(tcentro, 4) + complete(tnum, 3)
          + complete('', 7);

        if trim(tnum) <> '' then
          begin
            Filter := 'CONTA = ''' + tconta + '''';
            Filtered := true;

            if REcordCount < 1 then
              begin
                Append;
                FieldbyName('CONTA').asString := tconta;
                FieldbyName('SAIDA').asCurrency := 0;
                FieldbyName('ENTRADA').asCurrency := 0;
                FieldbyName('SETOR').asString := tsetor;
                FieldbyName('CENTRO').asString := tcentro;
                FieldbyName('NUM_MOD').asString := tnum;
                FieldbyName('ORIGEM').asInteger := tipoarq;
                FieldbyName('HISTORICO').asString := thistorico; //
              end
            else
              Edit;
            if Ent_Sai = 1 then
              FieldbyName('ENTRADA').asCurrency := FieldbyName('ENTRADA')
                .asCurrency + Valor
            else
              FieldbyName('SAIDA').asCurrency := FieldbyName('SAIDA')
                .asCurrency + Valor;
            post;
          end;

        tconta := complete(tsetor, 2) + complete(tcentro, 4) + complete(tnum, 3)
          + complete(tcodser, 3) + '   ';

        if trim(tcodser) <> '' then
          begin
            Filter := 'CONTA = ''' + tconta + '''';
            Filtered := true;
            if REcordCount < 1 then
              begin
                Append;
                FieldbyName('CONTA').asString := tconta;
                FieldbyName('SAIDA').asCurrency := 0;
                FieldbyName('ENTRADA').asCurrency := 0;
                FieldbyName('SETOR').asString := tsetor;
                FieldbyName('CENTRO').asString := tcentro;
                FieldbyName('NUM_MOD').asString := tnum;
                FieldbyName('CODSER').asString := tcodser;
                FieldbyName('ORIGEM').asInteger := tipoarq;
                FieldbyName('HISTORICO').asString := thistorico; //
              end
            else
              Edit;
            if Ent_Sai = 1 then
              FieldbyName('ENTRADA').asCurrency := FieldbyName('ENTRADA')
                .asCurrency + Valor
            else
              FieldbyName('SAIDA').asCurrency := FieldbyName('SAIDA')
                .asCurrency + Valor;
            post;
          end;

        tconta := complete(tsetor, 2) + complete(tcentro, 4) + complete(tnum, 3)
          + complete(tcodser, 3) + complete(inttostr(ttipomov), 3);

        if (ttipomov <> 0) then
          begin
            Filter := 'CONTA = ''' + tconta + '''';
            Filtered := true;
            if REcordCount < 1 then
              begin
                Append;
                FieldbyName('CONTA').asString := tconta;
                FieldbyName('SAIDA').asCurrency := 0;
                FieldbyName('ENTRADA').asCurrency := 0;
                FieldbyName('SETOR').asString := tsetor;
                FieldbyName('CENTRO').asString := tcentro;
                FieldbyName('NUM_MOD').asString := tnum;
                FieldbyName('CODSER').asString := tcodser;
                FieldbyName('ICODSER').asInteger := ttipomov;
                FieldbyName('ORIGEM').asInteger := tipoarq;
                FieldbyName('HISTORICO').asString := thistorico; //
              end
            else
              Edit;
            if Ent_Sai = 1 then
              FieldbyName('ENTRADA').asCurrency := FieldbyName('ENTRADA')
                .asCurrency + Valor
            else
              FieldbyName('SAIDA').asCurrency := FieldbyName('SAIDA')
                .asCurrency + Valor;
            post;
          end;
        Filtered := false;

      end;

  end;

var

  i, j, z: Integer;
  ind1, ind2, ind3: Integer;
  ponto: TPoint;
  ObjFinAprop: TOBJFIN_APROP;
  tconta: String;
  objReg: TOBJReg;
  RegCentro: TRegCentro;
  RegEstoque: TRegEstoque;
  RegMovFin: TRegMovFin;
  ObjSint: TObjSint;

  oQuery: TAdoDataSet;

  str: string;

begin
  result := false;

  with TableProv do
    begin
      // if active = false then
      // active := true;
      // indexName := 'IPROREL1';
      // indexdefs.Update;
      if not ISoTrabCLT then
        begin
          for z := 0 to ListAprop.Count - 1 do
            begin
              ObjFinAprop := TOBJFIN_APROP(ListAprop.Objects[z]);
              if ObjFinAprop.ListObjReg.Count = 0 then
                begin
                  if (not IForaNoLanc) then
                    begin
                      Filter := 'CONTA = ''' + 'NLanc' +
                        ObjFinAprop.RegMovFin.Conta + '''';
                      Filtered := true;
                      if REcordCount < 1 then
                        begin
                          Append;
                          FieldbyName('CONTA').asString := 'NLanc' +
                            ObjFinAprop.RegMovFin.Conta;
                          FieldbyName('SAIDA').asCurrency := 0;
                          FieldbyName('ENTRADA').asCurrency := 0;
                          FieldbyName('ORIGEM').asInteger := 0;
                        end
                      else
                        Edit;
                      if ObjFinAprop.Ent_Sai = 1 then
                        FieldbyName('ENTRADA').asCurrency :=
                          FieldbyName('ENTRADA').asCurrency +
                          ObjFinAprop.RegMovFin.Valor
                      else
                        FieldbyName('SAIDA').asCurrency := FieldbyName('SAIDA')
                          .asCurrency + ObjFinAprop.RegMovFin.Valor;
                      post;
                    end;
                end
              else
                begin
                  for i := 0 to ObjFinAprop.ListObjReg.Count - 1 do
                    begin
                      objReg := ObjFinAprop.ListObjReg[i];
                      for j := 0 to objReg.ListReg.Count - 1 do
                        begin
                          if objReg.Aprop_Est = 1 then
                            begin
                              RegCentro := objReg.ListReg[j];
                              PesqeGrave(TableProv, RegCentro.SETOR,
                                RegCentro.Centro, RegCentro.NUM,
                                RegCentro.CODSER, RegCentro.Tipo,
                                objReg.Aprop_Est, ObjFinAprop.Ent_Sai,
                                RegCentro.ValorCalc, RegCentro.Historico)
                            end
                          else if objReg.Aprop_Est = 2 then
                            begin
                              RegEstoque := objReg.ListReg[j];
                              if RegEstoque.SETOR <> '' then
                                begin
                                  PesqeGrave(TableProv, RegEstoque.SETOR,
                                    RegEstoque.Centro, RegEstoque.NUM_mod,
                                    RegEstoque.CODSER, 2, objReg.Aprop_Est,
                                    ObjFinAprop.Ent_Sai,
                                    RegEstoque.ValorCalc, '')
                                end
                              else
                                begin
                                  tconta := 'Almox:' + RegEstoque.DEPOSITO;
                                  Filter := 'CONTA = ''' + tconta + '''';
                                  Filtered := true;
                                  if REcordCount < 1 then
                                    begin
                                      Append;
                                      FieldbyName('CONTA').asString := tconta;
                                      FieldbyName('SAIDA').asCurrency := 0;
                                      FieldbyName('ORIGEM').asInteger :=
                                        objReg.Aprop_Est;

                                    end
                                  else
                                    Edit;
                                  if ObjFinAprop.Ent_Sai = 1 then
                                    FieldbyName('ENTRADA').asCurrency :=
                                      FieldbyName('ENTRADA').asCurrency +
                                      RegEstoque.ValorCalc
                                  else
                                    FieldbyName('SAIDA').asCurrency :=
                                      FieldbyName('SAIDA').asCurrency +
                                      RegEstoque.ValorCalc;
                                  post;
                                end;
                            end;
                        end;
                    end;
                end;
            end;
        end;
    end;
  result := true;

  ///
  if (ITrabCLT or ISoTrabCLT) then
    begin
      oQuery := TAdoDataSet.Create(self);
      { with tableProv do
        begin
        if active = true then active := false;
        active := true;
        end; }

      str := 'SELECT SETOR,CENTRO,NUM_MOD,CODSER, SUM(SALARIO) as tsaL , SUM(GRATIF) as tgratif ,SUM(VLR_HXA) as thxa, SUM(VLR_HXN) as tHXN,  SUM(VLR_HXS) as thxs , SUM(SALFAM) tsalfam, SUM(INSS) as tinss,'
        + ' SUM(QUANT) as QrQuant, SUM(EDUC) as teduc, SUM(TERC) as tTerc, SUM(FGTS) as tfgts'
        + '  FROM CLTFOLHA' + ' where ' + ' ( DATA <= CTOD(''' +
        FormatDateTime('mm/dd/yyyy', Data2Fin) + ''')) ' +
        ' and ( DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy', Data1Fin) +
        ''') )' + ' group by Setor,Num_mod,CodSer,Centro' +
        ' order by Setor,Num_mod,Codser,Centro';
      oQuery := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', oQuery);
      with oQuery do
        begin

          while not eof do
            begin
              if not IEncargos then
                PesqeGrave(TableProv, oQuery.FieldbyName('SETOR').asString,
                  oQuery.FieldbyName('CENTRO').asString,
                  oQuery.FieldbyName('NUM_MOD').asString,
                  oQuery.FieldbyName('CODSER').asString, 4, 1, 2,
                  oQuery.FieldbyName('tSAL').asFloat +
                  oQuery.FieldbyName('tHXA').asFloat +
                  oQuery.FieldbyName('tHXN').asFloat +
                  oQuery.FieldbyName('tHXS').asFloat +
                  (oQuery.FieldbyName('tsalfam').asFloat -
                  oQuery.FieldbyName('tinss').asFloat), '')
              else
                begin
                  if not IEncargosSeparados then
                    PesqeGrave(TableProv, oQuery.FieldbyName('SETOR').asString,
                      oQuery.FieldbyName('CENTRO').asString,
                      oQuery.FieldbyName('NUM_MOD').asString,
                      oQuery.FieldbyName('CODSER').asString, 4, 1, 2,
                      oQuery.FieldbyName('tSAL').asFloat +
                      oQuery.FieldbyName('tgratif').asFloat +
                      oQuery.FieldbyName('tHXA').asFloat +
                      oQuery.FieldbyName('tHXN').asFloat +
                      oQuery.FieldbyName('tHXS').asFloat +
                      (oQuery.FieldbyName('tsalfam').asFloat -
                      oQuery.FieldbyName('tinss').asFloat) +
                      (oQuery.FieldbyName('tinss').asFloat +
                      oQuery.FieldbyName('tterc').asFloat -
                      oQuery.FieldbyName('tinss').asFloat) +
                      oQuery.FieldbyName('tfgts').asFloat, '')
                  else
                    begin
                      PesqeGrave(TableProv, oQuery.FieldbyName('SETOR')
                        .asString, oQuery.FieldbyName('CENTRO').asString,
                        oQuery.FieldbyName('NUM_MOD').asString,
                        oQuery.FieldbyName('CODSER').asString, 4, 1, 2,
                        oQuery.FieldbyName('tSAL').asFloat +
                        oQuery.FieldbyName('tgratif').asFloat +
                        oQuery.FieldbyName('tHXA').asFloat +
                        oQuery.FieldbyName('tHXN').asFloat +
                        oQuery.FieldbyName('tHXS').asFloat +
                        (oQuery.FieldbyName('tsalfam').asFloat -
                        oQuery.FieldbyName('tinss').asFloat), '');
                      PesqeGrave(TableProv, oQuery.FieldbyName('SETOR')
                        .asString, oQuery.FieldbyName('CENTRO').asString,
                        oQuery.FieldbyName('NUM_MOD').asString,
                        oQuery.FieldbyName('CODSER').asString, 5, 1, 2,
                        (oQuery.FieldbyName('tinss').asFloat +
                        oQuery.FieldbyName('tterc').asFloat -
                        oQuery.FieldbyName('tinss').asFloat) +
                        oQuery.FieldbyName('tfgts').asFloat, '');
                    end;
                end;
              oQuery.next;
            end;

        end;
      oQuery.Destroy;
    end;
end;

procedure TGerencialRelat.FiltroFinanBreve(oPagar, oReceber: TAdoFiltroEspecial;
  tdata1, tdata2: TDateTime);
var
  i, j: Integer;
  tret, tret1, tret2: boolean;
  BMark: TBookMark;
  str: string;
begin

  with oReceber do
    begin
      // ListRecord.Clear;
      oTable.DisableControls;
    end;

  with oPagar do
    begin
      // ListRecord.Clear;
      oTable.DisableControls;
    end;

  // preciso começar percorrendo a tabela MOVFIN para identificar os MOV_ID na tabela auxxiliar
  // para ajudar a pesquisa verifica a partir da data
  //
  if (tdata2 = null) or (tdata2 < tdata1) then
    tdata2 := tdata1;

  str := ' (DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata1) +
    ''') ) AND (DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata2) +
    ''') ) ' + ' AND (TP_FIN = .t.)  AND (TIPO = ''R'') ';

  oReceber.oTable := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '',
    oReceber.oTable);

  str := ' (DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata1) +
    ''') ) AND (DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata2) +
    ''') ) ' + ' AND (TP_FIN = .t.)  AND (TIPO = ''P'') ';

  oPagar.oTable := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '',
    oPagar.oTable);

end;




// PARA o RELATORIO GERENCIAL

{

  Function TGerencialRelat.AbrePrevisaoRelatorio:boolean;
  Function TGerencialRelat.CrieTabPrevGerencial:boolean;
  function TGerencialRelat.PreparePrevCompleto:boolean; // Gerencial
}

function TGerencialRelat.AbrePrevisaoRelatorio: boolean;
begin
  if not CrieTabPrevGerencial then
    exit;
  try
    PreparePrevCompleto
  except
    result := false;
    ShowMessage('Problemas no Sintetico');
    exit;
  end;
  result := true;

end;

Function TGerencialRelat.CrieTabPrevGerencial: boolean;
begin
  result := false;
  with TableProv do
    begin
      try
        Name := 'PREVREL2.DBF';
        RecordSet := nil;
        Fields.Clear;
        with FieldDefs do
          begin
            Clear;
            Add('DATA', ftDAte, 0, false);
            Add('ANOMES', ftString, 6, false);
            Add('QUADRA', ftString, 3, false);
            Add('DBCR', ftString, 1, false);
            Add('ORIGEM', ftSmallInt, 0, false); // origem
            // 0 - Pag/Rec não apropriado
            // 1 - Aprop Gerencial (ctacentro)
            // 2 - aPROP mOVeST (COMPRA)
            // 3 - aPROP Contabil
            // 4 - CLT
            // 5 - COOP
            // 6 - Associados
            Add('SAIDA', ftFloat, 0, false);
            Add('ENTRADA', ftFloat, 0, false);
            Add('SALDO', ftFloat, 0, false);
            Add('QUANT', ftFloat, 0, false);
            Add('ENCARGOS', ftFloat, 0, false);
            Add('NEGOCIO', ftSmallInt, 0, false);
            Add('SETOR', ftString, 2, false);
            Add('CENTRO', ftString, 4, false);
            Add('NUM_MOD', ftString, 2, false);
            Add('CODSER', ftString, 3, false);
            Add('CULT', ftString, 3, false);
            // coorresponde à PROD no modelo.dbf
            Add('PROD', ftString, 3, false);
            // coorresponde à CULT no modelo.dbf
            Add('NATUREZA', ftString, 13, false); // Invest, custeio,man.in
            Add('ICODSER', ftiNTEGER, 0, false); // insumo, m.o.
            // Add( 'HISTORICO',ftString,70,false);
            Add('AREA', ftFloat, 0, false);

            Add('PROD_ANT1', ftFloat, 0, false);
            Add('PARC_ANT1', ftFloat, 0, false);
            Add('AREA_ANT1', ftFloat, 0, false);

            Add('PROD_ANT2', ftFloat, 0, false);
            Add('PARC_ANT2', ftFloat, 0, false);
            Add('AREA_ANT2', ftFloat, 0, false);

          end;

        CreateDataSet;

      except

        ShowMessage('Erro ao Criar Tabela' + Name);
        exit;
      end;

    end;
  result := true;
end;

function TGerencialRelat.PreparePrevCompleto: boolean; // Gerencial

  function PesqeGrave(oTable: TAdoDataSet; tsetor, tcentro, tquadra, tnum,
    tcodser, anomes: string; ttipomov, tipoarq, Ent_Sai: Integer;
    Valor, tquant: double; tproduto: string; totarea: double): boolean;
  var
    tconta: string;
  begin
    result := true;
    if Valor = 0 then
      exit;

    with oTable do
      begin
        Append;

        FieldbyName('SAIDA').asCurrency := 0;
        FieldbyName('ENTRADA').asCurrency := 0;
        FieldbyName('SETOR').asString := tsetor;
        FieldbyName('CENTRO').asString := tcentro;
        FieldbyName('NUM_MOD').asString := tnum;
        FieldbyName('CODSER').asString := tcodser;
        FieldbyName('ICODSER').asInteger := ttipomov;
        FieldbyName('ORIGEM').asInteger := tipoarq;
        FieldbyName('PROD').asString := tproduto;

        FieldbyName('quant').asFloat := tquant;
        FieldbyName('area').asFloat := totarea;
        if Ent_Sai = 1 then
          FieldbyName('SAIDA').asCurrency := (Valor * -1)
        else
          FieldbyName('SAIDA').asCurrency := Valor;
        post;
      end;

  end;

  function AltereeGrave(oTable: TAdoDataSet;
    tsetor, tcentro, tquadra, tproduto: string; ttipomov: Integer;
    Valor, tquant, totarea: double): boolean;
  begin
    result := true;
    if Valor = 0 then
      exit;

    with oTable do
      begin
        Filter := '(SETOR = ''' + tsetor + ''') AND ' + '(CENTRO = ''' + tcentro
          + ''') AND ' + '(PROD = ''' + tproduto + ''') ';
        Filtered := true;
        if (REcordCount > 0) then
          begin
            Edit;
            FieldbyName('PARC_ANT1').asFloat := tquant;
            FieldbyName('AREA_ANT1').asFloat := totarea;
            FieldbyName('prod_ant1').asFloat := Valor;
            post;
          end
        else
          begin
            Append;
            FieldbyName('SETOR').asString := tsetor;
            FieldbyName('CENTRO').asString := tcentro;
            FieldbyName('ICODSER').asInteger := ttipomov;

            FieldbyName('PROD').asString := tproduto;
            FieldbyName('PARC_ANT1').asFloat := tquant;
            FieldbyName('AREA_ANT1').asFloat := totarea;
            FieldbyName('prod_ant1').asFloat := Valor;
            post;
          end

      end;

  end;

var

  ano, mes, dia: word;
  i, j, z: Integer;
  ind1, ind2, ind3, entsai, tipomovimento: Integer;
  ponto: TPoint;
  ObjFinAprop: TOBJFIN_APROP;
  tconta: String;
  objReg: TOBJReg;
  RegCentro: TRegCentro;
  RegEstoque: TRegEstoque;
  RegMovFin: TRegMovFin;
  ObjSint: TObjSint;
  oQuery: TAdoDataSet;
  QrAreas: TAdoDataSet;
  tset, tgleba, tprod: string;
  tquant, tvalor, totprod, totparceria, totarea, tpreco, tquant_pa, tquant_fr,
    tquant_ri: double;
  tdata: Tdate;
  MesesAno, Produtos: TStrings;
  DataMensal: TMeses;
  oProd: TobjProd;
  str: string;
  odadosParceiro: TDadosParceiro;
begin

  odadosParceiro := TDadosParceiro.Create();

  result := false;

  result := true;
  oQuery := TAdoDataSet.Create(self);

  // Periodos para saber os preços
  MesesAno := TSTringList.Create;

  tdata := Data1Fin;
  while tdata <= Data2Fin do
    begin
      DecodeDate(tdata, ano, mes, dia);
      DataMensal := TMeses.Create;
      DataMensal.dataini := tdata;
      DataMensal.datafim := UltimodiaMes(tdata);
      MesesAno.AddObject(FormatDateTime('yyyymm', tdata), DataMensal);
      INC(mes, 1);
      IF mes > 12 then
        begin
          mes := 1;
          INC(ano, 1);
        end;
      tdata := EncodeDate(ano, mes, 1);
    end;

  for i := 0 to MesesAno.Count - 1 do
    begin
      str := 'SELECT SETOR,GLEBA,QUA,NUM_MOD,chave, CODSER,Tipomov.GRUPO as Grupo,DBCR, SUM(VALOR) as tval , SUM(QUANT) as tQUANT '
        + '  FROM LANCPRG, TIPOMOV ' +
        ' WHERE (Lancprg.ICODSER = tipomov.tpmov) ' + ' and ' +
        '(DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
        TMeses(MesesAno.Objects[i]).datafim) + ''') ) ' +
        ' and (DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy',
        TMeses(MesesAno.Objects[i]).dataini) + ')) and ( ARQ = 22) ' +
        ' group by Setor,Gleba,QUA,Num_mod,Chave,CodSer,TipoMov.GRUPO,DBCR ' +
        ' order by Setor,Gleba,QUA,Num_mod,Chave,Codser,tipoMov.GRUPO,DBCR ';
      oQuery := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', oQuery);
      while not eof do
        begin
          tvalor := oQuery.FieldbyName('Tval').asFloat;
          tquant := oQuery.FieldbyName('Tquant').asFloat;
          if (tvalor = 0) and (tquant <> 0) then
            begin
              tpreco := PrecoItemsPrg(oQuery.FieldbyName('NUM_MOD').asString,
                '22', oQuery.FieldbyName('chave').asString,
                oQuery.FieldbyName('CODSER').asString,
                TMeses(MesesAno.Objects[i]).dataini, oQuery.FieldbyName('SETOR')
                .asString, oQuery.FieldbyName('GLEBA').asString);
              if (tpreco = 0) then
                ShowMessage('Falta Preco p/:' + 'Setor:' +
                  oQuery.FieldbyName('SETOR').asString + ' Gleba:' +
                  oQuery.FieldbyName('gleba').asString + 'Modelo:' +
                  oQuery.FieldbyName('NUM_MOD').asString + ' CodSer: ' +
                  oQuery.FieldbyName('chave').asString)
              else
                tvalor := ptround(tpreco * tquant, 2);
            end;
          // Poderei colocar todos os créditos como 21
          if (oQuery.FieldbyName('DBCR').asString = 'C') then
            begin
              entsai := 1;
              tipomovimento := 21;
            end
          else
            begin
              entsai := 2;
              tipomovimento := oQuery.FieldbyName('GRUPO').asInteger;
              if tipomovimento = 0 then
                tipomovimento := 4; // servicos
            end;

          PesqeGrave(TableProv, oQuery.FieldbyName('SETOR').asString,
            oQuery.FieldbyName('gleba').asString, oQuery.FieldbyName('QUA')
            .asString, oQuery.FieldbyName('NUM_MOD').asString,
            oQuery.FieldbyName('chave').asString,
            FormatDateTime('yyyymm', TMeses(MesesAno.Objects[i]).dataini),
            tipomovimento, 4, entsai, tvalor, tquant, '', 0);

          oQuery.next;
        end;
      // active := false;

    end;
  // Params.Clear;
  // SQL.Clear;

  with oQuery do
    begin
      { active := false;
        DataBaseName := 'DBTRABALHO';
        Params.Clear;
        Params.CreateParam(ftDAte, 'PDATA1', ptunKnown);
        Params.CreateParam(ftDAte, 'PDATA2', ptunKnown);
        With SQL do
        begin
        Clear;
        Add('SELECT SETOR,GLEBA,QUA,NUM_MOD,chave, CODSER, SUM(VALOR) as tval , SUM(QUANT) as tQUANT');
        Add('  FROM LANCPRG');
        Add(' where ');
        Add(' ( DATA <= :PDATA2)');
        Add(' and ( DATA >= :PDATA1)');
        // Add(' and ( DBCR = ''D'') ');
        Add(' and ( ARQ = 50) ');
        Add(' group by Setor,Gleba,QUA,Num_mod,Chave,CodSer ');
        Add(' order by Setor,Gleba,QUA,Num_mod,Chave,Codser ');
        end;
      }
      for i := 0 to MesesAno.Count - 1 do
        begin
          str := 'SELECT SETOR,GLEBA,QUA,NUM_MOD,chave, CODSER, SUM(VALOR) as tval , SUM(QUANT) as tQUANT'
            + ' FROM LANCPRG ' + ' WHERE(DATA <= CTOD(''' +
            FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[i]).datafim) +
            ''') ) ' + ' and (DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy',
            TMeses(MesesAno.Objects[i]).dataini) + ')) and ( ARQ = 50) ' +
            ' group by  Setor,Gleba,QUA,Num_mod,Chave,CodSer ' +
            ' order by  Setor,Gleba,QUA,Num_mod,Chave,CodSer ';
          oQuery := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', oQuery);
          // ParambyName('PDATA1').asDate := TMeses(MesesAno.Objects[i]).dataini;
          // ParambyName('PDATA2').asDate := TMeses(MesesAno.Objects[i]).datafim;
          // active := true;
          // First;
          while not eof do
            begin
              tvalor := oQuery.FieldbyName('Tval').asFloat;
              tquant := oQuery.FieldbyName('Tquant').asFloat;
              if (tvalor = 0) and (tquant <> 0) then
                begin
                  tpreco := PrecoItemsPrg(oQuery.FieldbyName('NUM_MOD')
                    .asString, '22', oQuery.FieldbyName('chave').asString,
                    oQuery.FieldbyName('CODSER').asString,
                    TMeses(MesesAno.Objects[i]).dataini,
                    oQuery.FieldbyName('SETOR').asString,
                    oQuery.FieldbyName('GLEBA').asString);
                  if (tpreco = 0) then
                    ShowMessage('Falta Preco p/:' + 'Setor:' +
                      oQuery.FieldbyName('SETOR').asString + ' Gleba:' +
                      oQuery.FieldbyName('gleba').asString + 'Modelo:' +
                      oQuery.FieldbyName('NUM_MOD').asString + ' CodSer: ' +
                      oQuery.FieldbyName('chave').asString)
                  else
                    tvalor := ptround(tpreco * tquant, 2);
                end;
              PesqeGrave(TableProv, oQuery.FieldbyName('SETOR').asString,
                oQuery.FieldbyName('gleba').asString, oQuery.FieldbyName('QUA')
                .asString, oQuery.FieldbyName('NUM_MOD').asString,
                oQuery.FieldbyName('CHAVE').asString,
                FormatDateTime('yyyymm', TMeses(MesesAno.Objects[i]).dataini),
                2, 4, 2, tvalor, tquant, '', 0);

              oQuery.next;
            end;
          active := false;

        end;
    end;







  // receita 21

  {
    Todo Tipo de Credito

    // (tipo = 21)
  }
  { oQuery := TQuery.Create(self);
    with tableProv do
    begin
    if active = true then active := false;
    active := true;
    end;
    with oQuery do
    begin
    active := false;
    DataBaseName := 'DBESCRITOR';
    Params.Clear;
    Params.CreateParam(ftDate,'PDATA1',ptunKnown);
    Params.CreateParam(ftDate,'PDATA2',ptunKnown);
    With SQL do
    begin
    Clear;
    Add('SELECT SETOR,GLEBA,NUM_MOD,CODSER , SUM(VALOR) as tval ');
    Add('  FROM CTACENTR');
    add(' inner join ":DBTRABALHO:TIPOMOV" tipomov on (ctacentr.icodser = tipomov.tpmov) ');
    Add(' where ');
    Add(' ( DATA <= :PDATA2)');
    Add(' and ( DATA >= :PDATA1)');
    Add(' and ( DBCR = ''C'') ');
    //   Add(' and ( GRUPO = 5 ) ');
    Add(' group by Setor,Gleba,Num_mod,CodSer ');
    Add(' order by Setor,Gleba,Num_mod,Codser ');
    end;
    ParambyName('PDATA1').asDate := DAta1Fin;
    ParambyName('PDATA2').asDate := DAta2Fin;
    active := true;
    first;
    while not eof do
    begin
    PesqeGrave(TableProv,oQuery.FieldbyName('SETOR').asString,oQuery.FieldbyName('GLEBA').asString,oQuery.FieldbyName('NUM_MOD').asString,
    oQuery.FieldbyName('CODSER').asString,21,2,1,oQuery.FieldbyName('tval').asFloat,0 ,'',0);
    oquery.Next;
    end;
    active := false;
    Params.Clear;
    Sql.Clear;
    end;
    oQuery.Destroy;



    ////

    // Grupo RATEIO DB E CR
    {
    todos os tipo de rateio

    // (tipo = 11) e 21
  }
  { oQuery := TQuery.Create(self);
    with tableProv do
    begin
    if active = true then active := false;
    active := true;
    end;
    with oQuery do
    begin
    active := false;
    DataBaseName := 'DBTRABALHO';
    Params.Clear;
    Params.CreateParam(ftDate,'PDATA1',ptunKnown);
    Params.CreateParam(ftDate,'PDATA2',ptunKnown);
    With SQL do
    begin
    Clear;
    Add('SELECT SETOR,CENTRO,NUM_MOD,CODSER,SETOR_CRE,CENTRO_CRE,NUM_MOD_CR,CODSER_CRE,SUM(VLR_FR) as tval_Fr ,SUM(VLR_PA) as tval_Pa');
    Add('  FROM RATEIODB');
    Add(' where ');
    Add(' ( DATA <= :PDATA2)');
    Add(' and ( DATA >= :PDATA1)');
    Add(' group by Setor,Centro,Num_mod,CodSer,SETOR_CRE,CENTRO_CRE,NUM_MOD_CR,CODSER_CRE ');
    Add(' order by Setor,Centro,Num_mod,Codser,SETOR_CRE,CENTRO_CRE,NUM_MOD_CR,CODSER_CRE ');
    end;
    ParambyName('PDATA1').asDate := DAta1Fin;
    ParambyName('PDATA2').asDate := DAta2Fin;
    active := true;
    first;
    while not eof do
    begin
    if (oQuery.FieldbyName('tval_fr').asFloat <> 0) then
    begin
    PesqeGrave(TableProv,oQuery.FieldbyName('SETOR').asString,oQuery.FieldbyName('CENTRO').asString,oQuery.FieldbyName('NUM_MOD').asString,
    oQuery.FieldbyName('CODSER').asString,11,2,2,oQuery.FieldbyName('tval_fr').asFloat,0 ,'',0);
    PesqeGrave(TableProv,oQuery.FieldbyName('SETOR_CRE').asString,oQuery.FieldbyName('CENTRO_CRE').asString,oQuery.FieldbyName('NUM_MOD_CR').asString,
    oQuery.FieldbyName('CODSER_CRE').asString,11,2,1,oQuery.FieldbyName('tval_fr').asFloat,0 ,'',0);
    end;
    if (oQuery.FieldbyName('tval_Pa').asFloat <> 0) then
    PesqeGrave(TableProv,oQuery.FieldbyName('SETOR_CRE').asString,oQuery.FieldbyName('CENTRO_CRE').asString,oQuery.FieldbyName('NUM_MOD_CR').asString,
    oQuery.FieldbyName('CODSER_CRE').asString,21,2,1,oQuery.FieldbyName('tval_Pa').asFloat,0 ,'',0);
    oquery.Next;
    end;
    active := false;
    Params.Clear;
    Sql.Clear;
    end;
    oQuery.Destroy;


  }

  /// // Pesquisas Para a Producao e Produtividade das Áreas

  Produtos := TSTringList.Create;
  dmAdoFinan.AtualQuery('CATPROD');
  with dmAdoFinan.QrCatProd do
    begin
      Filtered := false;
      First;
      while not eof do
        begin
          { if FieldbyName('COD').isnull then
            begin
            next;
            continue;
            end; }
          oProd := TobjProd.Create;
          oProd.cod := FieldbyName('COD').asString;
          oProd.Natura := FieldbyName('NATURA').asString;
          oProd.Unid_bene := FieldbyName('Unid_Bene').asString;
          oProd.Conversao := FieldbyName('Conversao').asFloat;
          oProd.Parceria := FieldbyName('Parceria').asFloat;
          oProd.Reinvest := FieldbyName('Reinvest').asFloat;
          Produtos.AddObject(FieldbyName('COD').asString, oProd);
          next;
        end;

    end;

  QrAreas := TAdoDataSet.Create(self);
  QrAreas := DevolveQuery('SELECT QUA,HA,AIR,CENT FROM AREAS',
    dmAdoFinan.PATH_TRABALHO, '', QrAreas);
  with oQuery do
    begin
      for i := 0 to MesesAno.Count - 1 do
        begin
          str := 'Select Glebas.Setor as Setor,Quadras.Gleba as Gleba,Qua,CHAVE  , SUM(QUANT) as tprod '
            + ' FROM LANCPRG , QUADRAS, GLEBAS ' +
            ' WHERE  (LANCPRG.QUA = Quadras.QUA)' +
            ' AND  (Quadras.Gleba = Glebas.Cod)' + ' AND (DATA BETWEEN CTOD('''
            + FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[i]).dataini)
            + ''')  ' + ' and  CTOD(''' + FormatDateTime('mm/dd/yyyy',
            TMeses(MesesAno.Objects[i]).datafim) + ')) and ( ARQ = 10) ' +
            ' and (alltrim(dtos(Quadras).FIM) = '''')' +
            ' and (alltrim(dtos(Glebas).FIM) = '''')' +
            ' group by glebas.setor,Quadras.Gleba,Qua,chave ' +
            ' order by glebas.setor,Quadras.Gleba,Qua,chave ';

          oQuery := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', oQuery);

          while not eof do
            begin
              tset := FieldbyName('SETOR').asString;
              tgleba := FieldbyName('GLEBA').asString;
              tprod := FieldbyName('Chave').asString;
              if Produtos.IndexOf(tprod) <> -1 then
                begin
                  while (not eof) and (tset = FieldbyName('SETOR').asString) and
                    (tgleba = FieldbyName('GLEBA').asString) and
                    (tprod = FieldbyName('CHAVE').asString) do
                    begin
                      totprod := FieldbyName('tprod').asFloat;
                      tquant_pa := 0;
                      tquant_ri := 0;
                      tquant_fr := 0;
                      odadosParceiro.VerifiqueParceria
                        (FieldbyName('QUA').asString,
                        FieldbyName('GLEBA').asString,
                        FieldbyName('CHAVE').asString, Data1Fin);
                      if (odadosParceiro.EParceiro = true) then
                        begin
                          if TobjProd(Produtos.Objects[Produtos.IndexOf(tprod)])
                            .Parceria <> 0 then
                            tquant_pa :=
                              ptround(totprod *
                              (TobjProd(Produtos.Objects[Produtos.IndexOf(tprod)
                              ]).Parceria / 100), 3);

                          if TobjProd(Produtos.Objects[Produtos.IndexOf(tprod)])
                            .Reinvest <> 0 then
                            begin
                              tquant_ri :=
                                ptround(tquant_pa *
                                (TobjProd(Produtos.Objects
                                [Produtos.IndexOf(tprod)]).Reinvest / 100), 3);
                              tquant_pa := tquant_pa - tquant_ri;
                            end;
                          tquant_fr := (totprod - tquant_pa);
                        end
                      else
                        tquant_fr := totprod;
                      totarea := 0;
                      // totprod := totprod +
                      PesqeGrave(TableProv, tset, tgleba,
                        oQuery.FieldbyName('Qua').asString, '', '',
                        FormatDateTime('yyyymm', TMeses(MesesAno.Objects[i])
                        .dataini), 8, 2, 2, tquant_fr, tquant_pa,
                        tprod, totarea);
                      next;
                    end;
                end
              else
                next;
            end;
          // active := false;
        end;
      // active := false;
      // Params.Clear;
      // SQL.Clear;
    end;
  // oQuery.Destroy;

  { with TableProv do
    begin
    if active = true then
    active := false;
    active := true;
    indexName := 'IPROREL2';
    indexdefs.Update;
    if active = true then
    active := false;
    active := true;

    end;
  }
end;

// Parte do Real

function TGerencialRelat.AbreGerencialRelatorio: boolean;
begin
  if not CrieTabProvGerencial then
    exit;
  try
    PrepareCompleto
  except
    result := false;
    ShowMessage('Problemas no Sintetico');
    exit;
  end;
  result := true;

end;

Function TGerencialRelat.CrieTabProvGerencial: boolean;
begin
  result := false;
  with TableProv do
    begin
      Name := 'PROVREL2';

      RecordSet := nil;
      Fields.Clear;

      with FieldDefs do
        begin
          Clear;
          // Add( 'CONTA',ftString,40,false);
          Add('DBCR', ftString, 1, false);
          Add('ORIGEM', ftSmallInt, 0, false); // origem
          // 0 - Pag/Rec não apropriado
          // 1 - Aprop Gerencial (ctacentro)
          // 2 - aPROP mOVeST (COMPRA)
          // 3 - aPROP Contabil
          // 4 - CLT
          // 5 - COOP
          // 6 - Associados
          Add('SAIDA', ftFloat, 0, false);
          Add('ENTRADA', ftFloat, 0, false);
          Add('SALDO', ftFloat, 0, false);
          Add('QUANT', ftFloat, 0, false);
          Add('ENCARGOS', ftFloat, 0, false);
          Add('NEGOCIO', ftSmallInt, 0, false);
          Add('SETOR', ftString, 2, false);
          Add('CENTRO', ftString, 4, false);
          Add('NUM_MOD', ftString, 2, false);
          Add('CODSER', ftString, 3, false);
          Add('CULT', ftString, 3, false); // coorresponde à PROD no modelo.dbf
          Add('PROD', ftString, 3, false); // coorresponde à CULT no modelo.dbf
          Add('NATUREZA', ftString, 13, false); // Invest, custeio,man.in
          Add('ICODSER', ftiNTEGER, 0, false); // insumo, m.o.
          // Add( 'HISTORICO',ftString,70,false);
          Add('AREA', ftFloat, 0, false);

          Add('PROD_ANT1', ftFloat, 0, false);
          Add('PARC_ANT1', ftFloat, 0, false);
          Add('AREA_ANT1', ftFloat, 0, false);

          Add('PROD_ANT2', ftFloat, 0, false);
          Add('PARC_ANT2', ftFloat, 0, false);
          Add('AREA_ANT2', ftFloat, 0, false);

        end;

      try

        CreateDataSet;
      except
        ShowMessage('Erro ao Criar Tabela' + Name);
        exit;
      end;
      // active := true;

    end;
  result := true;
end;

function TGerencialRelat.PrepareCompleto: boolean; // Gerencial

  function PesqeGrave(oTable: TAdoDataSet;
    tsetor, tcentro, tnum, tcodser: string; ttipomov, tipoarq, Ent_Sai: Integer;
    Valor, tquant: double; tproduto: string; totarea: double): boolean;
  var
    tconta: string;
  begin
    result := true;
    if Valor = 0 then
      exit;

    with oTable do
      begin
        Append;
        FieldbyName('SAIDA').asCurrency := 0;
        FieldbyName('ENTRADA').asCurrency := 0;
        FieldbyName('SETOR').asString := tsetor;
        FieldbyName('CENTRO').asString := tcentro;
        FieldbyName('NUM_MOD').asString := tnum;
        FieldbyName('CODSER').asString := tcodser;
        FieldbyName('ICODSER').asInteger := ttipomov;
        FieldbyName('ORIGEM').asInteger := tipoarq;
        FieldbyName('PROD').asString := tproduto;
        FieldbyName('quant').asFloat := tquant;
        FieldbyName('area').asFloat := totarea;
        if Ent_Sai = 1 then
          FieldbyName('SAIDA').asCurrency := (Valor * -1)
        else
          FieldbyName('SAIDA').asCurrency := Valor;
        post;
      end;

  end;

  function AltereeGrave(oTable: TAdoDataSet; tsetor, tcentro, tproduto: string;
    ttipomov: Integer; Valor, tquant, totarea: double): boolean;
  begin
    result := true;
    if Valor = 0 then
      exit;

    with oTable do
      begin
        Filter := '(SETOR = ''' + tsetor + ''') AND ' + '(CENTRO = ''' + tcentro
          + ''') AND ' + '(PROD = ''' + tproduto + ''') ';
        Filtered := true;
        if REcordCount > 0 then
          begin
            Edit;
            FieldbyName('PARC_ANT1').asFloat := tquant;
            FieldbyName('AREA_ANT1').asFloat := totarea;
            FieldbyName('prod_ant1').asFloat := Valor;
            post;
          end
        else
          begin
            Append;
            FieldbyName('SETOR').asString := tsetor;
            FieldbyName('CENTRO').asString := tcentro;
            FieldbyName('ICODSER').asInteger := ttipomov;

            FieldbyName('PROD').asString := tproduto;
            FieldbyName('PARC_ANT1').asFloat := tquant;
            FieldbyName('AREA_ANT1').asFloat := totarea;
            FieldbyName('prod_ant1').asFloat := Valor;
            post;
          end;
        Filtered := false;
      end;

  end;

var

  ano, mes, dia: word;
  i, j, z: Integer;
  ind1, ind2, ind3: Integer;
  ponto: TPoint;
  ObjFinAprop: TOBJFIN_APROP;
  tconta: String;
  objReg: TOBJReg;
  RegCentro: TRegCentro;
  RegEstoque: TRegEstoque;
  RegMovFin: TRegMovFin;
  ObjSint: TObjSint;
  oQuery: TAdoDataSet;
  QrAreas: TAdoDataSet;
  tset, tgleba, tprod: string;
  totprod, totparceria, totarea: double;
  str: string;
begin

  result := false;

  result := true;
  oQuery := TAdoDataSet.Create(self);

  with oQuery do
    begin

      str := 'SELECT SETOR,CENTRO,NUM_MOD,CODSER, SUM(SALARIO) as tsaL , SUM(GRATIF) as tgratif ,SUM(VLR_HXA) as thxa, SUM(VLR_HXN) as tHXN, '
        + ' SUM(VLR_HXS) as thxs , SUM(SALFAM) tsalfam, SUM(INSS) as tinss,' +
        ' SUM(QUANT) as QrQuant, SUM(EDUC) as teduc, SUM(TERC) as tTerc, SUM(FGTS) as tfgts,'
        + ' SUM(FGTS_FE) as tfgts_fe, SUM(FERIAS) as tferias, SUM(DECIMO) as tdecimo, SUM(FGTS_DEC) as tfgts_dec '
        + '  FROM CLTFOLHA' + ' where ' + ' ( DATA <= CTOD(''' +
        FormatDateTime('mm/dd/yyyy', Data2Fin) + ''')) ' +
        ' and ( DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy', Data1Fin) +
        ''') )' + ' group by Setor,Centro,Num_mod,CodSer' +
        ' order by Setor,Centro,Num_mod,CodSer';
      oQuery := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', oQuery);

      while not eof do
        begin
          PesqeGrave(TableProv, oQuery.FieldbyName('SETOR').asString,
            oQuery.FieldbyName('CENTRO').asString, oQuery.FieldbyName('NUM_MOD')
            .asString, oQuery.FieldbyName('CODSER').asString, 1, 4, 2,
            oQuery.FieldbyName('tSAL').asFloat + oQuery.FieldbyName('tGRATIF')
            .asFloat + oQuery.FieldbyName('tHXA').asFloat +
            oQuery.FieldbyName('tHXN').asFloat + oQuery.FieldbyName('tHXS')
            .asFloat + oQuery.FieldbyName('tfgts').asFloat +
            oQuery.FieldbyName('tferias').asFloat +
            oQuery.FieldbyName('tfgts_fe').asFloat +
            oQuery.FieldbyName('tdecimo').asFloat +
            oQuery.FieldbyName('tfgts_dec').asFloat +
            oQuery.FieldbyName('teduc').asFloat + oQuery.FieldbyName('tterc')
            .asFloat, oQuery.FieldbyName('qrquant').asFloat, '', 0);

          oQuery.next;
        end;
    end;
  oQuery.Destroy;


  // Folha Trabalhadores (tipo = 1)


  // Insumos do Estoque (tipo = 2)

  oQuery := TAdoDataSet.Create(self);
  with oQuery do
    begin
      str := 'SELECT SETOR,GLEBA,NUM_MOD,CODSER, SUM(VLR_FR) as tval, SUM(QUANT_FR) as tquant '
        + '  FROM MOVEST ' + ' where ' + ' ( DATA <= CTOD(''' +
        FormatDateTime('mm/dd/yyyy', Data2Fin) + ''') ) ' +
        ' and ( DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy', Data1Fin) +
        ''') )' + ' and ( TIPO = ''S'') ' + ' and ( TIPO2 = '''') ' +
        ' group by Setor,Gleba,Num_mod,CodSer' +
        ' order by Setor,Gleba,Num_mod,Codser';

      oQuery := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '', oQuery);

      while not eof do
        begin
          PesqeGrave(TableProv, oQuery.FieldbyName('SETOR').asString,
            oQuery.FieldbyName('GLEBA').asString, oQuery.FieldbyName('NUM_MOD')
            .asString, oQuery.FieldbyName('CODSER').asString, 2, 2, 2,
            oQuery.FieldbyName('tval').asFloat, 0, '', 0);
          oQuery.next;
        end;
    end;
  oQuery.Destroy;

  // Pegar os grupos a partir do CTACENTR (lançamento gerenciais)

  // Grupo INSUMOS
  {
    Fertilizantes 11
    Inseticidas 12
    Insumos/Mat  2
    Ração    13
    Combustível 15
    Mat.Divs  10

    // Insumos Lancados Diretos (tipo = 3)
  }
  oQuery := TAdoDataSet.Create(self);
  with oQuery do
    begin

      str := 'SELECT SETOR,GLEBA,NUM_MOD,CODSER, SUM(VALOR) as tval ' +
        '  FROM CTACENTR, TIPOMOV ' +
        ' where ctacentr.icodser = tipomov.tpmov AND ' + ' ( DATA <= CTOD(''' +
        FormatDateTime('mm/dd/yyyy', Data2Fin) + ''') ) ' +
        ' and ( DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy', Data1Fin) +
        ''') )' + ' and ( DBCR = ''D'') ' +
        ' and (( GRUPO = 3) or (ICODSER = 0 ) ) ' +
        ' group by Setor,Gleba,Num_mod,CodSer ' +
        ' order by Setor,Gleba,Num_mod,Codser ';

      // copiar TIPOMOV para PATH_ESCRITOR
      oQuery := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '', oQuery);

      while not eof do
        begin
          PesqeGrave(TableProv, oQuery.FieldbyName('SETOR').asString,
            oQuery.FieldbyName('GLEBA').asString,
            Copy(oQuery.FieldbyName('NUM_MOD').asString, 1, 2),
            oQuery.FieldbyName('CODSER').asString, 3, 2, 2,
            oQuery.FieldbyName('tval').asFloat, 0, '', 0);
          oQuery.next;
        end;

    end;
  oQuery.Destroy;

  // Grupo SERVICOS DE TERCEIROS
  {
    Servicos 1
    Viagem   8
    Frete    9

    // (tipo = 4)
  }
  oQuery := TAdoDataSet.Create(self);
  with oQuery do
    begin
      str := 'SELECT SETOR,GLEBA,NUM_MOD,CODSER, SUM(VALOR) as tval ' +
        '  FROM CTACENTR, TIPOMOV ' +
        ' where ctacentr.icodser = tipomov.tpmov AND ' + ' ( DATA <= CTOD(''' +
        FormatDateTime('mm/dd/yyyy', Data2Fin) + ''') ) ' +
        ' and ( DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy', Data1Fin) +
        ''') )' + ' and ( DBCR = ''D'') ' + ' and ( GRUPO = 4  ) ' +
        ' group by Setor,Gleba,Num_mod,CodSer ' +
        ' order by Setor,Gleba,Num_mod,Codser ';

      // copiar TIPOMOV para PATH_ESCRITOR
      oQuery := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '', oQuery);

      while not eof do
        begin
          PesqeGrave(TableProv, oQuery.FieldbyName('SETOR').asString,
            oQuery.FieldbyName('GLEBA').asString,
            Copy(oQuery.FieldbyName('NUM_MOD').asString, 1, 2),
            oQuery.FieldbyName('CODSER').asString, 4, 2, 2,
            oQuery.FieldbyName('tval').asFloat, 0, '', 0);
          oQuery.next;
        end;
    end;
  oQuery.Destroy;

  // Grupo MAQ e EQUIPAMENTOS
  {
    Maq e eQuipamento 14
    Peças de Reposição

    // (tipo = 5)
  }
  oQuery := TAdoDataSet.Create(self);
  with oQuery do
    begin
      str := 'SELECT SETOR,GLEBA,NUM_MOD,CODSER, SUM(VALOR) as tval ' +
        '  FROM CTACENTR, TIPOMOV ' +
        ' where ctacentr.icodser = tipomov.tpmov AND ' + ' ( DATA <= CTOD(''' +
        FormatDateTime('mm/dd/yyyy', Data2Fin) + ''') ) ' +
        ' and ( DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy', Data1Fin) +
        ''') )' + ' and ( DBCR = ''D'') ' + ' and ( GRUPO = 5  ) ' +
        ' group by Setor,Gleba,Num_mod,CodSer ' +
        ' order by Setor,Gleba,Num_mod,Codser ';

      // copiar TIPOMOV para PATH_ESCRITOR
      oQuery := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '', oQuery);

      // o num_mod do cta_centro estava com 3 digitos em vez de 2 (12/10/2013)
      while not eof do
        begin
          PesqeGrave(TableProv, oQuery.FieldbyName('SETOR').asString,
            oQuery.FieldbyName('GLEBA').asString,
            Copy(oQuery.FieldbyName('NUM_MOD').asString, 1, 2),
            oQuery.FieldbyName('CODSER').asString, 5, 2, 2,
            oQuery.FieldbyName('tval').asFloat, 0, '', 0);
          oQuery.next;
        end;
    end;
  oQuery.Destroy;

  // receita 21

  {
    Todo Tipo de Credito

    // (tipo = 21)
  }
  oQuery := TAdoDataSet.Create(self);
  with oQuery do
    begin
      str := 'SELECT SETOR,GLEBA,NUM_MOD,CODSER, SUM(VALOR) as tval ' +
        '  FROM CTACENTR, TIPOMOV ' +
        ' where ctacentr.icodser = tipomov.tpmov AND ' + ' ( DATA <= CTOD(''' +
        FormatDateTime('mm/dd/yyyy', Data2Fin) + ''') ) ' +
        ' and ( DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy', Data1Fin) +
        ''') )' + ' and ( DBCR = ''C'') ' + ' and ( GRUPO = 5  ) ' +
        ' group by Setor,Gleba,Num_mod,CodSer ' +
        ' order by Setor,Gleba,Num_mod,Codser ';

      oQuery := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '', oQuery);

      while not eof do
        begin
          PesqeGrave(TableProv, oQuery.FieldbyName('SETOR').asString,
            oQuery.FieldbyName('GLEBA').asString,
            Copy(oQuery.FieldbyName('NUM_MOD').asString, 1, 2),
            oQuery.FieldbyName('CODSER').asString, 21, 2, 1,
            oQuery.FieldbyName('tval').asFloat, 0, '', 0);
          oQuery.next;
        end;

    end;
  oQuery.Destroy;

  /// /

  // Grupo RATEIO DB E CR
  {
    todos os tipo de rateio

    // (tipo = 11) e 21
  }
  oQuery := TAdoDataSet.Create(self);
  with oQuery do
    begin
      str := 'SELECT SETOR,CENTRO,NUM_MOD,CODSER,SETOR_CRE,CENTRO_CRE,NUM_MOD_CR,CODSER_CRE,'
        + 'SUM(VLR_FR) as tval_Fr ,SUM(VLR_PA) as tval_Pa FROM RATEIODB ' +
        ' where  ' + ' ( DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
        Data2Fin) + ''') ) ' + ' and ( DATA >= CTOD(''' +
        FormatDateTime('mm/dd/yyyy', Data1Fin) + ''') )' +
        ' group by Setor,Centro,Num_mod,CodSer,SETOR_CRE,CENTRO_CRE,NUM_MOD_CR,CODSER_CRE '
        + ' order by Setor,Centro,Num_mod,CodSer,SETOR_CRE,CENTRO_CRE,NUM_MOD_CR,CODSER_CRE ';

      // copiar TIPOMOV para PATH_ESCRITOR
      oQuery := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', oQuery);

      while not eof do
        begin
          if (oQuery.FieldbyName('tval_fr').asFloat <> 0) then
            begin
              PesqeGrave(TableProv, oQuery.FieldbyName('SETOR').asString,
                oQuery.FieldbyName('CENTRO').asString,
                Copy(oQuery.FieldbyName('NUM_MOD').asString, 1, 2),
                oQuery.FieldbyName('CODSER').asString, 11, 2, 2,
                oQuery.FieldbyName('tval_fr').asFloat, 0, '', 0);
              PesqeGrave(TableProv, oQuery.FieldbyName('SETOR_CRE').asString,
                oQuery.FieldbyName('CENTRO_CRE').asString,
                Copy(oQuery.FieldbyName('NUM_MOD_CR').asString, 1, 2),
                oQuery.FieldbyName('CODSER_CRE').asString, 11, 2, 1,
                oQuery.FieldbyName('tval_fr').asFloat, 0, '', 0);
            end;
          if (oQuery.FieldbyName('tval_Pa').asFloat <> 0) then
            PesqeGrave(TableProv, oQuery.FieldbyName('SETOR_CRE').asString,
              oQuery.FieldbyName('CENTRO_CRE').asString,
              Copy(oQuery.FieldbyName('NUM_MOD_CR').asString, 1, 2),
              oQuery.FieldbyName('CODSER_CRE').asString, 21, 2, 1,
              oQuery.FieldbyName('tval_Pa').asFloat, 0, '', 0);
          oQuery.next;
        end;

    end;
  oQuery.Destroy;

  /// // Pesquisas Para a Producao e Produtividade das Áreas

  QrAreas := TAdoDataSet.Create(self);
  QrAreas := DevolveQuery('SELECT QUA,HA,AIR,CENT FROM AREAS',
    dmAdoFinan.PATH_TRABALHO, '', QrAreas);

  oQuery := TAdoDataSet.Create(self);
  with oQuery do
    begin
      str := 'Select Produto.Setor ,Produto.Gleba ,produto.Qua,produto.PROD  , SUM(QUANT_FR) as tprod, SUM(QUANT_PA) as tparceria, SUM(QUANT_RI) as tRemun, SUM(QUANT) as totprod  FROM Produto,'
        + ' Quadras, Glebas where  (PRODUTO.QUA = Quadras.QUA) and ' +
        ' (Quadras.Gleba = Glebas.Cod) ' + ' AND (DATAP BETWEEN CTOD(''' +
        FormatDateTime('mm/dd/yyyy', Data1Fin) + ''')  ' + ' and  CTOD(''' +
        FormatDateTime('mm/dd/yyyy', Data2Fin) + ''')) ' +
        ' and (alltrim(dtos(Quadras.FIM)) = '''')' +
        ' and (alltrim(dtos(Glebas.FIM)) = '''')' +
        ' group by Produto.setor,Produto.Gleba,Produto.Qua,produto.Prod ' +
        ' order by Produto.setor,Produto.Gleba,produto.Qua,produto.Prod ';

      oQuery := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', oQuery);

      while not eof do
        begin
          tset := FieldbyName('SETOR').asString;
          tgleba := FieldbyName('GLEBA').asString;
          tprod := FieldbyName('PROD').asString;
          totprod := 0;
          totparceria := 0;
          totarea := 0;
          while (not eof) and (tset = FieldbyName('SETOR').asString) and
            (tgleba = FieldbyName('GLEBA').asString) and
            (tprod = FieldbyName('PROD').asString) do
            begin
              totprod := totprod + FieldbyName('tprod').asFloat +
                FieldbyName('tremun').asFloat;
              totparceria := totparceria + oQuery.FieldbyName
                ('tparceria').asFloat;

              WITH QrAreas do
                begin
                  Filter := 'QUA = ''' + oQuery.FieldbyName('Qua')
                    .asString + '''';
                  Filtered := true;
                  if REcordCount > 0 then
                    begin
                      totarea := totarea +
                        ((FieldbyName('HA').asFloat * 10000) +
                        (FieldbyName('AIR').asFloat * 100) + FieldbyName('CENT')
                        .asFloat) / 10000;
                    end;
                  Filtered := false;
                end;

              next;
            end;
          PesqeGrave(TableProv, tset, tgleba, '', '', 8, 2, 2, totprod,
            totparceria, tprod, totarea);
          if CrieReceitaCacau then
            begin
              if tprod = '  1' then
                PesqeGrave(TableProv, tset, tgleba, '37', '', 21, 2, 1,
                  (totprod * PrecoMedio), 0, '', 0);
            end;
        end;
    end;
  // oQuery.Destroy;

  // pRODUTIVIDADE PASSADA
  // parei aqui
  // oQuery := TAdoDataSet.Create(self);
  with oQuery do
    begin
      { str := 'Select Glebas.Setor as Setor,Quadras.Gleba as Gleba,Qua,PROD  , SUM(QUANT) as tprod, SUM(QUANT_PA) as tparceria  FROM Produto,'+
        ' Quadras, Glebas where  (PRODUTO.QUA = Quadras.QUA) and '+
        ' (Quadras.Gleba = Glebas.Cod) '+
        ' AND (DATA BETWEEN CTOD('''+ FormatDateTime('mm/dd/yyyy', Data1Fin)+ ''')  ' +
        ' and  CTOD(''' + FormatDateTime('mm/dd/yyyy', Data2Fin) + ')) '+
        ' and (alltrim(dtos(Quadras).FIM) = '''')' +
        ' and (alltrim(dtos(Glebas).FIM) = '''')' +
        ' group by glebas.setor,Quadras.Gleba,Qua,Prod ' +
        ' order by glebas.setor,Quadras.Gleba,Qua,Prod ';

        oQuery := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',oQuery );

      }
      First;
      while not eof do
        begin
          tset := FieldbyName('SETOR').asString;
          tgleba := FieldbyName('GLEBA').asString;
          tprod := FieldbyName('PROD').asString;
          totprod := 0;
          totparceria := 0;
          totarea := 0;
          while (not eof) and (tset = FieldbyName('SETOR').asString) and
            (tgleba = FieldbyName('GLEBA').asString) and
            (tprod = FieldbyName('PROD').asString) do
            begin
              totprod := totprod + FieldbyName('totprod').asFloat;
              totparceria := totparceria + oQuery.FieldbyName
                ('tparceria').asFloat;
              WITH QrAreas do
                begin
                  Filter := 'QUA = ''' + oQuery.FieldbyName('Qua')
                    .asString + '''';
                  if REcordCount > 0 then
                    begin
                      totarea := totarea +
                        ((FieldbyName('HA').asFloat * 10000) +
                        (FieldbyName('AIR').asFloat * 100) + FieldbyName('CENT')
                        .asFloat) / 10000;
                    end;
                end;

              next;
            end;
          AltereeGrave(TableProv, tset, tgleba, tprod, 99, totprod,
            totparceria, totarea);

        end;

    end;
  oQuery.Destroy;

end;

/// //  Previsto X Realizado

function TGerencialRelat.AbrePrevRealRelatorio: boolean;
begin
  if not CrieTabPrevRealGerencial then
    exit;
  try
   // //
    PreparePrevrealCompleto;
  except
    result := false;
    ShowMessage('Problemas no Sintetico');
    exit;
  end;
  result := true;

end;

Function TGerencialRelat.CrieTabPrevRealGerencial: boolean;
begin
  result := false;
  result := false;
  with TableProv do
    begin
      Name := 'PREVREAL';

      RecordSet := nil;
      Fields.Clear;
      with FieldDefs do
        begin
          Clear;
          Add('DATA', ftDAte, 0, false);
          Add('ANOMES', ftString, 6, false);
          Add('QUADRA', ftString, 3, false);
          Add('DBCR', ftString, 1, false);
          Add('ORIGEM', ftSmallInt, 0, false); // origem
          // 0 - Pag/Rec não apropriado
          // 1 - Aprop Gerencial (ctacentro)
          // 2 - aPROP mOVeST (COMPRA)
          // 3 - aPROP Contabil
          // 4 - CLT
          // 5 - COOP
          // 6 - Associados

          Add('NEGOCIO', ftSmallInt, 0, false);
          Add('SETOR', ftString, 2, false);
          Add('CENTRO', ftString, 4, false);
          Add('NUM_MOD', ftString, 2, false);
          Add('CODSER', ftString, 3, false);
          Add('CULT', ftString, 3, false); // coorresponde à PROD no modelo.dbf
          Add('PROD', ftString, 3, false); // coorresponde à CULT no modelo.dbf
          Add('NATUREZA', ftString, 13, false); // Invest, custeio,man.in
          Add('ICODSER', ftiNTEGER, 0, false); // insumo, m.o.
          Add('CODMAT', ftString, 3, false);

          Add('VLRR_AC', ftFloat, 0, false);
          Add('QUANTR_AC', ftFloat, 0, false);

          Add('VLRP_AC', ftFloat, 0, false);
          Add('QUANTP_AC', ftFloat, 0, false);

          Add('VLRR', ftFloat, 0, false);
          Add('QUANTR', ftFloat, 0, false);

          Add('VLRP', ftFloat, 0, false);
          Add('QUANTP', ftFloat, 0, false);

          Add('VLR_CAC', ftFloat, 0, false);
          Add('VLR_CAC_AC', ftFloat, 0, false);

          // Add( 'HISTORICO',ftString,70,false);
          Add('AREA', ftFloat, 0, false);

          Add('PROD_ANT1', ftFloat, 0, false);
          Add('PARC_ANT1', ftFloat, 0, false);
          Add('AREA_ANT1', ftFloat, 0, false);

          Add('PROD_ANT2', ftFloat, 0, false);
          Add('PARC_ANT2', ftFloat, 0, false);
          Add('AREA_ANT2', ftFloat, 0, false);

        end;
      { with IndexDefs do begin
        Clear;
        Add('IPROREL1','CONTA',[]);

        end;
      }

      // if exists then
      // DeleteTable;
      try
        CreateDataSet;
      except
        ShowMessage('Erro ao Criar Tabela ' + Name);
        exit;
      end;
      // active := true;

    end;
  result := true;

  { with TableProv do
    begin
    close;
    active := false;
    DataBaseName := 'DBESCRITOR';
    TABLEName := 'PREVREAL.DBF';
    TableType := ttFoxPro;
    close;
    active := false;
    if exists then
    DeleteTable;

    with FieldDefs do
    begin
    Clear;
    Add('DATA', ftDAte, 0, false);
    Add('ANOMES', ftString, 6, false);
    Add('QUADRA', ftString, 3, false);
    Add('DBCR', ftString, 1, false);
    Add('ORIGEM', ftSmallInt, 0, false); // origem
    // 0 - Pag/Rec não apropriado
    // 1 - Aprop Gerencial (ctacentro)
    // 2 - aPROP mOVeST (COMPRA)
    // 3 - aPROP Contabil
    // 4 - CLT
    // 5 - COOP
    // 6 - Associados

    Add('NEGOCIO', ftSmallInt, 0, false);
    Add('SETOR', ftString, 3, false);
    Add('CENTRO', ftString, 4, false);
    Add('NUM_MOD', ftString, 3, false);
    Add('CODSER', ftString, 3, false);
    Add('CULT', ftString, 3, false); // coorresponde à PROD no modelo.dbf
    Add('PROD', ftString, 3, false); // coorresponde à CULT no modelo.dbf
    Add('NATUREZA', ftString, 13, false); // Invest, custeio,man.in
    Add('ICODSER', ftiNTEGER, 0, false); // insumo, m.o.
    Add('CODMAT', ftString, 3, false);

    Add('VLRR_AC', ftFloat, 0, false);
    Add('QUANTR_AC', ftFloat, 0, false);

    Add('VLRP_AC', ftFloat, 0, false);
    Add('QUANTP_AC', ftFloat, 0, false);

    Add('VLRR', ftFloat, 0, false);
    Add('QUANTR', ftFloat, 0, false);

    Add('VLRP', ftFloat, 0, false);
    Add('QUANTP', ftFloat, 0, false);

    Add('VLR_CAC', ftFloat, 0, false);
    Add('VLR_CAC_AC', ftFloat, 0, false);

    // Add( 'HISTORICO',ftString,70,false);
    Add('AREA', ftFloat, 0, false);

    Add('PROD_ANT1', ftFloat, 0, false);
    Add('PARC_ANT1', ftFloat, 0, false);
    Add('AREA_ANT1', ftFloat, 0, false);

    Add('PROD_ANT2', ftFloat, 0, false);
    Add('PARC_ANT2', ftFloat, 0, false);
    Add('AREA_ANT2', ftFloat, 0, false);

    end;

    with indexdefs do
    begin
    Clear;
    Add('IPROREL2', 'setor+centro+num_mod+codser', [ixExpression]);
    Add('IPROREL3', 'setor+centro+prod', [ixExpression]);

    end;

    if exists then
    DeleteTable;
    try

    CreateTable
    except
    ShowMessage('Erro ao Criar Tabela' + TABLEName);
    exit;
    end;
    active := true;

    end; }
  result := true;
end;

function TGerencialRelat.PreparePrevrealCompleto: boolean; // Gerencial
//
// tsetor,tcentro,tquadra,tnum,tcodser,anomes:
  function PesqeGrave(oTable: TAdoDataSet; ograve: TFuncaoGrave): boolean;
  var
    tconta: string;
  begin
    result := true;

    if (ograve.Valor = 0) and (ograve.Quant = 0) and (ograve.totarea = 0) then
      exit;

    with oTable do
      begin
        Append;
        FieldbyName('SETOR').asString := ograve.SETOR;
        FieldbyName('CENTRO').asString := ograve.Centro;

        FieldbyName('QUADRA').asString := ograve.Quadra;

        FieldbyName('NUM_MOD').asString := ograve.NUM;
        FieldbyName('CODSER').asString := ograve.CODSER;
        FieldbyName('ICODSER').asInteger := ograve.ttipomov;

        FieldbyName('ORIGEM').asInteger := ograve.tipoarq;
        FieldbyName('PROD').asString := ograve.tproduto;

        FieldbyName('ANOMES').asString := ograve.anomes;
        FieldbyName('PROD').asString := ograve.tproduto;

        FieldbyName('area').asFloat := ograve.totarea;
        if ograve.Ent_Sai = 1 then
          begin
            ograve.Valor := (ograve.Valor * -1);
            ograve.VLR_CAC := (ograve.VLR_CAC * -1);
          end;

        if ograve.acumulado then
          begin
            if ograve.Prev then
              begin
                FieldbyName('VLRP_AC').asFloat := ograve.Valor;
                FieldbyName('QUANTP_AC').asFloat := ograve.Quant;
              end
            else
              begin
                FieldbyName('VLRR_AC').asFloat := ograve.Valor;
                FieldbyName('QUANTR_AC').asFloat := ograve.Quant;

                FieldbyName('VLR_CAC').asFloat := ograve.VLR_CAC;
                FieldbyName('VLR_CAC_AC').asFloat := ograve.VLR_CAC;
              end;
          end
        else
          begin
            if ograve.Prev then
              begin
                FieldbyName('VLRP').asFloat := ograve.Valor;
                FieldbyName('QUANTP').asFloat := ograve.Quant;

                FieldbyName('VLRP_AC').asFloat := ograve.Valor;
                FieldbyName('QUANTP_AC').asFloat := ograve.Quant;
              end
            else
              begin
                FieldbyName('VLRR').asFloat := ograve.Valor;
                FieldbyName('QUANTR').asFloat := ograve.Quant;

                FieldbyName('VLRR_AC').asFloat := ograve.Valor;
                FieldbyName('QUANTR_AC').asFloat := ograve.Quant;

                FieldbyName('VLR_CAC_AC').asFloat := ograve.VLR_CAC;
                FieldbyName('VLR_CAC').asFloat := ograve.VLR_CAC;
              end;
          end;
        post;
      end;

  end;

var

  ano, mes, dia: word;
  i, j, z, contador: Integer;
  ind1, ind2, ind3, entsai, tipomovimento: Integer;
  ponto: TPoint;
  ObjFinAprop: TOBJFIN_APROP;
  tconta: String;
  objReg: TOBJReg;
  RegCentro: TRegCentro;
  RegEstoque: TRegEstoque;
  RegMovFin: TRegMovFin;
  ObjSint: TObjSint;
  oQuery: TAdoDataSet;
  QrAreas: TAdoDataSet;
  QrPrecoCacau: TAdoDataSet;
  tset, tgleba, tprod: string;
  tquant, tvalor, totprod, totparceria, totarea, tpreco, tquant_pa, tquant_fr,
    tquant_ri: double;
  tdata: Tdate;
  MesesAno, Produtos, AreasBloco: TStrings;
  DataMensal: TMeses;
  oProd: TobjProd;
  ograve: TFuncaoGrave;
  tprecocacau: double;
  PrecoCacau: array of double;
  oAreaPlantio: TAreaRetocada;
  str: string;
begin

  result := false;

  oQuery := TAdoDataSet.Create(self);

  // Periodos para saber os preços
  MesesAno := TSTringList.Create;

  tdata := Data1Fin;
  while tdata <= Data2Fin do
    begin
      DecodeDate(tdata, ano, mes, dia);
      DataMensal := TMeses.Create;
      DataMensal.dataini := tdata;
      DataMensal.datafim := UltimodiaMes(tdata);
      MesesAno.AddObject(FormatDateTime('yyyymm', tdata), DataMensal);
      INC(mes, 1);
      IF mes > 12 then
        begin
          mes := 1;
          INC(ano, 1);
        end;
      tdata := EncodeDate(ano, mes, 1);
    end;

  // Defaults ;
  ograve.totarea := 0;
  ograve.tproduto := '';

  if not NaoPegPrev then
    begin
      // Inicio das GravaçOes de Previsto

      { ograve.Prev := true;
        with oQuery do
        begin
        active := false;
        DataBaseName := 'DBTRABALHO';
        Params.Clear;
        Params.CreateParam(ftDAte, 'PDATA1', ptunKnown);
        Params.CreateParam(ftDAte, 'PDATA2', ptunKnown);
        With SQL do
        begin
        Clear;

        Add('SELECT SETOR,GLEBA,QUA,NUM_MOD,chave, CODSER,Tipomov.GRUPO as Grupo,DBCR, SUM(VALOR) as tval , SUM(QUANT) as tQUANT');
        Add('  FROM LANCPRG');
        Add(' inner join ":DBTRABALHO:TIPOMOV" tipomov on (Lancprg.ICODSER = tipomov.tpmov) ');
        Add(' where ');
        Add(' ( DATA <= :PDATA2)');
        Add(' and ( DATA >= :PDATA1)');
        // Add(' and ( DBCR = ''D'') ');
        Add(' and ( ARQ = 22) '); // EVENTOS
        // Add(' and ( GRUPO = 1 ) ');
        Add(' group by Setor,Gleba,QUA,Num_mod,Chave,CodSer,TipoMov.GRUPO,DBCR ');
        Add(' order by Setor,Gleba,QUA,Num_mod,Chave,Codser,tipoMov.GRUPO,DBCR ');

        end;

        for i := 0 to MesesAno.Count - 1 do
        begin
        active := false;
        ParambyName('PDATA1').asDate :=
        TMeses(MesesAno.Objects[i]).dataini;
        ParambyName('PDATA2').asDate :=
        TMeses(MesesAno.Objects[i]).datafim;
        active := true;
        First;
        while not eof do
        begin
        ograve.Valor := oQuery.FieldbyName('Tval').asFloat;
        ograve.Quant := oQuery.FieldbyName('Tquant').asFloat;
        if (ograve.Valor = 0) and (ograve.Quant <> 0) then
        begin
        tpreco := PrecoItemsPrg(oQuery.FieldbyName('NUM_MOD')
        .asString, '22', oQuery.FieldbyName('chave').asString,
        oQuery.FieldbyName('CODSER').asString,
        TMeses(MesesAno.Objects[i]).dataini,
        oQuery.FieldbyName('SETOR').asString,
        oQuery.FieldbyName('GLEBA').asString);
        if (tpreco = 0) then
        ShowMessage('Falta Preco p/:' + 'Setor:' +
        oQuery.FieldbyName('SETOR').asString + ' Gleba:' +
        oQuery.FieldbyName('gleba').asString + 'Modelo:' +
        oQuery.FieldbyName('NUM_MOD').asString + ' CodSer: ' +
        oQuery.FieldbyName('chave').asString)
        else
        ograve.Valor := ptround(tpreco * ograve.Quant, 2);
        end;
        // Poderei colocar todos os créditos como 21
        if (oQuery.FieldbyName('DBCR').asString = 'C') then
        begin
        ograve.Ent_Sai := 1;
        ograve.ttipomov := 21;
        end
        else
        begin
        ograve.Ent_Sai := 2;
        ograve.ttipomov := oQuery.FieldbyName('GRUPO').asInteger;
        if ograve.ttipomov = 0 then
        ograve.ttipomov := 4; // servicos
        end;
        ograve.SETOR := oQuery.FieldbyName('SETOR').asString;
        ograve.Centro := oQuery.FieldbyName('Gleba').asString;
        ograve.Quadra := oQuery.FieldbyName('QUA').asString;
        ograve.NUM := oQuery.FieldbyName('NUM_MOD').asString;
        ograve.CODSER := oQuery.FieldbyName('chave').asString;
        ograve.anomes := FormatDateTime('yyyymm',
        TMeses(MesesAno.Objects[i]).dataini);
        ograve.tipoarq := 4;
        if (i = (MesesAno.Count - 1)) then
        ograve.acumulado := false
        else
        ograve.acumulado := true;
        PesqeGrave(TableProv, ograve);
        oQuery.next;
        end;
        active := false;

        end;
        Params.Clear;
        SQL.Clear;
        end;

        with oQuery do
        begin
        active := false;
        DataBaseName := 'DBTRABALHO';
        Params.Clear;
        Params.CreateParam(ftDAte, 'PDATA1', ptunKnown);
        Params.CreateParam(ftDAte, 'PDATA2', ptunKnown);
        With SQL do
        begin
        Clear;
        Add('SELECT SETOR,GLEBA,QUA,NUM_MOD,chave, CODSER, SUM(VALOR) as tval , SUM(QUANT) as tQUANT');
        Add('  FROM LANCPRG');
        Add(' where ');
        Add(' ( DATA <= :PDATA2)');
        Add(' and ( DATA >= :PDATA1)');
        // Add(' and ( DBCR = ''D'') ');
        Add(' and ( ARQ = 50) ');
        Add(' group by Setor,Gleba,QUA,Num_mod,Chave,CodSer ');
        Add(' order by Setor,Gleba,QUA,Num_mod,Chave,Codser ');
        end;

        for i := 0 to MesesAno.Count - 1 do
        begin
        active := false;
        ParambyName('PDATA1').asDate :=
        TMeses(MesesAno.Objects[i]).dataini;
        ParambyName('PDATA2').asDate :=
        TMeses(MesesAno.Objects[i]).datafim;
        active := true;
        First;
        while not eof do
        begin
        ograve.Valor := oQuery.FieldbyName('Tval').asFloat;
        ograve.Quant := oQuery.FieldbyName('Tquant').asFloat;
        if (ograve.Valor = 0) and (ograve.Quant <> 0) then
        begin
        tpreco := PrecoItemsPrg(oQuery.FieldbyName('NUM_MOD')
        .asString, '22', oQuery.FieldbyName('chave').asString,
        oQuery.FieldbyName('CODSER').asString,
        TMeses(MesesAno.Objects[i]).dataini,
        oQuery.FieldbyName('SETOR').asString,
        oQuery.FieldbyName('GLEBA').asString);
        if (tpreco = 0) then
        ShowMessage('Falta Preco p/:' + 'Setor:' +
        oQuery.FieldbyName('SETOR').asString + ' Gleba:' +
        oQuery.FieldbyName('gleba').asString + 'Modelo:' +
        oQuery.FieldbyName('NUM_MOD').asString + ' CodSer: ' +
        oQuery.FieldbyName('chave').asString)
        else
        ograve.Valor := ptround(tpreco * ograve.Quant, 2);
        end;
        // Poderei colocar todos os créditos como 21

        ograve.ttipomov := 2;
        ograve.tipoarq := 4;
        ograve.Ent_Sai := 2;
        // ttipomov,tipoarq , ent_sai   2,4,2

        ograve.SETOR := oQuery.FieldbyName('SETOR').asString;
        ograve.Centro := oQuery.FieldbyName('Gleba').asString;
        ograve.Quadra := oQuery.FieldbyName('QUA').asString;
        ograve.NUM := oQuery.FieldbyName('NUM_MOD').asString;
        ograve.CODSER := oQuery.FieldbyName('chave').asString;
        ograve.anomes := FormatDateTime('yyyymm',
        TMeses(MesesAno.Objects[i]).dataini);

        if (i = (MesesAno.Count - 1)) then
        ograve.acumulado := false
        else
        ograve.acumulado := true;

        PesqeGrave(TableProv, ograve);

        oQuery.next;
        end;
        active := false;

        end;
        Params.Clear;
        SQL.Clear;
        end;

        /// // Pesquisas Para a Producao e Produtividade das Áreas

        Produtos := TSTringList.Create;

        with dmtrab.tblCatProd do
        begin
        active := true;
        First;
        while not eof do
        begin
        if FieldbyName('COD').isnull then
        begin
        next;
        continue;
        end;
        oProd := TobjProd.Create;
        oProd.cod := FieldbyName('COD').asString;
        oProd.Natura := FieldbyName('NATURA').asString;
        oProd.Unid_bene := FieldbyName('Unid_Bene').asString;
        oProd.Conversao := FieldbyName('Conversao').asFloat;
        oProd.Parceria := FieldbyName('Parceria').asFloat;
        oProd.Reinvest := FieldbyName('Reinvest').asFloat;
        Produtos.AddObject(FieldbyName('COD').asString, oProd);
        next;
        end;
        active := false;

        end;

        // oQuery := TQuery.Create(self);
        with TableProv do
        begin
        if active = true then
        active := false;
        active := true;
        end;

        // Defaults
        ograve.Quadra := '';
        ograve.NUM := '';
        ograve.CODSER := '';
        ograve.totarea := 0;

        with oQuery do
        begin
        active := false;
        DataBaseName := 'DBTRABALHO';
        Params.Clear;
        Params.CreateParam(ftDAte, 'PDATA1', ptunKnown);
        Params.CreateParam(ftDAte, 'PDATA2', ptunKnown);
        With SQL do
        begin
        Clear;
        Add('Select Glebas.Setor as Setor,Quadras.Gleba as Gleba,Qua,CHAVE  , SUM(QUANT) as tprod FROM LancPrg ');
        Add('LEFT OUTER JOIN  ":DBCAMPO:QUADRAS" as Quadras ON (LANCPRG.QUA = Quadras.QUA)');
        Add('LEFT OUTER JOIN  ":DBCAMPO:GLEBAS" as Glebas ON (Quadras.Gleba = Glebas.Cod)');
        Add(' where ');
        Add(' ( DATA BETWEEN :PDATA1 and :PDATA2)');
        Add(' and ( ARQ = 10) ');
        Add(' and (Quadras.FIM IS NULL)');
        Add(' and (Glebas.FIM IS NULL)');
        Add(' group by glebas.setor,Quadras.Gleba,Qua,chave ');
        // Glebas."Desc"
        Add(' order by glebas.setor,Quadras.Gleba,Qua,chave ');

        end;

        for i := 0 to MesesAno.Count - 1 do
        begin
        active := false;
        ParambyName('PDATA1').asDate :=
        TMeses(MesesAno.Objects[i]).dataini;
        ParambyName('PDATA2').asDate :=
        TMeses(MesesAno.Objects[i]).datafim;
        active := true;
        First;
        while not eof do
        begin
        ograve.SETOR := FieldbyName('SETOR').asString;
        ograve.Centro := FieldbyName('GLEBA').asString;
        ograve.tproduto := FieldbyName('Chave').asString;
        if Produtos.IndexOf(ograve.tproduto) <> -1 then
        begin
        while (not eof) and
        (ograve.SETOR = FieldbyName('SETOR').asString) and
        (ograve.Centro = FieldbyName('GLEBA').asString) and
        (ograve.tproduto = FieldbyName('CHAVE').asString) do
        begin
        totprod := FieldbyName('tprod').asFloat;
        tquant_pa := 0;
        tquant_ri := 0;
        tquant_fr := 0;
        if Ver_Parceria(FieldbyName('QUA').asString,
        FieldbyName('GLEBA').asString,
        FieldbyName('CHAVE').asString, Data1Fin) = true then
        begin
        if TobjProd
        (Produtos.Objects
        [Produtos.IndexOf(ograve.tproduto)]).Parceria <> 0
        then
        tquant_pa :=
        ptround(totprod *
        (TobjProd(Produtos.Objects
        [Produtos.IndexOf(ograve.tproduto)]).Parceria
        / 100), 3);

        if TobjProd
        (Produtos.Objects
        [Produtos.IndexOf(ograve.tproduto)]).Reinvest <> 0
        then
        begin
        tquant_ri :=
        ptround(tquant_pa *
        (TobjProd(Produtos.Objects
        [Produtos.IndexOf(ograve.tproduto)])
        .Reinvest / 100), 3);
        tquant_pa := tquant_pa - tquant_ri;
        end;
        tquant_fr := (totprod - tquant_pa);
        end
        else
        tquant_fr := totprod;
        // totarea := 0;

        ograve.Quadra := oQuery.FieldbyName('Qua').asString;
        ograve.ttipomov := 8;
        ograve.tipoarq := 2;
        ograve.Ent_Sai := 2;
        // ttipomov,tipoarq , ent_sai   8,2,2,
        ograve.Valor := tquant_fr;
        ograve.Quant := tquant_pa;
        ograve.anomes :=
        FormatDateTime('yyyymm',
        TMeses(MesesAno.Objects[i]).dataini);
        if (i = (MesesAno.Count - 1)) then
        ograve.acumulado := false
        else
        ograve.acumulado := true;

        PesqeGrave(TableProv, ograve);
        // PesqeGrave(TableProv,tset,tgleba,oQuery.FieldByName('Qua').asString,'','',FormatDateTime('yyyymm',TMeses(MesesAno.Objects[I]).dataini) ,8,2,2,tquant_fr,tquant_pa,tprod,totarea);
        next;
        end;
        end
        else
        next;
        end;
        active := false;
        end;
        active := false;
        Params.Clear;
        SQL.Clear;
        end;
        // oQuery.Destroy;
        //

        // Default
        ograve.Prev := false;
        ograve.tproduto := '';
      }
    end;
  /// final do previsto

  /// ////////////////////////////////////////////////////
  /// ////// REALIZADO ///////////////////


  // RATEIOVEndas := TStringList.Create;
  // ProdutosPesquisados := TStringList.Create;

  if NaoPegPrev then
    begin
      QrPrecoCacau := TAdoDataSet.Create(self);
      SetLength(PrecoCacau, MesesAno.Count);
      for i := 0 to MesesAno.Count - 1 do
        begin
          PrecoCacau[i] := 0;
          QrPrecoCacau := DevolveQuery('SELECT DATA,CACAU FROM INDICES ' +
            ' WHERE     data BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
            TMeses(MesesAno.Objects[i]).dataini) + ''') and ' + ' CTOD(''' +
            FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[i]).datafim) +
            ''') ', dmAdoFinan.PATH_TRABALHO, '', QrPrecoCacau);
          With QrPrecoCacau do
            begin
              First;
              contador := 0;
              while not eof do
                begin
                  if (FieldbyName('CACAU').asFloat <> 0) then
                    begin
                      PrecoCacau[i] :=
                        (PrecoCacau[i] + FieldbyName('CACAU').asFloat);
                      INC(contador, 1);
                    end;
                  next;
                end;
            end;
          if contador <> 0 then
            PrecoCacau[i] := (PrecoCacau[i] / contador);
        end;

      QrPrecoCacau.Destroy;
      for i := MesesAno.Count - 1 downto 1 do
        begin
          if (PrecoCacau[i] = 0) then
            begin
              for j := (i - 1) downto 0 do
                begin
                  if (PrecoCacau[j] <> 0) then
                    begin
                      PrecoCacau[i] := PrecoCacau[j];
                      break;
                    end;
                end;
            end;
        end;

      for i := 0 to MesesAno.Count - 2 do
        begin
          if (PrecoCacau[i] = 0) then
            begin
              for j := (i + 1) to MesesAno.Count - 1 do
                begin
                  if (PrecoCacau[j] <> 0) then
                    begin
                      PrecoCacau[i] := PrecoCacau[j];
                      break;
                    end;
                end;
            end;
        end;

      for i := 0 to MesesAno.Count - 1 do
        begin
          if (PrecoCacau[i] = 0) then
            begin
              ShowMessage('Preco Cacau ??' + FormatDateTime('mm/yyyy',
                TMeses(MesesAno.Objects[i]).dataini));
            end;
        end;

    end;
  oQuery := TAdoDataSet.Create(self);
  str := 'SELECT SETOR,CENTRO,QUADRA,NUM_MOD,CODSER,SUBSTR(DTOS(DATA),1,6) as AnoMes, SUM(SALARIO) as tsaL ,SUM(GRATIF) as tgratif ,SUM(VLR_HXA) as thxa, SUM(VLR_HXN) as tHXN,  SUM(VLR_HXS) as thxs , SUM(SALFAM) tsalfam, SUM(INSS) as tinss,'
    + ' SUM(QUANT) as QrQuant, SUM(EDUC) as teduc, SUM(TERC) as tTerc, SUM(FGTS) as tfgts , '
    + ' SUM(FGTS_FE) as tfgts_fe, SUM(FERIAS) as tferias, SUM(DECIMO) as tdecimo, SUM(FGTS_DEC) as tfgts_dec '
    + '  FROM CLTFOLHA' + ' where ' + ' DATA BETWEEN CTOD(''' +
    FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[0]).dataini) +
    ''') and ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
    TMeses(MesesAno.Objects[(MesesAno.Count - 1)]).datafim) + ''') ' +
    ' group by Setor,Centro,Quadra,Num_mod,CodSer,AnoMes' +
    ' order by Setor,Centro,Quadra,Num_mod,Codser';

  oQuery := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', oQuery);

  for i := 0 to MesesAno.Count - 1 do
    begin
      { str := 'SELECT SETOR,CENTRO,QUADRA,NUM_MOD,CODSER, SUM(SALARIO) as tsaL ,SUM(GRATIF) as tgratif ,SUM(VLR_HXA) as thxa, SUM(VLR_HXN) as tHXN,  SUM(VLR_HXS) as thxs , SUM(SALFAM) tsalfam, SUM(INSS) as tinss,'
        + ' SUM(QUANT) as QrQuant, SUM(EDUC) as teduc, SUM(TERC) as tTerc, SUM(FGTS) as tfgts , '
        + ' SUM(FGTS_FE) as tfgts_fe, SUM(FERIAS) as tferias, SUM(DECIMO) as tdecimo, SUM(FGTS_DEC) as tfgts_dec '
        + '  FROM CLTFOLHA' + ' where ' + ' DATA BETWEEN CTOD(''' +
        FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[i]).dataini) +
        ''') and ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
        TMeses(MesesAno.Objects[i]).datafim) + ''') ' +
        ' group by Setor,Centro,Quadra,Num_mod,CodSer' +
        ' order by Setor,Centro,Quadra,Num_mod,Codser';

        oQuery := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', oQuery); }
      oQuery.Filter := 'anomes = ''' + FormatDateTime('yyyymm',
        TMeses(MesesAno.Objects[i]).dataini) + ''' ';
      oQuery.Filtered := true;
      with oQuery do
        begin
          First;
          while not eof do
            begin
              ograve.SETOR := FieldbyName('SETOR').asString;
              ograve.Centro := FieldbyName('CENTRO').asString;

              ograve.Quadra := FieldbyName('QUADRA').asString;

              ograve.NUM := FieldbyName('NUM_MOD').asString;
              ograve.CODSER := FieldbyName('CODSER').asString;
              ograve.anomes := FormatDateTime('yyyymm',
                TMeses(MesesAno.Objects[i]).dataini);
              ograve.totarea := 0;
              ograve.tproduto := '';
              ograve.ttipomov := 1;
              ograve.tipoarq := 4;
              ograve.Ent_Sai := 2;
              // ttipomov,tipoarq , ent_sai   8,2,2,
              ograve.Valor := oQuery.FieldbyName('tSAL').asFloat +
                oQuery.FieldbyName('tgratif').asFloat +
                oQuery.FieldbyName('tHXA').asFloat + oQuery.FieldbyName('tHXN')
                .asFloat + oQuery.FieldbyName('tHXS').asFloat +
                oQuery.FieldbyName('tfgts').asFloat +
                oQuery.FieldbyName('tferias').asFloat +
                oQuery.FieldbyName('tfgts_fe').asFloat +
                oQuery.FieldbyName('tdecimo').asFloat +
                oQuery.FieldbyName('tfgts_dec').asFloat +
                oQuery.FieldbyName('teduc').asFloat +
                oQuery.FieldbyName('tterc').asFloat;
              ograve.Quant := oQuery.FieldbyName('qrquant').asFloat;
              if (i = (MesesAno.Count - 1)) then
                ograve.acumulado := false
              else
                ograve.acumulado := true;

              if NaoPegPrev then
                begin
                  if PrecoCacau[i] <> 0 then
                    ograve.VLR_CAC := ptround(ograve.Valor / PrecoCacau[i], 5);
                end;

              PesqeGrave(TableProv, ograve);
              oQuery.next;
            end;
        end;
    end;
  oQuery.Destroy;


  // Folha Trabalhadores (tipo = 1)

  // Insumos do Estoque (tipo = 2)
  oQuery := TAdoDataSet.Create(self);
  str := 'SELECT SETOR,GLEBA,QUADRA,NUM_MOD,CODSER,SUBSTR(DTOS(DATA),1,6) as AnoMes, SUM(VLR_FR) as tval, SUM(QUANT_FR) as tquant '
    + '  FROM MOVEST' + ' where ' + ' DATA BETWEEN CTOD(''' +
    FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[0]).dataini) +
    ''') and ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
    TMeses(MesesAno.Objects[MesesAno.Count - 1]).datafim) + ''') ' +
    ' and ( TIPO = ''S'') ' + ' and ( TIPO2 = '''') ' +
    ' group by Setor,Gleba,QUADRA,Num_mod,CodSer,AnoMes' +
    ' order by Setor,Gleba,QUADRA,Num_mod,Codser';

  oQuery := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '', oQuery);

  for i := 0 to MesesAno.Count - 1 do
    begin

      oQuery.Filter := 'anomes = ''' + FormatDateTime('yyyymm',
        TMeses(MesesAno.Objects[i]).dataini) + ''' ';

      oQuery.Filtered := true;

      with oQuery do
        begin
          First;
          while not eof do
            begin
              ograve.SETOR := FieldbyName('SETOR').asString;
              ograve.Centro := FieldbyName('GLEBA').asString;
              ograve.Quadra := FieldbyName('QUADRA').asString;
              ograve.NUM := oQuery.FieldbyName('NUM_MOD').asString;
              ograve.CODSER := oQuery.FieldbyName('CODSER').asString;
              ograve.anomes := FormatDateTime('yyyymm',
                TMeses(MesesAno.Objects[i]).dataini);
              ograve.totarea := 0;
              ograve.tproduto := '';
              ograve.ttipomov := 2;
              ograve.tipoarq := 2;
              ograve.Ent_Sai := 2;
              ograve.Valor := oQuery.FieldbyName('tval').asFloat;
              ograve.Quant := 0;
              if (i = (MesesAno.Count - 1)) then
                ograve.acumulado := false
              else
                ograve.acumulado := true;

              if NaoPegPrev then
                begin
                  if PrecoCacau[i] <> 0 then
                    ograve.VLR_CAC := ptround(ograve.Valor / PrecoCacau[i], 5);
                end;

              PesqeGrave(TableProv, ograve);

              oQuery.next;

            end;
        end;
    end;

  oQuery.Destroy;

  // Pegar os grupos a partir do CTACENTR (lançamento gerenciais)

  // Grupo INSUMOS

  // Fertilizantes 11
  // Inseticidas 12
  // Insumos/Mat  2
  // Ração    13
  // Combustível 15
  // Mat.Divs  10

  // Insumos Lancados Diretos (tipo = 3)

  oQuery := TAdoDataSet.Create(self);
  { str := 'SELECT SETOR,GLEBA,QUADRA,NUM_MOD,CODSER, SUM(VALOR) as tval ' +
    '  FROM CTACENTR,TIPOMOV ' +
    ' WHERE (ctacentr.icodser = tipomov.tpmov) ' + ' AND ' +
    ' DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
    TMeses(MesesAno.Objects[i]).dataini) + ''') and ' + ' CTOD(''' +
    FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[i]).datafim) +
    ''') ' + ' and ( DBCR = ''D'') ' +
    ' and (( GRUPO = 3) or (ICODSER = 0 ) ) ' +

    ' group by Setor,Gleba,QUADRA,Num_mod,CodSer ' +
    ' order by Setor,Gleba,QUADRA,Num_mod,Codser '; }

  str := 'SELECT SETOR,GLEBA,QUADRA,NUM_MOD,CODSER,GRUPO,ICODSER,SUBSTR(DTOS(DATA),1,6) as AnoMes, SUM(VALOR) as tval ' +
    '  FROM CTACENTR,TIPOMOV ' + ' WHERE (ctacentr.icodser = tipomov.tpmov) ' +
    ' AND ' + ' DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
    TMeses(MesesAno.Objects[0]).dataini) + ''') and ' + ' CTOD(''' +
    FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[MesesAno.Count - 1])
    .datafim) + ''') ' +
    ' and ( DBCR = ''D'') ' +
  // ' and (( GRUPO = 3) or (ICODSER = 0 ) ) ' +

    ' group by Setor,Gleba,QUADRA,Num_mod,CodSer,GRUPO,ICODSER,ANoMes ' +
    ' order by Setor,Gleba,QUADRA,Num_mod,Codser ';

  oQuery := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '', oQuery);

  {
    foCaseInsensitive
Ignore case when comparing strings.
foNoPartialCompare
Disable partial string matching; that is, don't match strings that end with an asterisk (*).


For example, the following statements set up a filter that ignores case when comparing values in the State field:
FilterOptions := [foCaseInsensitive];
Filter := 'State = ' + QuotedStr('CA');
   }

  for i := 0 to MesesAno.Count - 1 do
    begin
      oQuery.Filter :='( anomes = ''' + FormatDateTime('yyyymm',
        TMeses(MesesAno.Objects[i]).dataini) + ''' AND ( GRUPO = 3)) '+
       'OR ( anomes = ''' + FormatDateTime('yyyymm',
        TMeses(MesesAno.Objects[i]).dataini) + ''' AND (ICODSER = 0 )) ';

      oQuery.Filtered := true;

      with oQuery do
        begin
          First;
          while not eof do
            begin
              ograve.SETOR := FieldbyName('SETOR').asString;
              ograve.Centro := FieldbyName('GLEBA').asString;
              ograve.Quadra := FieldbyName('QUADRA').asString;
              ograve.NUM := oQuery.FieldbyName('NUM_MOD').asString;
              ograve.CODSER := oQuery.FieldbyName('CODSER').asString;
              ograve.anomes := FormatDateTime('yyyymm',
                TMeses(MesesAno.Objects[i]).dataini);
              ograve.totarea := 0;
              ograve.tproduto := '';
              ograve.ttipomov := 3;
              ograve.tipoarq := 2;
              ograve.Ent_Sai := 2;
              ograve.Valor := oQuery.FieldbyName('tval').asFloat;
              ograve.Quant := 0;
              if (i = (MesesAno.Count - 1)) then
                ograve.acumulado := false
              else
                ograve.acumulado := true;

              if NaoPegPrev then
                begin
                  if PrecoCacau[i] <> 0 then
                    ograve.VLR_CAC := ptround(ograve.Valor / PrecoCacau[i], 5);
                end;

              PesqeGrave(TableProv, ograve);
              oQuery.next;
            end;
        end;
    end;

  // oQuery.Destroy;

  // Grupo SERVICOS DE TERCEIROS

  // Servicos 1
  // Viagem   8
  // Frete    9

  // (tipo = 4)

  // oQuery := TAdoDataSet.Create(self);
  {
    begin
    str := 'SELECT SETOR,GLEBA,QUADRA,NUM_MOD,CODSER, SUM(VALOR) as tval ' +
    '  FROM CTACENTR,TIPOMOV ' +
    ' WHERE (ctacentr.icodser = tipomov.tpmov) ' + ' AND ' +
    ' DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
    TMeses(MesesAno.Objects[i]).dataini) + ''') and ' + ' CTOD(''' +
    FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[i]).datafim) +
    ''') ' + ' and ( DBCR = ''D'') ' + ' and ( GRUPO = 4)  ' +

    ' group by Setor,Gleba,QUADRA,Num_mod,CodSer ' +
    ' order by Setor,Gleba,QUADRA,Num_mod,Codser ';

    oQuery := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '', oQuery);

  }
  for i := 0 to MesesAno.Count - 1 do
    begin
      oQuery.Filter := 'anomes = ''' + FormatDateTime('yyyymm',
        TMeses(MesesAno.Objects[i]).dataini) + ''' '+
          ' and ( GRUPO = 4) ';

      oQuery.Filtered := true;

      with oQuery do
        begin

          First;
          while not eof do
            begin
              ograve.SETOR := FieldbyName('SETOR').asString;
              ograve.Centro := FieldbyName('GLEBA').asString;
              ograve.Quadra := FieldbyName('QUADRA').asString;
              ograve.NUM := oQuery.FieldbyName('NUM_MOD').asString;
              ograve.CODSER := oQuery.FieldbyName('CODSER').asString;
              ograve.anomes := FormatDateTime('yyyymm',
                TMeses(MesesAno.Objects[i]).dataini);
              ograve.totarea := 0;
              ograve.tproduto := '';
              ograve.ttipomov := 4;
              ograve.tipoarq := 2;
              ograve.Ent_Sai := 2;
              ograve.Valor := oQuery.FieldbyName('tval').asFloat;
              ograve.Quant := 0;
              if (i = (MesesAno.Count - 1)) then
                ograve.acumulado := false
              else
                ograve.acumulado := true;
              PesqeGrave(TableProv, ograve);
              if NaoPegPrev then
                begin
                  if PrecoCacau[i] <> 0 then
                    ograve.VLR_CAC := ptround(ograve.Valor / PrecoCacau[i], 5);
                end;

              oQuery.next;
            end;
        end;
    end;

  // oQuery.Destroy;

  // Grupo MAQ e EQUIPAMENTOS

  // Maq e eQuipamento 14
  // Peças de Reposição

  // (tipo = 5)

  // oQuery := TAdoDataSet.Create(self);
  {
    str := 'SELECT SETOR,GLEBA,QUADRA,NUM_MOD,CODSER, SUM(VALOR) as tval ' +
    '  FROM CTACENTR,TIPOMOV ' +
    ' WHERE (ctacentr.icodser = tipomov.tpmov) ' + ' AND ' +
    ' DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
    TMeses(MesesAno.Objects[i]).dataini) + ''') and ' + ' CTOD(''' +
    FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[i]).datafim) +
    ''') ' + ' and ( DBCR = ''D'') ' + ' and ( GRUPO = 5)  ' +

    ' group by Setor,Gleba,QUADRA,Num_mod,CodSer ' +
    ' order by Setor,Gleba,QUADRA,Num_mod,Codser ';
    oQuery := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '', oQuery);

  }

  for i := 0 to MesesAno.Count - 1 do
    begin
      oQuery.Filter :='anomes = ''' + FormatDateTime('yyyymm',
        TMeses(MesesAno.Objects[i]).dataini) + ''' '+
         ' and ( GRUPO = 5) ';

      oQuery.Filtered := true;
      with oQuery do
        begin

          First;

          while not eof do
            begin
              ograve.SETOR := FieldbyName('SETOR').asString;
              ograve.Centro := FieldbyName('GLEBA').asString;
              ograve.Quadra := FieldbyName('QUADRA').asString;
              ograve.NUM := oQuery.FieldbyName('NUM_MOD').asString;
              ograve.CODSER := oQuery.FieldbyName('CODSER').asString;
              ograve.anomes := FormatDateTime('yyyymm',
                TMeses(MesesAno.Objects[i]).dataini);
              ograve.totarea := 0;
              ograve.tproduto := '';
              ograve.ttipomov := 5;
              ograve.tipoarq := 2;
              ograve.Ent_Sai := 2;
              ograve.Valor := oQuery.FieldbyName('tval').asFloat;
              ograve.Quant := 0;
              if (i = (MesesAno.Count - 1)) then
                ograve.acumulado := false
              else
                ograve.acumulado := true;

              if NaoPegPrev then
                begin
                  if PrecoCacau[i] <> 0 then
                    ograve.VLR_CAC := ptround(ograve.Valor / PrecoCacau[i], 5);

                end;

              PesqeGrave(TableProv, ograve);
              oQuery.next;
            end;
        end;

    end;
  oQuery.Destroy;

  // receita 31  -> não ligadas a contratos de venda

  // Todo Tipo de Credito

  // (tipo = 21)

  oQuery := TAdoDataSet.Create(self);
  str := 'SELECT SETOR,GLEBA,QUADRA,NUM_MOD,CODSER,SUBSTR(DTOS(DATA),1,6) as AnoMes, SUM(VALOR) as tval ' +
    '  FROM CTACENTR ' + ' WHERE  ' + ' DATA BETWEEN CTOD(''' +
    FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[0]).dataini) +
    ''') and ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
    TMeses(MesesAno.Objects[MesesAno.Count - 1]).datafim) + ''') ' +
    ' and ( DBCR = ''C'') ' +
    ' and ( (not exists (Select distinct vendas.mov_id from vendas ' +
    ' where  vendas.mov_id = ctacentr.mov_id) ))' +
    ' group by Setor,Gleba,QUADRA,Num_mod,CodSer,ANOMES ' +
    ' order by Setor,Gleba,QUADRA,Num_mod,Codser ';
  oQuery := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '', oQuery);

  for i := 0 to MesesAno.Count - 1 do
    begin
      oQuery.Filter := 'anomes = ''' + FormatDateTime('yyyymm',
        TMeses(MesesAno.Objects[i]).dataini) + ''' ';
      oQuery.Filtered := true;
      with oQuery do
        begin
          First;
          while not eof do
            begin
              ograve.SETOR := FieldbyName('SETOR').asString;
              ograve.Centro := FieldbyName('GLEBA').asString;
              ograve.Quadra := FieldbyName('QUADRA').asString;
              ograve.NUM := oQuery.FieldbyName('NUM_MOD').asString;
              ograve.CODSER := oQuery.FieldbyName('CODSER').asString;
              ograve.anomes := FormatDateTime('yyyymm',
                TMeses(MesesAno.Objects[i]).dataini);
              ograve.totarea := 0;
              ograve.tproduto := '';
              ograve.ttipomov := 31;
              ograve.tipoarq := 2;
              ograve.Ent_Sai := 1;
              ograve.Valor := oQuery.FieldbyName('tval').asFloat;
              ograve.Quant := 0;
              if (i = (MesesAno.Count - 1)) then
                ograve.acumulado := false
              else
                ograve.acumulado := true;

              if NaoPegPrev then
                begin
                  if PrecoCacau[i] <> 0 then
                    ograve.VLR_CAC := ptround(ograve.Valor / PrecoCacau[i], 5);
                end;

              PesqeGrave(TableProv, ograve);

              oQuery.next;
            end;
        end;

    end;
  oQuery.Destroy;

  /// /

  // Grupo RATEIO DB E CR

  // todos os Tipo de rateio

  // (tipo = 11) e 21

  oQuery := TAdoDataSet.Create(self);
  ograve.Quadra := '';
  ograve.totarea := 0;
  ograve.tproduto := '';
      str := 'SELECT SETOR,CENTRO,NUM_MOD,CODSER,SETOR_CRE,CENTRO_CRE,NUM_MOD_CR,CODSER_CRE,'+
             'SUBSTR(DTOS(DATA),1,6) as AnoMes,SUM(VLR_FR) as tval_Fr ,SUM(VLR_PA) as tval_Pa'
        + '  FROM RATEIODB' + ' where ' + ' DATA BETWEEN CTOD(''' +
        FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[0]).dataini) +
        ''') and ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
        TMeses(MesesAno.Objects[MesesAno.Count-1]).datafim) + ''') ' +
        ' group by Setor,Centro,Num_mod,CodSer,SETOR_CRE,CENTRO_CRE,NUM_MOD_CR,CODSER_CRE,ANOMES '
        + ' order by Setor,Centro,Num_mod,Codser,SETOR_CRE,CENTRO_CRE,NUM_MOD_CR,CODSER_CRE ';
      oQuery := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', oQuery);


  for i := 0 to MesesAno.Count - 1 do
    begin
        oQuery.Filter := 'anomes = ''' + FormatDateTime('yyyymm',
        TMeses(MesesAno.Objects[i]).dataini) + ''' ';

      oQuery.Filtered := true;

      with oQuery do
        begin

          First;
          while not eof do
            begin
              if (oQuery.FieldbyName('tval_fr').asFloat <> 0) then
                begin
                  ograve.SETOR := FieldbyName('SETOR').asString;
                  ograve.Centro := FieldbyName('CENTRO').asString;
                  ograve.NUM := oQuery.FieldbyName('NUM_MOD').asString;
                  ograve.CODSER := oQuery.FieldbyName('CODSER').asString;
                  ograve.anomes := FormatDateTime('yyyymm',
                    TMeses(MesesAno.Objects[i]).dataini);
                  ograve.ttipomov := 11;
                  ograve.tipoarq := 2;
                  ograve.Ent_Sai := 2;
                  ograve.Valor := oQuery.FieldbyName('tval_fr').asFloat;
                  ograve.Quant := 0;
                  if (i = (MesesAno.Count - 1)) then
                    ograve.acumulado := false
                  else
                    ograve.acumulado := true;

                  if NaoPegPrev then
                    begin
                      if PrecoCacau[i] <> 0 then
                        ograve.VLR_CAC :=
                          ptround(ograve.Valor / PrecoCacau[i], 5);
                    end;

                  PesqeGrave(TableProv, ograve);

                  ograve.SETOR := FieldbyName('SETOR_CRE').asString;
                  ograve.Centro := FieldbyName('CENTRO_CRE').asString;
                  ograve.NUM := oQuery.FieldbyName('NUM_MOD_CR').asString;
                  ograve.CODSER := oQuery.FieldbyName('CODSER_CRE').asString;
                  ograve.ttipomov := 11;
                  ograve.tipoarq := 2;
                  ograve.Ent_Sai := 1;
                  if NaoPegPrev then
                    begin
                      if PrecoCacau[i] <> 0 then
                        ograve.VLR_CAC :=
                          ptround(ograve.Valor / PrecoCacau[i], 5);
                    end;

                  PesqeGrave(TableProv, ograve);
                end;
              if (oQuery.FieldbyName('tval_Pa').asFloat <> 0) then
                begin
                  ograve.anomes := FormatDateTime('yyyymm',
                    TMeses(MesesAno.Objects[i]).dataini);
                  ograve.Valor := oQuery.FieldbyName('tval_Pa').asFloat;
                  ograve.Quant := 0;
                  if (i = (MesesAno.Count - 1)) then
                    ograve.acumulado := false
                  else
                    ograve.acumulado := true;
                  ograve.SETOR := FieldbyName('SETOR_CRE').asString;
                  ograve.Centro := FieldbyName('CENTRO_CRE').asString;
                  ograve.NUM := oQuery.FieldbyName('NUM_MOD_CR').asString;
                  ograve.CODSER := oQuery.FieldbyName('CODSER_CRE').asString;
                  ograve.ttipomov := 21;
                  ograve.tipoarq := 2;
                  ograve.Ent_Sai := 1;
                  if NaoPegPrev then
                    begin
                      if PrecoCacau[i] <> 0 then
                        ograve.VLR_CAC :=
                          ptround(ograve.Valor / PrecoCacau[i], 5);
                    end;

                  PesqeGrave(TableProv, ograve);
                end;
              oQuery.next;
            end;
        end;

    end;
  oQuery.Destroy;

  /// // Pesquisas Para a Producao e Produtividade das Áreas

  // 07/12/2004
  oQuery := TAdoDataSet.Create(self);
  AreasBloco := TSTringList.Create;
  oAreaPlantio := TAreaRetocada.Create(self);
  oAreaPlantio.dataPesquisa := TMeses(MesesAno.Objects[(MesesAno.Count - 1)
    ]).datafim;

  // RateioVendas.Clear;

  ograve.Quadra := '';
  ograve.totarea := 0;
  ograve.tproduto := '';
  ograve.CODSER := '';
  ograve.NUM := '';
  AreasBloco.Clear;
        str := 'Select Glebas.Setor as Setor,Quadras.Gleba as Gleba,PRODUTO.Qua,PROD ,'+
         'SUBSTR(DTOS(DATAP),1,6) as AnoMes, SUM(QUANT_FR) as tprod, SUM(QUANT_PA) as tparceria, SUM(QUANT_RI) as tRemun  FROM Produto,'
        + 'QUADRAS,GLEBAS   WHERE (PRODUTO.QUA = Quadras.QUA) ' +
        ' and (Quadras.Gleba = Glebas.Cod) ' + ' and ' +
        ' DATAP BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
        TMeses(MesesAno.Objects[0]).dataini) + ''') and ' + ' CTOD(''' +
        FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[MesesAno.Count-1]).datafim) +
        ''') ' + ' and (ALLTRIM(DTOS(Quadras.FIM)) = '''')' +
        ' and (ALLTRIM(DTOS(Glebas.FIM)) = '''' )' +
        ' group by PROD,glebas.setor,Quadras.Gleba,PRODUTO.Qua,ANOMES ' +
        ' order by PROD,glebas.setor,Quadras.Gleba,PRODUTO.Qua,ANOMES ';
      oQuery := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', oQuery);

  for i := 0 to (MesesAno.Count - 1) do
    begin
             oQuery.Filter :='anomes = ''' + FormatDateTime('yyyymm',
        TMeses(MesesAno.Objects[i]).dataini) + ''' ';
      oQuery.Filtered := true;

      with oQuery do
        begin
          First;
          while not eof do
            begin
              ograve.SETOR := FieldbyName('SETOR').asString;
              ograve.Centro := FieldbyName('GLEBA').asString;
              ograve.tproduto := FieldbyName('PROD').asString;
              oAreaPlantio.Produto := FieldbyName('PROD').asString;
              // totprod := 0;
              // totparceria := 0;
              // totarea := 0;
              while (not eof) and (ograve.SETOR = FieldbyName('SETOR').asString)
                and (ograve.Centro = FieldbyName('GLEBA').asString) and
                (ograve.tproduto = FieldbyName('PROD').asString) do
                begin
                  // totprod := totprod + (FieldbyName('tprod').asFloat + FieldbyName('tremun').asFloat);
                  // totparceria := totparceria + oQuery.FieldbyName('tparceria').asFloat;
                  ograve.Quadra := FieldbyName('QUA').asString;
                  if AreasBloco.IndexOf(oQuery.FieldbyName('Qua').asString) = -1
                  then
                    begin
                      // oAreaRetocada.

                      // oGrave.totarea :=

                      oAreaPlantio.Quadra := ograve.Quadra;
                      oAreaPlantio.AtualizeDados;
                      if oAreaPlantio.areaestimada <> 0 then
                        ograve.totarea := oAreaPlantio.areaestimada
                      else
                        ograve.totarea := oAreaPlantio.areareal;

                      AreasBloco.Add(oQuery.FieldbyName('Qua').asString);
                      ograve.anomes := FormatDateTime('yyyymm',
                        TMeses(MesesAno.Objects[i]).dataini);
                      ograve.Valor := 0;
                      ograve.Quant := 0;

                      if (i = (MesesAno.Count - 1)) then
                        ograve.acumulado := false
                      else
                        ograve.acumulado := true;
                      ograve.ttipomov := 8;
                      ograve.tipoarq := 2;
                      ograve.Ent_Sai := 2;
                      PesqeGrave(TableProv, ograve);
                    end;
                  ograve.anomes := FormatDateTime('yyyymm',
                    TMeses(MesesAno.Objects[i]).dataini);
                  ograve.Valor :=
                    (FieldbyName('tprod').asFloat + FieldbyName('tremun')
                    .asFloat); // totprod;
                  ograve.Quant := oQuery.FieldbyName('tparceria').asFloat;
                  // totparceria;
                  ograve.totarea := 0;
                  ograve.Quadra := FieldbyName('QUA').asString;
                  if (i = (MesesAno.Count - 1)) then
                    ograve.acumulado := false
                  else
                    ograve.acumulado := true;
                  ograve.ttipomov := 8;
                  ograve.tipoarq := 2;
                  ograve.Ent_Sai := 2;
                  PesqeGrave(TableProv, ograve);
                  // totprod := 0;
                  // totparceria := 0;
                  // totarea := 0;
                  next;
                end;
            end;
        end;

    end;
  oQuery.Destroy;
  oAreaPlantio.Destroy;
  // receita Lisgadas a contratos de vendas
    AreasBloco.Free;

 oQuery := TAdoDataSet.Create(self);
  // (tipo = 21)
   str := 'SELECT SETOR,GLEBA,QUADRA,NUM_MOD,CODSER,VENDAS.PROD as PROD,SUBSTR(DTOS(VENDAS.DATA),1,6) as AnoMes,' +
        ' SUM(VENDAS.QUANT) as tquant, SUM(VENDAS.VALOR) as tval ' +
        '  FROM CTACENTR,vendas ' + '  where (CTACENTR.MOV_ID = VENDAS.MOV_ID) '
        + ' and ' + ' VENDAS.DATA BETWEEN CTOD(''' +
        FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[0]).dataini) +
        ''') and ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
        TMeses(MesesAno.Objects[MesesAno.Count - 1]).datafim) + ''') ' +

        ' and ( DBCR = ''C'') ' +
        ' group by Setor,Gleba,QUADRA,Num_mod,CodSer,PROD,anomes ' +
        ' order by Setor,Gleba,QUADRA,Num_mod,Codser,PROD,anomes ';

      oQuery := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '', oQuery);

  for i := 0 to MesesAno.Count - 1 do
    begin
       oQuery.Filter :='anomes = ''' + FormatDateTime('yyyymm',
        TMeses(MesesAno.Objects[i]).dataini) + ''' ';
      oQuery.Filtered := true;

      with oQuery do
        begin

          First;
          while not eof do
            begin
              ograve.SETOR := FieldbyName('SETOR').asString;
              ograve.Centro := FieldbyName('GLEBA').asString;
              ograve.Quadra := FieldbyName('QUADRA').asString;
              ograve.NUM := oQuery.FieldbyName('NUM_MOD').asString;
              ograve.CODSER := oQuery.FieldbyName('CODSER').asString;
              ograve.anomes := FormatDateTime('yyyymm',
                TMeses(MesesAno.Objects[i]).dataini);
              ograve.totarea := 0;
              ograve.tproduto := '';
              ograve.ttipomov := 31;
              ograve.tipoarq := 2;
              ograve.Ent_Sai := 1;
              ograve.Valor := oQuery.FieldbyName('tval').asFloat;
              ograve.Quant := 0;
              if (i = (MesesAno.Count - 1)) then
                ograve.acumulado := false
              else
                ograve.acumulado := true;
              if NaoPegPrev then
                begin
                  if PrecoCacau[i] <> 0 then
                    ograve.VLR_CAC := ptround(ograve.Valor / PrecoCacau[i], 5);
                end;

              PesqeGrave(TableProv, ograve);

              oQuery.next;
            end;
        end;
    end;
  oQuery.Destroy;

end;

function PrecoItemsPrg(NUM_mod, arq, chave, CODSER: string; tdata: Tdate;
  tsetor, tgleba: String): double;

var
  a: Integer;

begin
  result := 0;
  { with dmtrab.tblPrecoPrg do
    begin
    try
    indexName := 'IPRC2';
    except
    ShowMessage('Falta Index IPRC2');
    end;
    if active = false then
    active := true;
    indexdefs.Update;
    // if (chave = '670')  then
    // result := PesqPreco(DmTrab.tblPrecoPrg,tsetor,tgleba,num_mod,arq,codser,chave,tdata)
    // else
    result := PesqPreco(dmtrab.tblPrecoPrg, tsetor, tgleba, NUM_mod, arq,
    CODSER, chave, tdata);
    if result = 0 then
    result := PesqPreco(dmtrab.tblPrecoPrg, tsetor, '', NUM_mod, arq,
    CODSER, chave, tdata);
    if result = 0 then
    result := PesqPreco(dmtrab.tblPrecoPrg, '', '', NUM_mod, arq, CODSER,
    chave, tdata);
    end; }
end;

function PesqPreco(oTable: TAdoDataSet; tsetor, tgleba, NUM_mod, arq, CODSER,
  chave: string; tdata: Tdate): double;
begin
  { result := 0;
    with oTable do
    begin
    setkey;
    FieldbyName('SETOR').asString := tsetor;
    FieldbyName('GLEBA').asString := tgleba;
    FieldbyName('NUM_MOD').asString := NUM_mod;
    FieldbyName('ARQ').asString := arq;
    FieldbyName('CODSER').asString := CODSER;
    FieldbyName('CHAVE').asString := chave;
    FieldbyName('DATA').asDateTime := tdata;
    GoToNearest;
    if ((eof) or (bof)) then
    exit;

    if not((FieldbyName('NUM_MOD').asString = NUM_mod) and
    (FieldbyName('ARQ').asString = arq) and
    (FieldbyName('SETOR').asString = tsetor) and
    (FieldbyName('GLEBA').asString = tgleba) and
    (FieldbyName('CHAVE').asString = chave)) then
    Prior;

    while ((FieldbyName('NUM_MOD').asString = NUM_mod) and
    (FieldbyName('ARQ').asString = arq) and
    (FieldbyName('CHAVE').asString = chave) and (not bof)) and
    ((FormatDateTime('yyyymm', FieldbyName('DATA').asDateTime) >
    FormatDateTime('yyyymm', tdata))) do
    Prior;

    if ((FieldbyName('SETOR').asString <> tsetor) or
    (FieldbyName('GLEBA').asString <> tgleba)) then
    begin
    while ((FieldbyName('NUM_MOD').asString = NUM_mod) and
    (FieldbyName('ARQ').asString = arq) and
    (FieldbyName('CHAVE').asString = chave) and
    ((FieldbyName('SETOR').asString > tsetor) or
    (FieldbyName('GLEBA').asString <> tgleba)) and (not bof)) do
    Prior;
    end;

    if ((FieldbyName('NUM_MOD').asString = NUM_mod) and
    (FieldbyName('ARQ').asString = arq) and
    (FieldbyName('CHAVE').asString = chave) and
    (FieldbyName('SETOR').asString = tsetor) and
    (FieldbyName('GLEBA').asString = tgleba) and (not bof)) then
    result := FieldbyName('PUNIT').Value;
    end; }
end;

end.
