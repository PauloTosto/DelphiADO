unit Eventos_NF_Novo;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, ComCtrls, ExtCtrls, Db, DBctrls, DBGrids, System.JSon, funcoes_obj,
  variants, ntableAdo,
  ADODB, criteriaclass, OleDB, funcoes_uti, Datasnap.Provider,
  Datasnap.DBClient, funcoes_conversao,
  Data.DBXDataSnap
  //, IndyPeerImpl
  , Data.DBXCommon, Data.SqlExpr, DBXJSON,
  funcoes_parceria, vcl.Mask, NumEdit, MetodoExposto, AdoParsePt,
  funcoes_server, class_configura_adotable, faltereLoteProduto,
  Eventos_SetGet_text, funcoes_check, IniFiles, ACBrNFE,
  pcnConversaoNFE,pcnConversao, AcBrUtil, TypInfo, ACBrDFeUtil, fdisponiveisLotes;

{
  // Protótipo de uma class
}

type

  TNFiscais_Novo = class(TComponent)
  private
    FForm: TForm;
    FFormPesq: TForm;
    FdtData1: TDateTimePicker;
    FdtData2: TDateTimePicker;
    FcbPesquiseAvancado: TCheckBox;
    FRgSelecao: TRadioGroup;
    FRgCritica: TRadioGroup;
    FEdFazenda: TEdit;
    FEdCFOP: TEdit;

    FiltroFazenda: string;



    function GetPesquiseChecked(): boolean;
    function GetPeriodo(): String;

    procedure Valide_Quant(Sender: TField);
    procedure NFeLoteBeforePost(DataSet: TDataSet);
    procedure NFeLoteAfterPost(DataSet: TDataSet);

    procedure NFeLoteBeforeDelete(DataSet: TDataSet);
    procedure NFeLoteAfterDelete(DataSet: TDataSet);

    procedure Valide_Quant_V(Sender: TField);
    procedure NFeVendaBeforePost(DataSet: TDataSet);
    procedure NFeVendaAfterPost(DataSet: TDataSet);
    procedure NFeVendaBeforeDelete(DataSet: TDataSet);
    procedure NFeVendaAfterDelete(DataSet: TDataSet);

    Procedure Recarregue_Disponivel();

    function PegCritica(tabmestre, tabNFE, tabVenda: TAdoDataset): String;

  public
    // datasources
    FFormDisponivel: TfrmDisponiveisLotes;
    ACBrNFe1: TACBrNFe;

    dsMestre: TDataSource;
    dsItens: TDataSource;

    dsLoteDisp: TDataSource;
    dsNFeLote: TDataSource;

    dsVendaDisp: TDataSource;
    dsVendaPoDisp: TDataSource;
    dsNFeVenda: TDataSource;

    oPesquisa: TPesquisa;
    oMestre, oItens: TAdoFiltroEspecial;

    oLoteDisp, oNfeLote: TAdoFiltroEspecial;
    oVendaDisp, oVendaPoDisp, oNfeVenda: TAdoFiltroEspecial;

    adoNFiscal, adoItensFis, adoPesqPlacon: TAdoDataset;

    adoLote_Disp, adoNfe_lote: TAdoDataset;

    adoVenda_Disp, adoVendaPo_Disp, adoNfe_Venda: TAdoDataset;

    adoCNPJ: TAdoDataset;

    adoSomaSetor,adoLoteFazenda: TAdoDataset;

    dbcbTipoProdFiscal, dbcbTipoProdItens: TDbCombobox;

    ID_NFELOTE: Integer;

    constructor Create(AOwner: TComponent; oFormPesq: TForm; oForm: TForm;
      dtData1, dtData2: TDateTimePicker; cbPesquiseAvancado: TCheckBox;
      oRgSelecao, oRgCritica: TRadioGroup; oEdFazenda, oEdCFOP: TEdit);

    destructor Destroy; override;

    procedure MonteGrids;
    // procedure FiltroMestre(tdata1, tdata2: TDateTime);
    procedure FiltrosDetalhes(DataSet: TDataSet);

    procedure FiltrosNFeDisp(DataSet: TDataSet);
    procedure FiltrosVendaDisp(DataSet: TDataSet);
    procedure FiltrosVendaPoDisp(DataSet: TDataSet);

    procedure spMontaClick(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);

    procedure Consulte;

    procedure Preencha_ComboTipoProd(cbTipoProd: TComboBox);

    procedure Lerconfiguracao;

    procedure CrieTabelas;

    procedure CarregarNFeXML;
    // procedure CarregarClientesXML;

    procedure SelecaoIndex(index: Integer; fazenda, Cfop: String;
      Index_critica: Integer);

    Procedure LoteDisp_to_NFeLote;
    Procedure VendaDisp_to_NFeVenda;
    Procedure VendaPoDisp_to_NFeVenda;

    Procedure BusqueContaPlacon;

    function PegNumcodigo(codigo, nome: string): string;

    procedure Recarregue_FazendaDisponivel;
    Procedure Mostre_Disponivel();

    property PesquiseChecked: boolean read GetPesquiseChecked;
    property Periodo: string read GetPeriodo;

  end;

  TObjDOc = class(TObject)
    tDoc, tnum: string;
    tipo, certif: Integer;
    sdoquant: double;
    sdoValor: double;
  end;

  TobjTipoProd = Class(TObject)
    cod: Integer;
  End;

implementation

uses u_dmadofinan;

{ TNfiscais_Novo }
const
  CACAU_ = '  1';
  CACAUPO_ = ' 20';

constructor TNFiscais_Novo.Create(AOwner: TComponent; oFormPesq: TForm;
  oForm: TForm; dtData1, dtData2: TDateTimePicker;
  cbPesquiseAvancado: TCheckBox; oRgSelecao, oRgCritica: TRadioGroup;
  oEdFazenda, oEdCFOP: TEdit);
var
  str: string;
  // oQuery :TAdoDataset;
begin
  inherited Create(AOwner);
  CrieTabelas;
  adoNfe_lote := TAdoDataset.Create(self);

  adoLote_Disp := TAdoDataset.Create(self);

  adoNfe_Venda := TAdoDataset.Create(self);

  adoVenda_Disp := TAdoDataset.Create(self);

  adoVendaPo_Disp := TAdoDataset.Create(self);

  // pega os lotes que ainda não foram linkados a NFes de entrada e/ou os saldos de lotes ainda não linkados
  Recarregue_Disponivel;

  FFormPesq := oFormPesq;
  FForm := oForm;

  FdtData1 := dtData1;
  FdtData2 := dtData2;
  FcbPesquiseAvancado := cbPesquiseAvancado;

  FRgSelecao := oRgSelecao;
  FRgCritica := oRgCritica;
  FEdFazenda := oEdFazenda;
  FEdCFOP := oEdCFOP;

  FiltroFazenda := oEdFazenda.Text;

  FdtData1.Date := PrimeiroDiaMes(Date); // EncodeDate(Ano,Mes,Dia);
  FdtData2.Date := Date;

  oMestre := TAdoFiltroEspecial.Create(self);
  oItens := TAdoFiltroEspecial.Create(self);

  dsMestre := TDataSource.Create(self);
  dsItens := TDataSource.Create(self);

  oLoteDisp := TAdoFiltroEspecial.Create(self);
  oNfeLote := TAdoFiltroEspecial.Create(self);

  oVendaDisp := TAdoFiltroEspecial.Create(self);
  oVendaPoDisp := TAdoFiltroEspecial.Create(self);
  oNfeVenda := TAdoFiltroEspecial.Create(self);

  dsLoteDisp := TDataSource.Create(self);
  dsNFeLote := TDataSource.Create(self);
  dsVendaDisp := TDataSource.Create(self);
  dsVendaPoDisp := TDataSource.Create(self);
  dsNFeVenda := TDataSource.Create(self);

  adoPesqPlacon := TAdoDataset.Create(self);
  with oMestre do
  begin
    oTable := adoNFiscal; // 'TabMestreFis';
    oTable.Name := 'TabMestreFis';
    dsMestre.DataSet := oTable;

  end;

  with oItens do
  begin
    oTable := adoItensFis;
    oTable.Name := 'TabItensFis';
    dsItens.DataSet := oTable;

  end;

  with oLoteDisp do
  begin
    oTable := adoLote_Disp;
    oTable.Name := 'TabLoteDisp';
    dsLoteDisp.DataSet := oTable;
  end;

  with oNfeLote do
  begin
    oTable := adoNfe_lote;
    oTable.Name := 'TabNFeLote';
    dsNFeLote.DataSet := oTable;
  end;

  with oVendaDisp do
  begin
    oTable := adoVenda_Disp;
    oTable.Name := 'TabVendaDisp';
    dsVendaDisp.DataSet := oTable;
  end;

  with oVendaPoDisp do
  begin
    oTable := adoVendaPo_Disp;
    oTable.Name := 'TabVendaPoDisp';
    dsVendaPODisp.DataSet := oTable;
  end;

  with oNfeVenda do
  begin
    oTable := adoNfe_Venda;
    oTable.Name := 'TabNFeVenda';
    dsNFeVenda.DataSet := oTable;

  end;

  oPesquisa := TPesquisa.Create(self);
  oPesquisa.parent := FFormPesq;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;

  MonteGrids;

end;

destructor TNFiscais_Novo.Destroy;
begin

  adoLote_Disp.Destroy;
  adoNfe_lote.Destroy;
  adoVenda_Disp.Destroy;
  adoNfe_Venda.Destroy;

  inherited;
end;

function TNFiscais_Novo.PegCritica(tabmestre, tabNFE,
  tabVenda: TAdoDataset): String;
var
  totkg: double;
  bMark: TBytes;
  tfilter: string;
  filtered: boolean;
  tsort: string;
  controldisable: boolean;
begin
  result := '';

  if (tabmestre.FieldByName('TPNF').AsString = 'E') then
  begin
    if (tabmestre.FieldByName('CODFAZ').AsString <> '') and
      (tabmestre.FieldByName('PRODFIS').AsString = CACAU_) then
    begin
      totkg := 0;
      controldisable := tabNFE.ControlsDisabled;
      if (not controldisable) then
        tabNFE.DisableControls;

      bMark := tabNFE.GetBookmark();

      tfilter := tabNFE.Filter;
      tsort := tabNFE.Sort;
      filtered := tabNFE.filtered;
      // TabNFe.DisableControls;
      tabNFE.Filter := '(ITENSNF_ID = ' + tabmestre.FieldByName('NFISCAL')
        .AsString + ')';

      tabNFE.filtered := true;
      while not tabNFE.Eof do
      begin
        totkg := totkg + tabNFE.FieldByName('KG').AsFloat;
        tabNFE.Next;
      end;

      tabNFE.Filter := tfilter;
      tabNFE.Sort := tsort;
      tabNFE.filtered := filtered;
      try
        tabNFE.GotoBookmark(bMark);
      except
      end;
      if (not controldisable) then
        tabNFE.EnableControls;

      if (totkg = 0) then
        result := 'Nenhuma'
      else if (totkg <> tabmestre.FieldByName('QUANT_NF').AsFloat) then
        result := 'Incompleto'
      else if (totkg = tabmestre.FieldByName('QUANT_NF').AsFloat) then
        result := 'Completo';
      { if (UPPERCASE(copy(tabmestre.FieldByName('Evento').AsString,1,4)) = 'CANC')  then
        begin
        if totkg <> 0 then
        begin
        result := 'Delete Links';
        end;
        end; }

    end;
  end;
end;

function TNFiscais_Novo.PegNumcodigo(codigo, nome: string): string;
var
  cnpj: string;
  firma, desc: string;
begin

  //
  firma := '';
  cnpj := '';
  if codigo <> '' then
    cnpj := SoNumerico_inclueZero(codigo);
  dmadofinan.AtualQuery('FIRMA');
  with dmadofinan.qrFirmas do
  begin
    // open;
    filtered := false;

    if (trim(cnpj) <> '') then
    begin
      Filter := 'CNPJ = ' + QuotedStr(trim(cnpj));
      filtered := true;
      firma := '';
      desc := '';
      if RecordCount > 0 then
      begin
        firma := FieldByName('CONTABIL').AsString;
        desc := FieldByName('DESCRI').AsString;
      end;
      filtered := false;
    end;
    if firma <> '' then
    begin
      result := firma;
      exit;
    end;
  end;
  with dmadofinan.qrFirmas do
  begin

    First;
    while not Eof and (firma = '') do
    begin
      if (trim(FieldByName('CONTABIL').AsString) = '') then
      begin
        Next;
        continue;
      end;
      if POS(copy(UPPERCASE(nome), 1, 5), FieldByName('DESCRI').AsString) = 0 then
      begin
        Next;
        continue;
      end;
      firma := FieldByName('CONTABIL').AsString;
      Next;
    end;
  end;

  result := firma;
end;

procedure TNFiscais_Novo.CarregarNFeXML;

var
  i, j: Integer;
  // oEncapsulaFiscais.AdoNFiscal: TADODataSet;
  SR: TSearchRec;
  Lista, Eventos: TStrings;
  IniFile: String;
  Ini: TIniFile;
  cnpj: string;
  cUF: string;
  cUF_pad: string;
  modelo, serie: string;
  nf: string;
  mm, aa: string;
  incremento: Integer;
  CNPJ_pad, str: string;
  PATHNFE : String;

  adocidade: TAdoDataset;
  anomes_ini, anomes_fim: string;
  adoPegNumero: TAdoDataset;
  // cnpj das fazendas
  numid, ID_ItensFis: Integer;
  vCursor: TCUrsor;
  prodfis, exclusivo, tnumconta: string;
  Data: Tdate;
  quant_prod: double;
  cfop_mesmo: string;
  tliteral: string;
  totkg: double;
begin

  vCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  try

    anomes_ini := copy(FormatDateTime('yyyymm', FdtData1.Date), 3);
    anomes_fim := copy(FormatDateTime('yyyymm', FdtData2.Date), 3);
    {adocidade := TAdoDataset.Create(self);
    adocidade := DevolveQuery
      ('SELECT DISTINCT uf, subst(alltrim(str(codigo)), 1, 2) AS cUF ' +
      ' FROM   UF_Cidade', dmadofinan.PATH_TRABALHO, '', adocidade);
    adocidade.Filter := 'UF = ' + QuotedStr('BA');
    adocidade.filtered := true;
    cUF_pad := '';
    if (adocidade.RecordCount > 0) then
      cUF_pad := adocidade.FieldByName('cUcUF_pad := '29';F').AsString;
                  }



   { IniFile := ChangeFileExt(Application.ExeName, '.ini');

    Ini := TIniFile.Create(IniFile);
    try
      CNPJ_pad := Ini.ReadString('Emitente', 'CNPJ', '');
      PATHNFE := Ini.ReadString('Arquivos', 'PathNFe', '');

    finally
      Ini.Free;
    end;
     }
    cUF_pad := dmadofinan.cUF_pad;
    PATHNFE := dmadofinan.PATHNFE;
    CNPJ_pad := dmadofinan.CNPJ_pad;



    str := 'SELECT data, valor, CAST(CAST (doc AS NUMERIC(19,4)) AS INT) AS NumNFiscal, emissor, codigof, quant, '
      + 'e_orig, forn_cli, tp_ordem, tp_emissor FROM  nfiscal WHERE ' +
      ' (SUBSTR(DTOS(data),1,6) BETWEEN ' +
      QuotedStr(FormatDateTime('yyyymm', FdtData1.Date)) + ' and ' +
      QuotedStr(FormatDateTime('yyyymm', FdtData2.Date)) + ') ' +
      ' AND (alltrim(emissor) = ''20'') ' + ' ORDER BY NumNFiscal ';

    adoPegNumero := TAdoDataset.Create(self);
    adoPegNumero := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      adoPegNumero);

    Lista := TStringList.Create;
    Eventos := TStringList.Create;

    ACBrNFe1.NotasFiscais.clear;


    if FindFirst(PathNFe + '\' + '*.XML',
      faAnyFile, SR) = 0 then

    begin

      repeat

        if SR.Attr <> 0 then
        begin
          incremento := 0;
          if (POS('-procNfe', SR.Name) <> 0) or
            (POS('-nfe-sign', SR.Name) <> 0) or
            //(POS('-procNfe', SR.Name) <> 0) or
            (POS('-procEventoNfe', SR.Name) <> 0) then
          begin
            if (POS('-procEventoNfe', SR.Name) <> 0) or (POS('procEvento', SR.Name) <> 0) then
              incremento := 7;
            cUF := copy(SR.Name, incremento + 1, 2);
            aa := copy(SR.Name, incremento + 3, 2);
            mm := copy(SR.Name, incremento + 5, 2);
            cnpj := copy(SR.Name, incremento + 7, 14);
            modelo := copy(SR.Name, incremento + 21, 2);
            serie := copy(SR.Name, incremento + 23, 3);
            nf := copy(SR.Name, incremento + 26, 9);

            if (cUF = cUF_pad) and (cnpj = CNPJ_pad) and
              (((aa + mm) >= anomes_ini) and ((aa + mm) <= anomes_fim)) then
            begin
              if incremento = 0 then
                Lista.Add(SR.Name)
              else
                Eventos.Add(SR.Name)
            end;
          end;
        end;
      until FindNext(SR) <> 0;

      FindClose(SR);

    end
    else
    begin
      ShowMessage('Não Consegui acessar:'+PATHNFE);
      exit;
    end;

   //  CNPJ_pad := '33789469000100';     // NOELIO




    // Pegue os dados das tabelas
    str := 'SELECT id, itensnf_id, dbo.fnLoteId(setor, safra, lote,prod) as lote_id, dta_ent, dta_emi, kg, prod, lote, setor, '
      + 'safra, nfiscal, serie, forn_cli, e_orig, codigof, kg as kg_ant  ' +
      'FROM NFE_LOTE WHERE DTA_EMI BETWEEN CTOD(' +
      QuotedStr(FormatDateTime('mm/dd/yyyy', FdtData1.Date)) + ')' +
      ' and CTOD(' + QuotedStr(FormatDateTime('mm/dd/yyyy',
      FdtData2.Date)) + ')';

    oNfeLote.oTable.DisableControls;

    oNfeLote.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      oNfeLote.oTable);


    oNfeLote.oTable.FieldByName('KG').OnValidate := Valide_Quant;
    oNfeLote.oTable.BeforePost := NFeLoteBeforePost;
    oNfeLote.oTable.AfterPost := NFeLoteAfterPost;
    oNfeLote.oTable.BeforeDelete := NFeLoteBeforeDelete;
    oNfeLote.oTable.AfterDelete := NFeLoteAfterDelete;



    // oNfeLote.oTable.EnableControls;

    str := 'SELECT ' +
      ' id, id_venda, id_itens, safra, cont, prod, nfiscal, serie, dta_venda, '
      + 'dta_emi, prod_tp, certif, firma, cnpj, quant_v, valor_v, punit_v, valor_fis, '
      + 'quant_fis, punit_fis, e_orig, codigof, quant_v as quantv_ant ' +
      'FROM NFE_VENDA WHERE DTA_EMI BETWEEN CTOD(' +
      QuotedStr(FormatDateTime('mm/dd/yyyy', FdtData1.Date)) + ')' +
      ' and CTOD(' + QuotedStr(FormatDateTime('mm/dd/yyyy',
      FdtData2.Date)) + ')';

    oNfeVenda.oTable.DisableControls;
    oNfeVenda.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      oNfeVenda.oTable);

    oNfeVenda.oTable.FieldByName('QUANT_V').OnValidate := nil;
    oNfeVenda.oTable.BeforePost := nil;
    oNfeVenda.oTable.AfterPost := nil;
    oNfeVenda.oTable.BeforeDelete := nil;
    oNfeVenda.oTable.AfterDelete := nil;

    // oNfeVenda.oTable.EnableControls;

    oMestre.oTable.DisableControls;
    oMestre.oTable.AfterScroll := nil;
    oMestre.oTable.First;
    while not oMestre.oTable.Eof do
      oMestre.oTable.Delete;

    oItens.oTable.DisableControls;
    oItens.oTable.AfterScroll := nil;
    oItens.oTable.filtered := false;
    oItens.oTable.First;
    while not oItens.oTable.Eof do
      oItens.oTable.Delete;
    ID_ItensFis := 0;
    numid := 0;
    for i := 0 to Lista.Count - 1 do
    begin
      ACBrNFe1.NotasFiscais.LoadFromFile(PathNFe
        + '\' + Lista[i]);

      with ACBrNFe1.NotasFiscais[ACBrNFe1.NotasFiscais.Count - 1].NFe do
      begin
        Data := strtodate(datetostr(Ide.dEmi));
        if not((Data >= FdtData1.Date) and (Data <= FdtData2.Date)) then
          continue;

        for j := 0 to Eventos.Count - 1 do
        begin
          if (copy(Lista[i], 1, 35) = copy(Eventos[j], 7 + 1, 35)) then
            ACBrNFe1.EventoNFe.LerXML(PATHNFE +
              '\' + Eventos[j])
        end;

        oMestre.oTable.Insert;
        inc(numid, 1);
        oMestre.oTable.FieldByName('ID').asInteger := numid;
        oMestre.oTable.FieldByName('NOME').AsString := Lista[i];
        oMestre.oTable.FieldByName('NATOP').AsString := Ide.natOp;

        oMestre.oTable.FieldByName('DtaEmi').asDateTime := Data;

        oMestre.oTable.FieldByName('NFISCAL').asInteger := Ide.nNF;
        oMestre.oTable.FieldByName('SERIE').asInteger := Ide.serie;
        oMestre.oTable.FieldByName('TPNF').AsString :=
          UPPERCASE(copy(GetEnumName(TypeInfo(TpcnTipoNFe),
          Integer(Ide.tpNF)), 3));

        oMestre.oTable.FieldByName('IDDEST').AsString :=
          UPPERCASE(copy(GetEnumName(TypeInfo(TpcnDestinoOperacao),
          Integer(Ide.idDest)), 3));

        oMestre.oTable.FieldByName('FINNF').AsString :=
          UPPERCASE(copy(GetEnumName(TypeInfo(TpcnFinalidadeNFe),
          Integer(Ide.finNFe)), 3));

        if ((Integer(Ide.tpNF) = 0)) then
        begin
          // entrada
          adoCNPJ.Filter := '(CODFAZ = '''') and ' + '(CNPJ = ' +
            QuotedStr(Emit.CNPJCPF) + ')';
          adoCNPJ.filtered := true;
          if adoCNPJ.RecordCount > 0 then
          begin
            adoCNPJ.Filter := '(CODFAZ <> '''') and ' + '(CNPJ = ' +
              QuotedStr(dest.CNPJCPF) + ')';
            adoCNPJ.filtered := true;
            if (adoCNPJ.RecordCount > 0) then
            begin
              oMestre.oTable.FieldByName('CODFAZ').AsString :=
                adoCNPJ.FieldByName('CODFAZ').AsString;
              oMestre.oTable.FieldByName('xLgr').AsString :=
                dest.EnderDest.xLgr;

            end
          end;
        end;

        oMestre.oTable.FieldByName('DEST_CNPJ').AsString := dest.CNPJCPF;
        if (Length(oMestre.oTable.FieldByName('DEST_CNPJ').AsString) > 11) then
          oMestre.oTable.FieldByName('DEST_TPDOC').AsString := 'CNPJ'
        else if (Length(oMestre.oTable.FieldByName('DEST_CNPJ').AsString) > 1)
        then
          oMestre.oTable.FieldByName('DEST_TPDOC').AsString := 'CPF'
        else
          oMestre.oTable.FieldByName('DEST_TPDOC').AsString := '';
        if (dest.idEstrangeiro <> '') then
          oMestre.oTable.FieldByName('DEST_CNPJ').AsString :=
            dest.idEstrangeiro;
        // Dest.
        oMestre.oTable.FieldByName('DEST_NOME').AsString := dest.xNome;

        if (oMestre.oTable.FieldByName('TPNF').AsString = 'S') then
        begin
          tnumconta := PegNumcodigo(dest.CNPJCPF, dest.xNome);
          oMestre.oTable.FieldByName('FIRMA').AsString := tnumconta;
        end;

        ACBrNFe1.EventoNFe.idLote := ACBrNFe1.NotasFiscais.Count - 1;
        for j := 0 to ACBrNFe1.EventoNFe.Evento.Count - 1 do
        begin
          oMestre.oTable.FieldByName('Evento').AsString :=
            ACBrNFe1.EventoNFe.Evento.Items[j].InfEvento.DescEvento;

          if (ACBrNFe1.EventoNFe.Evento.Items[j]
            .InfEvento.tpEvento = teCancelamento) then
          begin
            oMestre.oTable.FieldByName('ObsEvento').AsString :=
              UTF8Encode(ACBrNFe1.EventoNFe.Evento.Items[j]
              .InfEvento.detEvento.xJust);

          end
          else
          begin
            oMestre.oTable.FieldByName('ObsEvento').AsString :=
              UTF8Encode(ACBrNFe1.EventoNFe.Evento.Items[j]
              .InfEvento.detEvento.xCorrecao);
          end;

        end;
        ACBrNFe1.EventoNFe.Evento.clear;
        // detalhe
        prodfis := '';
        exclusivo := '';
        quant_prod := 0;

        cfop_mesmo := '';

        for j := 0 to Det.Count - 1 do
        begin
          with Det.Items[j] do
          begin

            oItens.oTable.Insert;
            inc(ID_ItensFis, 1);
            oItens.oTable.FieldByName('ID').asInteger := ID_ItensFis;
            oItens.oTable.FieldByName('ID_NF').asInteger := Ide.nNF;
            dmadofinan.QrCatProd.Filter := 'ST_FISC = ' + QuotedStr(Prod.cProd);
            dmadofinan.QrCatProd.filtered := true;
            if (dmadofinan.QrCatProd.RecordCount > 0) then
            begin
              oItens.oTable.FieldByName('cProd').AsString :=
                dmadofinan.QrCatProd.FieldByName('COD').AsString;
              if prodfis = '' then
              begin
                prodfis := dmadofinan.QrCatProd.FieldByName('COD').AsString;
                exclusivo := 'S';
              end
              else
              begin
                if (trim(prodfis) <>
                  trim(dmadofinan.QrCatProd.FieldByName('COD').AsString)) then
                begin
                  exclusivo := 'N';
                  if dmadofinan.QrCatProd.FieldByName('COD').AsString = CACAU_
                  then
                    prodfis := dmadofinan.QrCatProd.FieldByName('COD').AsString;
                end;
              end;
            end;
            oItens.oTable.FieldByName('xProd').AsString := Prod.cProd + ' ' +
              Prod.xProd;
            oItens.oTable.FieldByName('cUNID').AsString := Prod.uCom;
            oItens.oTable.FieldByName('cPUNIT').AsFloat := Prod.vUnCom;
            oItens.oTable.FieldByName('cQuant').AsFloat := Prod.qCom;
            quant_prod := quant_prod + Prod.qCom;
            oItens.oTable.FieldByName('cVlr').AsFloat := Prod.vProd;
            oItens.oTable.FieldByName('CFOP').AsString := Prod.Cfop;
            cfop_mesmo := Prod.Cfop;
            oItens.oTable.FieldByName('InfAdPROD').AsString := infAdProd;

            oItens.oTable.Post;

          end;
        end;

        oMestre.oTable.FieldByName('PRODFIS').AsString := prodfis;
        oMestre.oTable.FieldByName('CFOP').AsString := cfop_mesmo;

        oMestre.oTable.FieldByName('PROD_EXC').AsString := exclusivo;
        oMestre.oTable.FieldByName('vlrNF').AsFloat := total.ICMSTot.vNF;
        oMestre.oTable.FieldByName('Quant_NF').AsFloat := quant_prod;

        oMestre.oTable.FieldByName('CRITICA').AsString :=
          PegCritica(oMestre.oTable, oNfeLote.oTable, oNfeVenda.oTable);

      end;

      // rotina de desligar automaticamente notas canceladas de entrada
     if ((omestre.otable.FieldByName('TPNF').AsString = 'E') and
        (omestre.otable.FieldByName('CODFAZ').AsString <> '') and
        (omestre.otable.FieldByName('PRODFIS').AsString = CACAU_) and
         (UPPERCASE(copy(omestre.otable.FieldByName('Evento').AsString,1,4)) = 'CANC')) then
      begin
         oNfeLote.oTable.Filter := '(ITENSNF_ID = ' + oMestre.oTable.FieldByName
          ('NFISCAL').AsString + ')';
         oNfeLote.oTable.Filtered := true;
         if oNfeLote.oTable.RecordCount > 0 then
         begin
            oNfeLote.oTable.BeforeDelete := NFeLoteBeforeDelete;
            while (oNfeLote.oTable.RecordCount > 0) do
            begin
                oNfeLote.oTable.Delete;
            end;
            oNfeLote.oTable.BeforeDelete := nil;
         end;
         oNfeLote.oTable.filter := '';
         oNfeLote.oTable.filtered := false;
      end;


      oMestre.oTable.Post;
    end;

    SelecaoIndex(FRgSelecao.ItemIndex, FEdFazenda.Text, FEdCFOP.Text,
      FRgCritica.ItemIndex);
    //

    if FRgSelecao.ItemIndex = 1 then
    begin
      // o
      oItens.oTable.AfterScroll := FiltrosNFeDisp;
    end
    else if FRgSelecao.ItemIndex = 2 then
    begin
      // o
      oItens.oTable.AfterScroll := FiltrosVendaDisp;
    end
    else if FRgSelecao.ItemIndex = 3 then
    begin
      // o
      oItens.oTable.AfterScroll := FiltrosVendaPoDisp;
    end;



    oNfeLote.oTable.FieldByName('KG').OnValidate := Valide_Quant;
    oNfeLote.oTable.BeforePost := NFeLoteBeforePost;
    oNfeLote.oTable.AfterPost := NFeLoteAfterPost;
    oNfeLote.oTable.BeforeDelete := NFeLoteBeforeDelete;
    oNfeLote.oTable.AfterDelete := NFeLoteAfterDelete;


     oNfeVenda.oTable.FieldByName('QUANT_V').OnValidate := Valide_Quant_V;

    oNfeVenda.oTable.BeforePost := NFeVendaBeforePost;
    oNfeVenda.oTable.AfterPost := NFeVendaAfterPost;
    oNfeVenda.oTable.BeforeDelete := NFeVendaBeforeDelete;
    oNfeVenda.oTable.AfterDelete := NFeVendaAfterDelete;



    oNfeVenda.oTable.EnableControls;
    oNfeLote.oTable.EnableControls;

    oItens.oTable.EnableControls;

    oMestre.oTable.First;
    oMestre.oTable.EnableControls;

    // Consulte;
  finally
    Screen.Cursor := vCursor;
  end;
end;

procedure TNFiscais_Novo.Consulte;
begin
  oMestre.oTable.DisableControls;
  oItens.oTable.DisableControls;

  oMestre.oTable.AfterScroll := nil;
  oMestre.oTable.AfterScroll := FiltrosDetalhes;

  dsMestre.DataSet := oMestre.oTable;
  dsItens.DataSet := oItens.oTable;

  oMestre.oTable.EnableControls;
  oItens.oTable.EnableControls;
end;

procedure TNFiscais_Novo.CrieTabelas;
begin
  adoNFiscal := TAdoDataset.Create(self);
  with adoNFiscal do
  begin
    with FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'Nome';
      DataType := ftString;
      size := 58;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'NATOP';
      DataType := ftString;
      size := 25;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'DtaEmi';
      DataType := ftDate;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'TPNF';
      DataType := ftString;
      size := 1;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'IDDEST';
      DataType := ftString;
      size := 15;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'FINNF';
      DataType := ftString;
      size := 10;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'Evento';
      DataType := ftString;
      size := 30;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'NFiscal';
      DataType := ftInteger;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'Serie';
      DataType := ftInteger;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'VlrNF';
      DataType := ftFloat;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'Quant_NF';
      DataType := ftFloat;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'CFOP';
      DataType := ftString;
      size := 10;
    end;
    // destino
    with FieldDefs.AddFieldDef do
    begin
      Name := 'DEST_CNPJ';
      DataType := ftString;
      size := 14;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'DEST_TPDOC';
      DataType := ftString;
      size := 4;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'DEST_NOME';
      DataType := ftString;
      size := 80;
    end;
    { with FieldDefs.AddFieldDef do
      begin
      Name := 'NUMCONTA';
      DataType := ftString;
      size := 8;
      end; }
    with FieldDefs.AddFieldDef do
    begin
      Name := 'DESC2';
      DataType := ftString;
      size := 25;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'CODFAZ';
      DataType := ftString;
      size := 2;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'FIRMA';
      DataType := ftString;
      size := 8;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'xLgr';
      DataType := ftString;
      size := 25;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'dest_IE';
      DataType := ftString;
      size := 14;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'PRODFIS';
      DataType := ftString;
      size := 3;
    end;
    { with FieldDefs.AddFieldDef do
      begin
      Name := 'CFOP';
      DataType := ftString;
      size := 10;
      end;
    }
    with FieldDefs.AddFieldDef do
    begin
      Name := 'PROD_EXC';
      DataType := ftString;
      size := 1;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'CRITICA';
      DataType := ftString;
      size := 25;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'ObsEvento';
      DataType := ftString;
      size := 600;
    end;

  end;
  adoNFiscal.CreateDataSet;

  adoItensFis := TAdoDataset.Create(self);
  with adoItensFis do
  begin
    with FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'ID_NF';
      DataType := ftInteger;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'cPROD';
      DataType := ftString;
      size := 3;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'xPROD';
      DataType := ftString;
      size := 40;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'cUNid';
      DataType := ftString;
      size := 10;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'cQuant';
      DataType := ftFloat;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'cPUnit';
      DataType := ftFloat;
    end;

    //
    with FieldDefs.AddFieldDef do
    begin
      Name := 'cVlr';
      DataType := ftFloat;
    end;
    // codigof

    with FieldDefs.AddFieldDef do
    begin
      Name := 'CFOP';
      DataType := ftString;
      size := 10;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'InfAdPROD';
      DataType := ftString;
      size := 255;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'sdoQuant';
      DataType := ftFloat;
    end;

  end;
  adoItensFis.CreateDataSet;

  adoCNPJ := TAdoDataset.Create(self);
  with adoCNPJ do
  begin
    with FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'CNPJ';
      DataType := ftString;
      size := 14;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'codfaz';
      DataType := ftString;
      size := 2;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_INI_rain';
      DataType := ftDate;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_FIM_rain';
      DataType := ftDate;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_INI_UTZ';
      DataType := ftDate;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_FIM_UTZ';
      DataType := ftDate;
    end;

  end;
  adoCNPJ.CreateDataSet;
  adoCNPJ.Insert;
  adoCNPJ.FieldByName('ID').asInteger := 1;
  adoCNPJ.FieldByName('CNPJ').AsString := '14512735000109';
  adoCNPJ.FieldByName('CODFAZ').AsString := '';
  adoCNPJ.Post;
  adoCNPJ.Insert;
  adoCNPJ.FieldByName('ID').asInteger := 2;
  adoCNPJ.FieldByName('CNPJ').AsString := '14512735000109';
  adoCNPJ.FieldByName('CODFAZ').AsString := ' 5';
  adoCNPJ.FieldByName('DTA_INI_RAIN').asDateTime := strtodate('01/01/2010');
  adoCNPJ.FieldByName('DTA_INI_UTZ').asDateTime := strtodate('01/01/2013');
  adoCNPJ.Post;
  adoCNPJ.Insert;
  adoCNPJ.FieldByName('ID').asInteger := 3;
  adoCNPJ.FieldByName('CNPJ').AsString := '14512735000885';
  adoCNPJ.FieldByName('CODFAZ').AsString := ' 2';
  adoCNPJ.Post;
  adoCNPJ.Insert;
  adoCNPJ.FieldByName('ID').asInteger := 4;
  adoCNPJ.FieldByName('CNPJ').AsString := '14512735000532';
  adoCNPJ.FieldByName('CODFAZ').AsString := ' 3';
  // adoCNPJ.FieldByName('DTA_INI_RAIN').AsDateTime := strtodate('01/01/2010');
  adoCNPJ.FieldByName('DTA_INI_UTZ').asDateTime := strtodate('01/01/2013');
  adoCNPJ.Post;
  adoCNPJ.Insert;
  adoCNPJ.FieldByName('ID').asInteger := 5;
  adoCNPJ.FieldByName('CNPJ').AsString := '14512735000451';
  adoCNPJ.FieldByName('CODFAZ').AsString := ' 4';
  // adoCNPJ.FieldByName('DTA_INI_RAIN').AsDateTime := strtodate('01/01/2010');
  adoCNPJ.FieldByName('DTA_INI_UTZ').asDateTime := strtodate('01/01/2013');
  adoCNPJ.Post;
  adoCNPJ.Insert;
  adoCNPJ.FieldByName('ID').asInteger := 6;
  adoCNPJ.FieldByName('CNPJ').AsString := '14512735000702';
  adoCNPJ.FieldByName('CODFAZ').AsString := ' 6';
  adoCNPJ.FieldByName('DTA_INI_RAIN').asDateTime := strtodate('01/01/2010');
  adoCNPJ.FieldByName('DTA_INI_UTZ').asDateTime := strtodate('01/01/2013');
  adoCNPJ.Post;
  adoCNPJ.Insert;
  adoCNPJ.FieldByName('ID').asInteger := 7;
  adoCNPJ.FieldByName('CNPJ').AsString := '14512735000613';
  adoCNPJ.FieldByName('CODFAZ').AsString := ' 8';
  adoCNPJ.FieldByName('DTA_INI_RAIN').asDateTime := strtodate('01/01/2010');
  adoCNPJ.FieldByName('DTA_INI_UTZ').asDateTime := strtodate('01/01/2013');
  adoCNPJ.Post;
  adoCNPJ.Insert;
  adoCNPJ.FieldByName('ID').asInteger := 8;
  adoCNPJ.FieldByName('CNPJ').AsString := '14512735000370';
  adoCNPJ.FieldByName('CODFAZ').AsString := ' 9';
  adoCNPJ.FieldByName('DTA_INI_RAIN').asDateTime := strtodate('01/01/2010');
  adoCNPJ.FieldByName('DTA_INI_UTZ').asDateTime := strtodate('01/01/2013');
  adoCNPJ.Post;

end;

procedure TNFiscais_Novo.Preencha_ComboTipoProd(cbTipoProd: TComboBox);
var
  otipo: TobjTipoProd;
begin
  if (cbTipoProd <> nil) then
  begin
    cbTipoProd.clear;
    otipo := TobjTipoProd.Create;
    otipo.cod := -1;
    cbTipoProd.Items.AddObject('TODOS', otipo);

  end;
  dmadofinan.AtualQuery('TIPOPROD');
  with dmadofinan.QrTipoProd do
  begin
    filtered := false;
    Sort := 'cod';
    First;
    while not Eof do
    begin
      otipo := TobjTipoProd.Create;
      otipo.cod := FieldByName('COD').asInteger;
      // dbcbTipoProdItens.Items.AddObject(FieldByName('DESCRICAO').asString, otipo);
      if (FieldByName('COD').asInteger = 0) or
        (FieldByName('COD').asInteger = 11) or
        (FieldByName('COD').asInteger = 1) or (FieldByName('COD').asInteger = 21)
      then
      begin
        dbcbTipoProdFiscal.Items.AddObject(FieldByName('DESCRICAO')
          .AsString, otipo);
        dbcbTipoProdItens.Items.AddObject(FieldByName('DESCRICAO')
          .AsString, otipo);
        if (cbTipoProd <> nil) then
          cbTipoProd.Items.AddObject(FieldByName('DESCRICAO').AsString, otipo);
      end;
      Next;
    end;
    First;
    // active := false;
  end;
  if (cbTipoProd <> nil) then
    if cbTipoProd.Items.Count > 0 then
      cbTipoProd.ItemIndex := 0;

end;

procedure TNFiscais_Novo.Mostre_Disponivel;
var

  tsetor: string;
  tfilter,tsort :string;
  bMark : TBytes;
  filtered : boolean;

begin

 // if (frmDisponiveisLotes <> nil) and (frmDisponiveisLotes.oFrmFiltro <> nil)
 // then
  //  exit;

{  adoLote_Disp.DisableControls;
  tfilter := adoLote_Disp.Filter;
  filtered := adoLote_Disp.Filtered;
  tsort := adoLote_Disp.Sort;
  bMark := adoLote_Disp.GetBookmark;
 }
  //adoVenda_Disp.DisableControls;

  //Recarregue_Disponivel;
  //

  Recarregue_FazendaDisponivel;

  Application.CreateForm(TfrmDisponiveisLotes, FFormDisponivel);

  adoSomaSetor.filtered := false;
  adoSomaSetor.First;
   FFormDisponivel.oFrmFiltro := TAdoFiltroEspecial.Create
    ( FFormDisponivel);

    FFormDisponivel.oFrmDetalhes := TAdoFiltroEspecial.Create
    ( FFormDisponivel);


  with  FFormDisponivel.oFrmFiltro do
  begin
    oTable := adoSomaSetor;
    oTable.Name := 'TabDisp';
     FFormDisponivel.dsDisponivel.DataSet := oTable;
    DBGrid :=  FFormDisponivel.DBGDisponivel;
     FFormDisponivel.DBGDisponivel.DataSource :=
       FFormDisponivel.dsDisponivel;

  end;

  with  FFormDisponivel.oFrmDetalhes do
  begin
    oTable := adoLoteFazenda;
    oTable.Name := 'TabFaz';
     FFormDisponivel.dsDetalhes.DataSet := oTable;
    DBGrid :=  FFormDisponivel.DBGDetalhes;
     FFormDisponivel.DBGDetalhes.DataSource :=
       FFormDisponivel.dsDetalhes;
  end;



  with  FFormDisponivel.oFrmFiltro do
  begin
    Campos.clear;

    Campos.Add('SETOR');
    Campos.Cabecalho[Campos.Count - 1] := 'Setor';
    Campos.Tamanho[Campos.Count - 1] := 5;

    Campos.Add('INICIO');
    Campos.Cabecalho[Campos.Count - 1] := 'Inicio';

    Campos.Add('FIM');
    Campos.Cabecalho[Campos.Count - 1] := 'Fim';

    Campos.Add('QUANT');
    Campos.Cabecalho[Campos.Count - 1] := 'Disp.(kg)';
    Campos.Tamanho[Campos.Count - 1] := 12;
    ConfigureDbGrid;
  end;

  with  FFormDisponivel.oFrmDetalhes do
  begin
    Campos.clear;
      //tippProd,setor, prod, safra, lote, apronte,dta_ent, benef, kg_ent,iif(dta_ent<>ctod(''''),dta_ent,apronte) as dta_informe, '+
      //  'iif(kg_ent=0,benef,kg_ent) as SDOKG_ENT,'
    Campos.Add('SAFRA');
    Campos.Cabecalho[Campos.Count - 1] := 'Safra';
    Campos.Tamanho[Campos.Count - 1] := 5;

    Campos.Add('SETOR');
    Campos.Cabecalho[Campos.Count - 1] := 'Setor';
    Campos.Tamanho[Campos.Count - 1] := 5;
    Campos.Add('LOTE');
    Campos.Cabecalho[Campos.Count - 1] := 'Lote';
    Campos.Tamanho[Campos.Count - 1] := 5;

    Campos.Add('Apronte');
    Campos.Cabecalho[Campos.Count - 1] := 'Apronte';
    Campos.Tamanho[Campos.Count - 1] := 10;

    Campos.Add('benef');
    Campos.Cabecalho[Campos.Count - 1] := 'Faz(kg)';
    Campos.Tamanho[Campos.Count - 1] := 10;


    Campos.Add('dta_ent');
    Campos.Cabecalho[Campos.Count - 1] := 'Dta Dep';
    Campos.Tamanho[Campos.Count - 1] := 10;

    Campos.Add('kg_ent');
    Campos.Cabecalho[Campos.Count - 1] := 'Depos(kg)';
    Campos.Tamanho[Campos.Count - 1] := 10;


    Campos.Add('SDOKG_ENT');
    Campos.Cabecalho[Campos.Count - 1] := 'Disp.(kg)';
    Campos.Tamanho[Campos.Count - 1] := 12;
    ConfigureDbGrid;
  end;




   FFormDisponivel.ShowModal();


  // FFormDisponivel := TfrmDisponiveisLotes


  {adoLote_Disp.Filter := tfilter;
  adoLote_Disp.Filtered := filtered;
  adoLote_Disp.Sort := tsort;
  try
  adoLote_Disp.GotoBookmark(BMark);
  except
  end;


  adoLote_Disp.EnableControls;}
  //adoVenda_Disp.EnableControls;

end;
procedure TNFiscais_Novo.Recarregue_FazendaDisponivel;
var
  str,tsetor: string;
  //adoLoteFazenda:TAdoDataSet;
//  idsetor : integer;
listtable:TList;
oJson : TJsonArray;
begin

  adoSomaSetor := TAdoDataset.Create(self);
  with adoSomaSetor do
  begin
     with FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'Setor';
      DataType := ftString;
      size := 2;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'Inicio';
      DataType := ftDate;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'Fim';
      DataType := ftDate;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'Quant';
      DataType := ftFloat;
    end;
  end;
  adoSomaSetor.CreateDataSet;

  adoLoteFazenda := TAdoDataSet.Create(self);


 { listtable := TList.Create;
  listtable.Add(adoLoteFazenda);
  oJson := TJsonArray.Create;
//  oJson.Add('naograve=' + inttostr(1));
  oJson.Add('sp_numero=502');
  listtable := Devolve_SP_MULTI(oJson, listtable);
  adoLoteFazenda := TAdoDAtaSet(listtable[0]);
  }



 str := 'SELECT  id, id_lote, tipoProd,setor, prod, safra, lote, apronte,dta_ent, benef, kg_ent,'+
     'iif(dta_ent<>ctod(''''),dta_ent,apronte) as dta_informe, '+
        'iif(kg_ent=0,benef,kg_ent) as SDOKG_ENT,'
    + ' (SELECT SUM(kg) from nfe_lote where (lote.ID_LOTE = lote_ID ) '+
    'and (nfiscal<>9999999) ) AS ACUM_ANT '
    + ' FROM lote  WHERE ' +
    ' EXISTS (SELECT 1 AS Expr1  FROM  nfe_lote  WHERE (lote_ID = lote.ID_LOTE) AND (nfiscal <> 9999999)) '
    + ' AND (prod = ''  1'') AND (benef <> 0) or ' +
    ' (prod = ''  1'') AND (benef <> 0) and (NOT EXISTS ' +
    ' (SELECT 1 AS Expr1 FROM nfe_lote nfe_lote_1  WHERE    (lote_ID = lote.ID_LOTE))) ';

  AdoLoteFazenda := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', AdoLoteFazenda);


  AdoLoteFazenda.Filter := 'ACUM_ANT <> null';
  AdoLoteFazenda.filtered := true;

  while not AdoLoteFazenda.Eof do
  begin
    AdoLoteFazenda.Edit;
    AdoLoteFazenda.FieldByName('SDOKG_ENT').AsFloat :=
      AdoLoteFazenda.FieldByName('SDOKG_ENT').AsFloat - AdoLoteFazenda.FieldByName
      ('ACUM_ANT').AsFloat;
    AdoLoteFazenda.Post;
    AdoLoteFazenda.Next;
  end;
  AdoLoteFazenda.Filter := '';
  AdoLoteFazenda.filtered := false;
  AdoLoteFazenda.First;


  // SDOKG_ENT
  AdoLoteFazenda.Filter := '';
  AdoLoteFazenda.filtered := false;
  AdoLoteFazenda.First;
  AdoLoteFazenda.Sort := 'SETOR,dta_informe';
  AdoLoteFazenda.Filter := 'SDOKG_ENT <> 0';
  AdoLoteFazenda.filtered := true;
  AdoLoteFazenda.First;
  //idsetor := 0;
  while (not AdoLoteFazenda.Eof) do
  begin
    tsetor := AdoLoteFazenda.FieldByName('SETOR').AsString;
    if tsetor = ' 1' then
      tsetor := ' 2';
    adoSomaSetor.Filter := 'SETOR = ' + QuotedStr(tsetor);
    adoSomaSetor.filtered := true;
    if (adoSomaSetor.RecordCount = 0) then
    begin
     // inc(idsetor,1);
       adoSomaSetor.Insert;
      //adoSomaSetor.FieldByName('ID').AsInteger := idSetor;
      adoSomaSetor.FieldByName('SETOR').AsString := tsetor;
      adoSomaSetor.FieldByName('QUANT').AsFloat :=
        AdoLoteFazenda.FieldByName('SDOKG_ENT').AsFloat;
      adoSomaSetor.FieldByName('INICIO').asDateTime :=
        AdoLoteFazenda.FieldByName('dta_informe').asDateTime;
      adoSomaSetor.FieldByName('FIM').asDateTime :=
        AdoLoteFazenda.FieldByName('dta_informe').asDateTime;
      adoSomaSetor.Post;
    end
    else
    begin
      adoSomaSetor.Edit;
      adoSomaSetor.FieldByName('SETOR').AsString := tsetor;
      adoSomaSetor.FieldByName('QUANT').AsFloat :=
        adoSomaSetor.FieldByName('QUANT').AsFloat + AdoLoteFazenda.FieldByName
        ('SDOKG_ENT').AsFloat;
      if adoSomaSetor.FieldByName('INICIO').asDateTime >
        AdoLoteFazenda.FieldByName('dta_informe').asDateTime then
        adoSomaSetor.FieldByName('INICIO').asDateTime :=
          AdoLoteFazenda.FieldByName('dta_informe').asDateTime;
      if adoSomaSetor.FieldByName('FIM').asDateTime < AdoLoteFazenda.FieldByName
        ('dta_informe').asDateTime then
        adoSomaSetor.FieldByName('FIM').asDateTime :=
          AdoLoteFazenda.FieldByName('dta_informe').asDateTime;
      adoSomaSetor.Post;
    end;
    AdoLoteFazenda.Next;
  end;

//  AdoLoteFazenda.Destroy;



end;




procedure TNFiscais_Novo.Recarregue_Disponivel;
var
  str: string;
  listtable:TList;
  oJson : TJsonArray;
begin
          // alterei lote.id para lote.Lote_id
  str := 'SELECT  id, id_lote, setor, prod, safra, lote, dta_ent, benef, kg_ent,kg_ent as SDOKG_ENT,'
    + ' (SELECT SUM(kg) from nfe_lote where (lote.id_lote = lote_id) and (nfiscal<>9999999) ) AS ACUM_ANT '
    + ' FROM lote  WHERE ' +
    ' EXISTS (SELECT 1 AS Expr1  FROM  nfe_lote  WHERE (lote_id = lote.id_lote) AND (nfiscal <> 9999999)) '
    + ' AND (prod = ''  1'') AND (benef <> 0) or ' +
    ' (prod = ''  1'') AND (benef <> 0) and (NOT EXISTS ' +
    ' (SELECT 1 AS Expr1 FROM nfe_lote nfe_lote_1  WHERE        (lote_id = lote.id_lote))) ';

  adoLote_Disp := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoLote_Disp);


{  listtable := TList.Create;
  listtable.Add(adoLote_Disp);
  listtable.Add(adoNfe_lote);
  listtable.Add(adoVenda_Disp);
  listtable.Add(adoNfe_Venda);

  oJson := TJsonArray.Create;
  oJson.Add('sp_numero=501');
  listtable := Devolve_SP_MULTI(oJson, listtable);

  adoLote_Disp := TAdoDAtaSet(listtable[0]);
  adoNfe_lote := TAdoDAtaSet(listtable[1]);
  adoVenda_Disp := TAdoDAtaSet(listtable[2]);
  adoNfe_Venda :=  TAdoDAtaSet(listtable[3]);
 }



  adoLote_Disp.Filter := 'ACUM_ANT <> null';
  adoLote_Disp.filtered := true;

  while not adoLote_Disp.Eof do
  begin
    adoLote_Disp.Edit;
    adoLote_Disp.FieldByName('SDOKG_ENT').AsFloat :=
      adoLote_Disp.FieldByName('KG_ENT').AsFloat - adoLote_Disp.FieldByName
      ('ACUM_ANT').AsFloat;
    adoLote_Disp.Post;
    adoLote_Disp.Next;
  end;
  adoLote_Disp.Filter := '';
  adoLote_Disp.filtered := false;
  adoLote_Disp.First;

  adoNfe_lote := DevolveQuery
    ('SELECT id, itensnf_id, lote_id, dta_ent, dta_emi, kg, prod, lote, setor, '
    + 'safra, nfiscal, serie, forn_cli, e_orig, codigof, kg as kg_ant    FROM NFE_LOTE Where id = null',
    dmadofinan.PATH_TRABALHO, '', adoNfe_lote);

  // pega os contratos de vendas de cacauque ainda não foram linkados a NFes de saida
  // e/ou os saldos de contratos  ainda não linkados

  str := 'SELECT  vendas.vendas_id, vendas.data, vendas.safra, vendas.prod, vendas.cont, vendas.quant, '
    +'(valor + ISNULL(compl.VALOR_COMPLEM,0)) valor  ,'
     +'  CAST(ROUND((valor + ISNULL(compl.VALOR_COMPLEM,0))/ quant,2) as float) preco, '
      +'vendas.doc, vendas.firma, vendas.prod_tp, vendas.certif, vendas.quant as sdoquant,'
    + ' (SELECT DISTINCT firmas.DESCRI  from firma as firmas where (vendas.FIRMA = FIRMAs.CONTABIL) and (FIRMAs.CONTABIL<>'''') ) AS DESCFIRMA, '
    + ' (SELECT SUM(quant_v) from nfe_venda where (vendas.vendas_id = id_venda) and (serie<>9999999) ) AS ACUM_ANT '
    + '  FROM vendas '
    + ' LEFT JOIN  VENDAS_COMPLEM compl ON compl.SAFRA = vendas.safra and compl.PROD = vendas.PROD and compl.CONT = vendas.CONT '
    +'WHERE ' +
    ' EXISTS (SELECT 1 AS Expr1  FROM  nfe_venda  WHERE (id_venda = vendas.vendas_id) AND (serie <> 9999999)) '
    + '   AND (vendas.prod = ''  1'') and (vendas.prod_tp <> 4) AND (quant <> 0) or  ' +
    '  (vendas.prod = ''  1'') and (vendas.prod_tp <> 4) AND (quant <> 0) and (NOT EXISTS ' +
    ' (SELECT 1 AS Expr1 FROM nfe_venda nfe_lote_1  WHERE        (id_venda = vendas.vendas_id))) ';

  adoVenda_Disp := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    adoVenda_Disp);

  adoVenda_Disp.Filter := 'ACUM_ANT <> null';
  adoVenda_Disp.filtered := true;

  while not adoVenda_Disp.Eof do
  begin
    adoVenda_Disp.Edit;
    adoVenda_Disp.FieldByName('SDOQUANT').AsFloat :=
      adoVenda_Disp.FieldByName('QUANT').AsFloat - adoVenda_Disp.FieldByName
      ('ACUM_ANT').AsFloat;
    adoVenda_Disp.Post;
    adoVenda_Disp.Next;
  end;
  adoVenda_Disp.Filter := '';
  adoVenda_Disp.filtered := false;
  adoVenda_Disp.First;

  adoNfe_Venda := DevolveQuery
    ('SELECT id, id_venda, id_itens, safra, cont, prod, nfiscal, serie, dta_venda, '
    + 'dta_emi, prod_tp, certif, firma, cnpj, quant_v, valor_v, punit_v, valor_fis, '
    + 'quant_fis, punit_fis, e_orig, codigof, quant_v as quantv_ant ' +
    '    FROM NFE_VENDA Where id = null', dmadofinan.PATH_TRABALHO, '',
    adoNfe_Venda);

     //   VENDA PÓ de CACAU
   str := 'SELECT  vendas.vendas_id, vendas.data, vendas.safra, vendas.prod, vendas.cont, vendas.quant, '
    +'(valor + ISNULL(compl.VALOR_COMPLEM,0)) valor  ,'
     +'  CAST(ROUND((valor + ISNULL(compl.VALOR_COMPLEM,0))/ quant,2) as float) preco, '
      +'vendas.doc, vendas.firma, vendas.prod_tp, vendas.certif, vendas.quant as sdoquant,'
    + ' (SELECT DISTINCT firmas.DESCRI  from firma as firmas where (vendas.FIRMA = FIRMAs.CONTABIL) and (FIRMAs.CONTABIL<>'''') ) AS DESCFIRMA, '
    + ' (SELECT SUM(quant_v) from nfe_venda where (vendas.vendas_id = id_venda) and (serie<>9999999) ) AS ACUM_ANT '
    + '  FROM vendas '
    + ' LEFT JOIN  VENDAS_COMPLEM compl ON compl.SAFRA = vendas.safra and compl.PROD = vendas.PROD and compl.CONT = vendas.CONT '
    +'WHERE ' + '(vendas.safra > ''2012'') and ('+

    ' EXISTS (SELECT 1 AS Expr1  FROM  nfe_venda  WHERE (id_venda = vendas.vendas_id) AND (serie <> 9999999)) '
    + '   AND (vendas.prod = ''  1'') and (vendas.prod_tp = 4) AND (quant <> 0) or  ' +
    '  (vendas.prod = ''  1'') and (vendas.prod_tp = 4) AND (quant <> 0) and (NOT EXISTS ' +
    ' (SELECT 1 AS Expr1 FROM nfe_venda nfe_lote_1  WHERE        (id_venda = vendas.vendas_id))) ) ';

  adoVendaPo_Disp := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    adoVendaPo_Disp);

  adoVendaPo_Disp.Filter := 'ACUM_ANT <> null';
  adoVendaPo_Disp.filtered := true;

  while not adoVendaPo_Disp.Eof do
  begin
    adoVendaPo_Disp.Edit;
    adoVendaPo_Disp.FieldByName('SDOQUANT').AsFloat :=
      adoVendaPo_Disp.FieldByName('QUANT').AsFloat - adoVendaPo_Disp.FieldByName
      ('ACUM_ANT').AsFloat;
    adoVendaPo_Disp.Post;
    adoVendaPo_Disp.Next;
  end;
  adoVendaPo_Disp.Filter := '';
  adoVendaPo_Disp.filtered := false;
  adoVendaPo_Disp.First;









end;







{ procedure TNFiscais_Novo.FiltroMestre(tdata1, tdata2: TDateTime);

  var
  tmestre: Integer;

  i, j: Integer;
  tret, tret1: boolean;
  BMark: TBytes;
  detal1, datastring, str, sqlstring: string;
  _beforedelete, _afterdelete: TDataSetNotifyEvent;
  begin
  with oMestre do
  begin
  oTable.DisableControls;
  for i := 0 to Campos.Count - 1 do
  if Campos.Soma[i] then
  Campos.total[i] := 0;
  end;

  // rotinas para testar filtros detalhes que "mandam " no mestre
  detal1 := oPesquisa.Criterio['Itens1'].dump;
  tret := false;

  sqlstring := '';
  sqlstring := ' (DATA_EMI >= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata1) +
  ''') ) AND (DATA_EMI <= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata2)
  + ''') ) ';

  datastring := oPesquisa.Criterio['Mestre'].dump;
  if (datastring <> '') then
  sqlstring := sqlstring + ' AND ' + datastring;

  str := 'SElect * from NFISCAL where ' + sqlstring + ' order by data';

  oMestre.oTable := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
  oMestre.oTable);

  with (oMestre.oTable as TadoDataSet) do
  begin

  while not Eof do
  begin
  FuncaoSoma(oMestre.Campos, oMestre.oTable, false);
  Next;
  end;

  EnableControls;
  end;
  oMestre.ColocaTotal;

  end;
}

procedure TNFiscais_Novo.FiltrosDetalhes(DataSet: TDataSet);
var
  treg: Longint;
  i: Integer;
  tret, tret1, tret2: boolean;
  str, detal1, mov_id, sqlstring: string;

begin

  with oItens do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  // rotinas para testar filtros detalhes que "mandam " no mestre
  // detal1 := oPesquisa.Criterio['Itens1'].dump;

  oItens.oTable.DisableControls;
  oItens.oTable.filtered := false;
  if (oItens.oTable.RecordCount > 0) then
  begin
    if (DataSet.RecordCount > 0) then
      oItens.oTable.Filter := 'ID_NF = ' + DataSet.FieldByName
        ('NFISCAL').AsString
    else
      oItens.oTable.Filter := 'ID_NF = 0 ';
    oItens.oTable.filtered := true;
    with (oItens.oTable as TAdoDataset) do
    begin

      while not Eof do
      begin

        FuncaoSoma(oItens.Campos, oItens.oTable, false);
        Next;
      end;

    end
  end;

  with oItens do
  begin

    oTable.First;
    oTable.EnableControls;
  end;

  // coloque os totais
  if not(oItens.oTable.ControlsDisabled) then
    oItens.ColocaTotal;

end;


procedure TNFiscais_Novo.FiltrosNFeDisp(DataSet: TDataSet);
var
  tsetor: string;
  tdata: TDateTime;
  quant: double;
  i: Integer;
  totkg: double;
  result: string;
begin

  tsetor := oMestre.oTable.FieldByName('CODFAZ').AsString;
  quant := DataSet.FieldByName('cQuant').AsFloat;
  tdata := oMestre.oTable.FieldByName('dtaEMi').asDateTime;

  with oLoteDisp do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  oLoteDisp.oTable.DisableControls;

  if (tsetor = ' 2') then
    oLoteDisp.oTable.Filter := '( (SETOR = ' + QuotedStr(tsetor) + ') AND ' +
      ' (SDOKG_ENT <> 0) ) OR ' + '((SETOR = ' + QuotedStr(' 1') + ') AND ' +
      ' (SDOKG_ENT <> 0) )'
  else
    oLoteDisp.oTable.Filter := '(SETOR = ' + QuotedStr(tsetor) + ') AND ' +
      ' (SDOKG_ENT <> 0) ';
  oLoteDisp.oTable.Sort := 'DTA_ENT';
  oLoteDisp.oTable.filtered := true;

  with (oLoteDisp.oTable as TAdoDataset) do
  begin

    while not Eof do
    begin
      FuncaoSoma(oLoteDisp.Campos, oLoteDisp.oTable, false);
      Next;
    end;

  end;

  with oLoteDisp do
  begin

    oTable.First;
    oTable.EnableControls;
  end;

  // coloque os totais
  if not(oLoteDisp.oTable.ControlsDisabled) then
    oLoteDisp.ColocaTotal;

  with oNfeLote do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  oNfeLote.oTable.DisableControls;

  if oMestre.oTable.RecordCount > 0 then
    oNfeLote.oTable.Filter := '(ITENSNF_ID = ' + oMestre.oTable.FieldByName
      ('NFISCAL').AsString + ')'
  else
    oNfeLote.oTable.Filter := '(ITENSNF_ID = 0)';
  oNfeLote.oTable.filtered := true;

  with (oNfeLote.oTable as TAdoDataset) do
  begin

    while not Eof do
    begin
      FuncaoSoma(oNfeLote.Campos, oNfeLote.oTable, false);
      Next;
    end;

  end;

  if (oNfeLote.oTable.RecordCount > 0) then
  begin

    totkg := oNfeLote.Campos.total[oNfeLote.Campos.Count - 1];
    quant := oMestre.oTable.FieldByName('QUANT_NF').AsFloat;
    if (totkg = 0) then
      result := 'Nenhuma'
    else if (totkg <> quant) then
      result := 'Incompleto'
    else if (totkg = quant) then
      result := 'Completo';
    { if (UPPERCASE(copy(oMestre.oTable.FieldByName('Evento').AsString,1,4)) = 'CANC')  then
      begin
      if totkg <> 0 then
      begin
      result := 'Delete Links';
      end;
      end; }
    if oMestre.oTable.RecordCount > 0 then
    begin
      if (trim(oMestre.oTable.FieldByName('Critica').AsString) <> trim(result))
      then
      begin
        oMestre.oTable.Edit;
        oMestre.oTable.FieldByName('Critica').AsString := result;
        try
          oMestre.oTable.Post;
        except
        end;
      end;

    end;
  end;

  with oNfeLote do
  begin

    oTable.First;
    oTable.EnableControls;
  end;

  // coloque os totais
  if not(oNfeLote.oTable.ControlsDisabled) then
    oNfeLote.ColocaTotal;

end;

procedure TNFiscais_Novo.FiltrosVendaDisp(DataSet: TDataSet);
var
  tfirma: string;
  tdata: TDateTime;
  quant: double;
  i: Integer;
begin
  if oMestre.oTable.RecordCount > 0 then
  begin

    tfirma := oMestre.oTable.FieldByName('FIRMA').AsString;
    quant := DataSet.FieldByName('cQuant').AsFloat;
    tdata := oMestre.oTable.FieldByName('dtaEMi').asDateTime;

  end
  else
  begin
    tfirma := '';
    quant := 0;
    tdata := datavazia();
  end;

  with oVendaDisp do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  oVendaDisp.oTable.DisableControls;
  if (tfirma <> '') then
    oVendaDisp.oTable.Filter := '(FIRMA = ' + QuotedStr(tfirma) + ') AND ' +
      ' (SDOQUANT <> 0) '
  else
    oVendaDisp.oTable.Filter := '(SDOQUANT <> 0) ';

  oVendaDisp.oTable.Sort := 'DATA';
  oVendaDisp.oTable.filtered := true;

  with (oVendaDisp.oTable as TAdoDataset) do
  begin

    while not Eof do
    begin
      FuncaoSoma(oVendaDisp.Campos, oVendaDisp.oTable, false);
      Next;
    end;

  end;

  with oVendaDisp do
  begin

    oTable.First;
    oTable.EnableControls;
  end;

  // coloque os totais
  if not(oVendaDisp.oTable.ControlsDisabled) then
    oVendaDisp.ColocaTotal;

  with oNfeVenda do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  oNfeVenda.oTable.DisableControls;

  if oMestre.oTable.RecordCount > 0 then
    oNfeVenda.oTable.Filter := '(ID_ITENS = ' + oMestre.oTable.FieldByName
      ('NFISCAL').AsString + ')'
  else
    oNfeVenda.oTable.Filter := '(ID_ITENS = 0)';

  oNfeVenda.oTable.filtered := true;

  with (oNfeVenda.oTable as TAdoDataset) do
  begin

    while not Eof do
    begin
      FuncaoSoma(oNfeVenda.Campos, oNfeVenda.oTable, false);
      Next;
    end;

  end;

  with oNfeVenda do
  begin

    oTable.First;
    oTable.EnableControls;
  end;

  // coloque os totais
  if not(oNfeVenda.oTable.ControlsDisabled) then
    oNfeVenda.ColocaTotal;

end;


procedure TNFiscais_Novo.FiltrosVendaPoDisp(DataSet: TDataSet);
var
  tfirma: string;
  tdata: TDateTime;
  quant: double;
  i: Integer;
begin
  if oMestre.oTable.RecordCount > 0 then
  begin

    tfirma := oMestre.oTable.FieldByName('FIRMA').AsString;
    quant := DataSet.FieldByName('cQuant').AsFloat;
    tdata := oMestre.oTable.FieldByName('dtaEMi').asDateTime;

  end
  else
  begin
    tfirma := '';
    quant := 0;
    tdata := datavazia();
  end;

  with oVendaPoDisp do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  oVendaPoDisp.oTable.DisableControls;
  if (tfirma <> '') then
    oVendaPoDisp.oTable.Filter := '(FIRMA = ' + QuotedStr(tfirma) + ') AND ' +
      ' (SDOQUANT <> 0) '
  else
    oVendaPoDisp.oTable.Filter := '(SDOQUANT <> 0) ';

  oVendaPoDisp.oTable.Sort := 'DATA';
  oVendaPoDisp.oTable.filtered := true;

  with (oVendaPoDisp.oTable as TAdoDataset) do
  begin

    while not Eof do
    begin
      FuncaoSoma(oVendaPoDisp.Campos, oVendaDisp.oTable, false);
      Next;
    end;

  end;

  with oVendaPoDisp do
  begin

    oTable.First;
    oTable.EnableControls;
  end;

  // coloque os totais
  if not(oVendaPoDisp.oTable.ControlsDisabled) then
    oVendaPoDisp.ColocaTotal;

  with oNfeVenda do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  oNfeVenda.oTable.DisableControls;

  if oMestre.oTable.RecordCount > 0 then
    oNfeVenda.oTable.Filter := '(ID_ITENS = ' + oMestre.oTable.FieldByName
      ('NFISCAL').AsString + ')'
  else
    oNfeVenda.oTable.Filter := '(ID_ITENS = 0)';

  oNfeVenda.oTable.filtered := true;

  with (oNfeVenda.oTable as TAdoDataset) do
  begin

    while not Eof do
    begin
      FuncaoSoma(oNfeVenda.Campos, oNfeVenda.oTable, false);
      Next;
    end;

  end;

  with oNfeVenda do
  begin

    oTable.First;
    oTable.EnableControls;
  end;

  // coloque os totais
  if not(oNfeVenda.oTable.ControlsDisabled) then
    oNfeVenda.ColocaTotal;

end;






function TNFiscais_Novo.GetPeriodo: String;
begin
  if (FFormPesq <> nil) and (FdtData1 <> nil) and (FdtData2 <> nil) then
  begin
    result := datetostr(FdtData1.Date) + ' a ' + datetostr(FdtData2.Date)
  end
  else
    result := '';

end;

function TNFiscais_Novo.GetPesquiseChecked: boolean;
begin
  if (FFormPesq <> nil) and (FcbPesquiseAvancado <> nil) then
  begin
    result := FcbPesquiseAvancado.Checked;
  end
  else
    result := false;

end;

procedure TNFiscais_Novo.MonteGrids;
var
  campo: TField;
begin
  with oMestre do
  begin
    Campos.clear;

    Campos.Add('DTAEMI');
    Campos.Cabecalho[Campos.Count - 1] := 'Emissão';

    Campos.Add('Evento');
    Campos.Cabecalho[Campos.Count - 1] := 'Canc';
    Campos.Tamanho[Campos.Count - 1] := 4;

    Campos.Add('TPNF');
    Campos.Cabecalho[Campos.Count - 1] := 'E/S';

    Campos.Add('CFOP');
    Campos.Cabecalho[Campos.Count - 1] := 'CFOP';
    Campos.Tamanho[Campos.Count - 1] := 5;

    Campos.Add('NatOp');
    Campos.Cabecalho[Campos.Count - 1] := 'NatOp';
    Campos.Tamanho[Campos.Count - 1] := 15;

    Campos.Add('CRITICA');
    Campos.Cabecalho[Campos.Count - 1] := 'Critica';
    Campos.Tamanho[Campos.Count - 1] := 15;

    Campos.Add('NFISCAL');
    Campos.Cabecalho[Campos.Count - 1] := 'NFiscal';
    Campos.Tamanho[Campos.Count - 1] := 8;

    Campos.Add('DEST_NOME');
    Campos.Cabecalho[Campos.Count - 1] := 'Destinatario';
    Campos.Tamanho[Campos.Count - 1] := 30;

    Campos.Add('FIRMA');
    Campos.Cabecalho[Campos.Count - 1] := 'Contabil';
    Campos.Tamanho[Campos.Count - 1] := 10;

    Campos.Add('Quant_NF');
    Campos.Cabecalho[Campos.Count - 1] := 'Quant. Fiscal';
    Campos.Soma[Campos.Count - 1] := true;

    Campos.Add('vlrNF');
    Campos.Cabecalho[Campos.Count - 1] := 'Vlr Fiscal';
    Campos.Soma[Campos.Count - 1] := true;

    Campos.Add('CODFAZ');
    Campos.Cabecalho[Campos.Count - 1] := 'Faz.';
    Campos.Tamanho[Campos.Count - 1] := 5;

    Campos.Add('DEST_CNPJ');
    Campos.Cabecalho[Campos.Count - 1] := 'CNPJ/CPF';

    Campos.Add('xlgr');
    Campos.Cabecalho[Campos.Count - 1] := 'Nome Fazenda';
    Campos.Tamanho[Campos.Count - 1] := 12;

    Campos.Add('FINNF');
    Campos.Cabecalho[Campos.Count - 1] := 'Finalidade';

    Campos.Add('IDDEST');
    Campos.Cabecalho[Campos.Count - 1] := 'Destino Operação';

    // faltou outras informações
  end;
  with oItens do
  begin
    Campos.clear;
    Campos.Add('CFOP');
    Campos.Cabecalho[Campos.Count - 1] := 'CFOP';
    Campos.Tamanho[Campos.Count - 1] := 5;
    Campos.Add('cProd');
    Campos.Cabecalho[Campos.Count - 1] := 'cProd';
    Campos.Tamanho[Campos.Count - 1] := 4;
    Campos.Add('xProd');
    Campos.Cabecalho[Campos.Count - 1] := 'Descricao Produto';
    Campos.Tamanho[Campos.Count - 1] := 15;
    Campos.Add('cUnid');
    Campos.Cabecalho[Campos.Count - 1] := 'Unid Com';
    Campos.Tamanho[Campos.Count - 1] := 4;
    Campos.Add('cQuant');
    Campos.Cabecalho[Campos.Count - 1] := 'Quant. Com';
    Campos.Add('cPUnit');
    Campos.Cabecalho[Campos.Count - 1] := 'Preço Unit';

    Campos.Add('cVlr');
    Campos.Cabecalho[Campos.Count - 1] := 'Valor';

    Campos.Add('InfAdProd');
    Campos.Cabecalho[Campos.Count - 1] := 'Informe Adcionais';

  end;

  with oLoteDisp do
  begin
    Campos.clear;
    Campos.Add('SETOR');
    Campos.Cabecalho[Campos.Count - 1] := 'SETOR';
    Campos.Tamanho[Campos.Count - 1] := 5;
    Campos.Add('LOTE');
    Campos.Cabecalho[Campos.Count - 1] := 'Lote';
    Campos.Tamanho[Campos.Count - 1] := 4;
    Campos.Add('DTA_ENT');
    Campos.Cabecalho[Campos.Count - 1] := 'Dta Depos';

    Campos.AddValores('SDOKG_ENT', 'Quant Disponivel', 0, true, 0);

  end;

  with oNfeLote do
  begin
    Campos.clear;
    Campos.Add('SETOR');
    Campos.Cabecalho[Campos.Count - 1] := 'Setor';
    Campos.Tamanho[Campos.Count - 1] := 5;
    Campos.Add('LOTE');
    Campos.Cabecalho[Campos.Count - 1] := 'Lote';
    Campos.Tamanho[Campos.Count - 1] := 4;
    Campos.Add('DTA_ENT');
    Campos.Cabecalho[Campos.Count - 1] := 'Dta Depos';
    Campos.Add('DTA_EMI');
    Campos.Cabecalho[Campos.Count - 1] := 'Emissão';
    Campos.AddValores('KG', 'Quant Link', 0, true, 0);
  end;

  with oVendaDisp do
  begin
    Campos.clear;
    Campos.Add('FIRMA');
    Campos.Cabecalho[Campos.Count - 1] := 'FIRMA';
    Campos.Tamanho[Campos.Count - 1] := 8;

    Campos.Add('DESCFIRMA');
    Campos.Cabecalho[Campos.Count - 1] := 'NOME';
    Campos.Tamanho[Campos.Count - 1] := 20;

    // oTable.FindField('TIPOPROD').onSetText := TGetSet.TpProdSetText;
    oTable.FindField('PROD_TP').onGetText := TGetSet.TpProdGetText;

    Campos.Add('PROD_TP');
    Campos.Cabecalho[Campos.Count - 1] := 'Tipo Prod';
    Campos.Tamanho[Campos.Count - 1] := 12;

    Campos.Add('CERTIF');
    Campos.Cabecalho[Campos.Count - 1] := 'Certif';
    Campos.Tamanho[Campos.Count - 1] := 6;

    Campos.Add('PROD');
    Campos.Cabecalho[Campos.Count - 1] := 'Prod';
    Campos.Tamanho[Campos.Count - 1] := 4;

    Campos.Add('SAFRA');
    Campos.Cabecalho[Campos.Count - 1] := 'Safra';
    Campos.Tamanho[Campos.Count - 1] := 4;

    Campos.Add('CONT');
    Campos.Cabecalho[Campos.Count - 1] := 'Contrato';
    Campos.Tamanho[Campos.Count - 1] := 4;

    Campos.Add('DATA');
    Campos.Cabecalho[Campos.Count - 1] := 'Dta';

    Campos.AddValores('SDOQUANT', 'Quant Disponivel', 0, true, 0);

  end;
  with oVendaPoDisp do
  begin
    Campos.clear;
    Campos.Add('FIRMA');
    Campos.Cabecalho[Campos.Count - 1] := 'FIRMA';
    Campos.Tamanho[Campos.Count - 1] := 8;

    Campos.Add('DESCFIRMA');
    Campos.Cabecalho[Campos.Count - 1] := 'NOME';
    Campos.Tamanho[Campos.Count - 1] := 20;

    // oTable.FindField('TIPOPROD').onSetText := TGetSet.TpProdSetText;
    oTable.FindField('PROD_TP').onGetText := TGetSet.TpProdGetText;

    Campos.Add('PROD_TP');
    Campos.Cabecalho[Campos.Count - 1] := 'Tipo Prod';
    Campos.Tamanho[Campos.Count - 1] := 12;

    Campos.Add('CERTIF');
    Campos.Cabecalho[Campos.Count - 1] := 'Certif';
    Campos.Tamanho[Campos.Count - 1] := 6;

    Campos.Add('PROD');
    Campos.Cabecalho[Campos.Count - 1] := 'Prod';
    Campos.Tamanho[Campos.Count - 1] := 4;

    Campos.Add('SAFRA');
    Campos.Cabecalho[Campos.Count - 1] := 'Safra';
    Campos.Tamanho[Campos.Count - 1] := 4;

    Campos.Add('CONT');
    Campos.Cabecalho[Campos.Count - 1] := 'Contrato';
    Campos.Tamanho[Campos.Count - 1] := 4;

    Campos.Add('DATA');
    Campos.Cabecalho[Campos.Count - 1] := 'Dta';

    Campos.AddValores('SDOQUANT', 'Quant Disponivel', 0, true, 0);

  end;


  with oNfeVenda do
  begin
    Campos.clear;
    Campos.Add('FIRMA');
    Campos.Cabecalho[Campos.Count - 1] := 'FIRMA';
    Campos.Tamanho[Campos.Count - 1] := 8;
    Campos.Add('SAFRA');
    Campos.Cabecalho[Campos.Count - 1] := 'Safra';
    Campos.Tamanho[Campos.Count - 1] := 4;

    Campos.Add('CONT');
    Campos.Cabecalho[Campos.Count - 1] := 'Contrato';
    Campos.Tamanho[Campos.Count - 1] := 4;

    Campos.Add('DTA_VENDA');
    Campos.Cabecalho[Campos.Count - 1] := 'Dta Venda';

    Campos.Cabecalho[Campos.Count - 1] := 'Quant.';
    Campos.AddValores('QUANT_V', 'Quant Link', 0, true, 0);
  end;

end;

procedure TNFiscais_Novo.NFeLoteAfterDelete(DataSet: TDataSet);
var
  oBook: TBytes;
  i: Integer;
begin
  oBook := DataSet.GetBookmark;
  with oNfeLote do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  DataSet.DisableControls;
  if DataSet.RecordCount > 0 then
  begin
    DataSet.First;
    while not DataSet.Eof do
    begin
      FuncaoSoma(oNfeLote.Campos, DataSet, false);
      DataSet.Next;
    end;
    DataSet.GotoBookmark(oBook);
  end;
  DataSet.EnableControls;
  oNfeLote.ColocaTotal;

  // altera totais do lote também
  oBook := oLoteDisp.oTable.GetBookmark;
  with oLoteDisp do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  oLoteDisp.oTable.DisableControls;
  if oLoteDisp.oTable.RecordCount > 0 then
  begin
    oLoteDisp.oTable.First;
    while not oLoteDisp.oTable.Eof do
    begin
      FuncaoSoma(oLoteDisp.Campos, oLoteDisp.oTable, false);
      oLoteDisp.oTable.Next;
    end;
    oLoteDisp.oTable.GotoBookmark(oBook);
  end;
  oLoteDisp.oTable.EnableControls;
  oLoteDisp.ColocaTotal;

end;

procedure TNFiscais_Novo.NFeLoteAfterPost(DataSet: TDataSet);
var
  oBook: TBytes;
  i: Integer;
begin
  oBook := DataSet.GetBookmark;
  with oNfeLote do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  DataSet.DisableControls;
  if DataSet.RecordCount > 0 then
  begin
    DataSet.First;
    while not DataSet.Eof do
    begin
      FuncaoSoma(oNfeLote.Campos, DataSet, false);
      DataSet.Next;
    end;
    DataSet.GotoBookmark(oBook);
  end;
  DataSet.EnableControls;
  oNfeLote.ColocaTotal;

  // altera totais do lote também
  oBook := oLoteDisp.oTable.GetBookmark;
  with oLoteDisp do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  oLoteDisp.oTable.DisableControls;
  if oLoteDisp.oTable.RecordCount > 0 then
  begin
    oLoteDisp.oTable.First;
    while not oLoteDisp.oTable.Eof do
    begin
      FuncaoSoma(oLoteDisp.Campos, oLoteDisp.oTable, false);
      oLoteDisp.oTable.Next;
    end;
    oLoteDisp.oTable.GotoBookmark(oBook);
  end;
  oLoteDisp.oTable.EnableControls;
  oLoteDisp.ColocaTotal;
end;

procedure TNFiscais_Novo.NFeLoteBeforeDelete(DataSet: TDataSet);
var
  id_item_nf: Integer;
  adodataset: TAdoDataset;
  bMark: TBytes;
  BeforePost, AfterPost: TDataSetNotifyEvent;
  tfilter: string;
  filtered: boolean;
  totquant: double;
  sdo_item: double;
begin
  //
  adodataset := oLoteDisp.oTable;
  adodataset.DisableControls;
  BeforePost := adodataset.BeforePost;
  AfterPost := adodataset.AfterPost;
  adodataset.BeforePost := nil;
  adodataset.AfterPost := nil;

  bMark := adodataset.GetBookmark;
  tfilter := adodataset.Filter;
  filtered := adodataset.filtered;
  adodataset.filtered := false;

  totquant := DataSet.FieldByName('KG').AsFloat;
  id_item_nf := DataSet.FieldByName('LOTE_ID').asInteger;

  adodataset.Filter := 'ID = ' + inttostr(id_item_nf);
  adodataset.filtered := true;
  if (adodataset.RecordCount > 0) then
  begin
    sdo_item := adodataset.FieldByName('SDOKG_ENT').AsFloat;
    sdo_item := sdo_item + totquant;
    adodataset.Edit;
    adodataset.FieldByName('SDOKG_ENT').AsFloat := sdo_item;
    adodataset.Post;
  end;
  adodataset.Filter := tfilter;
  adodataset.filtered := filtered;
  adodataset.GotoBookmark(bMark);
  adodataset.EnableControls;
  adodataset.BeforePost := BeforePost;
  adodataset.AfterPost := AfterPost;
  DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'NFE_LOTE');

  // valor que irá entrar no sdo das nfs
  // se for positivo soma ao saldo
  // se for negativo abate do saldo //
end;

procedure TNFiscais_Novo.NFeLoteBeforePost(DataSet: TDataSet);
var
  id_item_nf: Integer;
  adodataset: TAdoDataset;
  bMark: TBytes;
  BeforePost, AfterPost: TDataSetNotifyEvent;
  tfilter: string;
  filtered: boolean;
  totquant: double;
  sdo_item: double;
  oExclua: TStrings;
begin
  //
  if (DataSet.State in [dsEdit]) then
  begin
    // valor que irá entrar no sdo das nfs
    // se for positivo soma ao saldo
    // se for negativo abate do saldo //
    totquant := DataSet.FieldByName('KG_ANT').AsFloat -
      DataSet.FieldByName('KG').AsFloat;
    id_item_nf := DataSet.FieldByName('ID').asInteger;

    adodataset := oLoteDisp.oTable;

    adodataset.DisableControls;
    BeforePost := adodataset.BeforePost;
    AfterPost := adodataset.AfterPost;
    adodataset.BeforePost := nil;
    adodataset.AfterPost := nil;

    bMark := adodataset.GetBookmark;
    tfilter := adodataset.Filter;
    filtered := adodataset.filtered;
    adodataset.filtered := false;
    adodataset.Filter := 'ID = ' + inttostr(id_item_nf);
    adodataset.filtered := true;
    if (adodataset.RecordCount > 0) then
    begin
      sdo_item := adodataset.FieldByName('SDOKG_ENT').AsFloat;
      sdo_item := sdo_item + totquant;
      if (sdo_item < 0) then
      begin
        ShowMessage('Saldo Resultante Negativo!!!');
        adodataset.Filter := tfilter;
        adodataset.filtered := filtered;
        adodataset.GotoBookmark(bMark);
        adodataset.EnableControls;
        adodataset.BeforePost := BeforePost;
        adodataset.AfterPost := AfterPost;
        DataSet.Cancel;
        Abort;
      end;
      adodataset.Edit;
      // adodataset.FieldbyName('SDOKG_ENT').asFloat := 0;
      adodataset.FieldByName('SDOKG_ENT').AsFloat := sdo_item;
      adodataset.Post;
    end;
    adodataset.Filter := tfilter;
    adodataset.filtered := filtered;
    adodataset.GotoBookmark(bMark);
    adodataset.EnableControls;
    adodataset.BeforePost := BeforePost;
    adodataset.AfterPost := AfterPost;
    DataSet.FieldByName('KG_ANT').AsFloat := DataSet.FieldByName('KG').AsFloat;
    oExclua := TStringList.Create;
    oExclua.Add('KG_ANT');
    GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'NFE_LOTE', oExclua);
    oExclua.Destroy;
  end;

end;

procedure TNFiscais_Novo.NFeVendaAfterDelete(DataSet: TDataSet);
var
  oBook: TBytes;
  i: Integer;
begin
  oBook := DataSet.GetBookmark;
  with oNfeVenda do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  DataSet.DisableControls;
  if DataSet.RecordCount > 0 then
  begin
    DataSet.First;
    while not DataSet.Eof do
    begin
      FuncaoSoma(oNfeVenda.Campos, DataSet, false);
      DataSet.Next;
    end;
    DataSet.GotoBookmark(oBook);
  end;
  DataSet.EnableControls;
  oNfeVenda.ColocaTotal;

  // altera totais do lote também
  oBook := oVendaDisp.oTable.GetBookmark;
  with oVendaDisp do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  oVendaDisp.oTable.DisableControls;
  if oVendaDisp.oTable.RecordCount > 0 then
  begin
    oVendaDisp.oTable.First;
    while not oVendaDisp.oTable.Eof do
    begin
      FuncaoSoma(oVendaDisp.Campos, oVendaDisp.oTable, false);
      oVendaDisp.oTable.Next;
    end;
    oVendaDisp.oTable.GotoBookmark(oBook);
  end;
  oVendaDisp.oTable.EnableControls;
  oVendaDisp.ColocaTotal;

end;

procedure TNFiscais_Novo.NFeVendaAfterPost(DataSet: TDataSet);
var
  oBook: TBytes;
  i: Integer;
begin
  oBook := DataSet.GetBookmark;
  with oNfeVenda do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  DataSet.DisableControls;
  if DataSet.RecordCount > 0 then
  begin
    DataSet.First;
    while not DataSet.Eof do
    begin
      FuncaoSoma(oNfeVenda.Campos, DataSet, false);
      DataSet.Next;
    end;
    DataSet.GotoBookmark(oBook);
  end;
  DataSet.EnableControls;
  oNfeVenda.ColocaTotal;

  // altera totais do lote também
  oBook := oLoteDisp.oTable.GetBookmark;
  with oVendaDisp do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  oVendaDisp.oTable.DisableControls;
  if oVendaDisp.oTable.RecordCount > 0 then
  begin
    oVendaDisp.oTable.First;
    while not oVendaDisp.oTable.Eof do
    begin
      FuncaoSoma(oVendaDisp.Campos, oVendaDisp.oTable, false);
      oVendaDisp.oTable.Next;
    end;
    oVendaDisp.oTable.GotoBookmark(oBook);
  end;
  oVendaDisp.oTable.EnableControls;
  oVendaDisp.ColocaTotal;

  //
end;

procedure TNFiscais_Novo.NFeVendaBeforeDelete(DataSet: TDataSet);
var
  id_item_nf: Integer;
  adodataset: TAdoDataset;
  bMark: TBytes;
  BeforePost, AfterPost: TDataSetNotifyEvent;
  tfilter: string;
  filtered: boolean;
  totquant: double;
  sdo_item: double;
begin
  //
  adodataset := oVendaDisp.oTable;
  adodataset.DisableControls;
  BeforePost := adodataset.BeforePost;
  AfterPost := adodataset.AfterPost;
  adodataset.BeforePost := nil;
  adodataset.AfterPost := nil;

  bMark := adodataset.GetBookmark;
  tfilter := adodataset.Filter;
  filtered := adodataset.filtered;
  adodataset.filtered := false;

  totquant := DataSet.FieldByName('QUANT_V').AsFloat;
  id_item_nf := DataSet.FieldByName('ID_VENDA').asInteger;

  adodataset.Filter := 'VENDAS_ID = ' + inttostr(id_item_nf);
  adodataset.filtered := true;
  if (adodataset.RecordCount > 0) then
  begin
    sdo_item := adodataset.FieldByName('SDOQUANT').AsFloat;
    sdo_item := sdo_item + totquant;
    adodataset.Edit;
    adodataset.FieldByName('SDOQUANT').AsFloat := sdo_item;
    adodataset.Post;
  end;
  adodataset.Filter := tfilter;
  adodataset.filtered := filtered;
  adodataset.GotoBookmark(bMark);
  adodataset.EnableControls;
  adodataset.BeforePost := BeforePost;
  adodataset.AfterPost := AfterPost;
  DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'NFE_VENDA');

end;

procedure TNFiscais_Novo.NFeVendaBeforePost(DataSet: TDataSet);
var
  id_item_nf: Integer;
  adodataset: TAdoDataset;
  bMark: TBytes;
  BeforePost, AfterPost: TDataSetNotifyEvent;
  tfilter: string;
  filtered: boolean;
  totquant: double;
  sdo_item: double;
  oExclua: TStrings;
begin
  //
  if (DataSet.State in [dsEdit]) then
  begin
    // valor que irá entrar no sdo das nfs
    // se for positivo soma ao saldo
    // se for negativo abate do saldo //
    totquant := DataSet.FieldByName('QUANTV_ANT').AsFloat -
      DataSet.FieldByName('QUANT_V').AsFloat;
    id_item_nf := DataSet.FieldByName('ID_VENDA').asInteger;

    adodataset := oVendaDisp.oTable;

    adodataset.DisableControls;
    BeforePost := adodataset.BeforePost;
    AfterPost := adodataset.AfterPost;
    adodataset.BeforePost := nil;
    adodataset.AfterPost := nil;

    bMark := adodataset.GetBookmark;
    tfilter := adodataset.Filter;
    filtered := adodataset.filtered;
    adodataset.filtered := false;
    adodataset.Filter := 'ID = ' + inttostr(id_item_nf);
    adodataset.filtered := true;
    if (adodataset.RecordCount > 0) then
    begin
      sdo_item := adodataset.FieldByName('SDOQUANT').AsFloat;
      sdo_item := sdo_item + totquant;
      if (sdo_item < 0) then
      begin
        ShowMessage('Saldo Resultante Negativo!!!');
        adodataset.Filter := tfilter;
        adodataset.filtered := filtered;
        try
          adodataset.GotoBookmark(bMark);
        except
        end;
        adodataset.EnableControls;
        adodataset.BeforePost := BeforePost;
        adodataset.AfterPost := AfterPost;
        DataSet.Cancel;
        Abort;
      end;
      adodataset.Edit;
      // adodataset.FieldbyName('SDOKG_ENT').asFloat := 0;
      adodataset.FieldByName('SDOQUANT').AsFloat := sdo_item;
      adodataset.Post;
    end;
    adodataset.Filter := tfilter;
    adodataset.filtered := filtered;
    try
      adodataset.GotoBookmark(bMark);
    except
    end;
    adodataset.EnableControls;
    adodataset.BeforePost := BeforePost;
    adodataset.AfterPost := AfterPost;
    DataSet.FieldByName('QUANTV_ANT').AsFloat :=
      DataSet.FieldByName('QUANT_V').AsFloat;
    oExclua := TStringList.Create;
    oExclua.Add('QUANTV_ANT');
    GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'NFE_VENDA', oExclua);
    oExclua.Destroy;
  end;

end;

procedure TNFiscais_Novo.sbLimpaFiltroClick(Sender: TObject);
var
  i, j: Integer;

begin

  if oPesquisa.Pagina['Mestre'] = nil then
    exit;

  with oPesquisa.Pagina['Mestre'] do
  begin
    for i := 0 to NumLinhas do
      for j := 0 to 2 do
        if (OEdite[i, j] <> nil) and (OEdite[i, j] is TWinControl) then
        begin
          TWinControl(OEdite[i, j]).parent := FForm;
          TWinControl(OEdite[i, j]).Visible := false;
        end;
  end;

  with oPesquisa.Pagina['Detalhe1'] do
  begin
    for i := 0 to NumLinhas do
      for j := 0 to 2 do
        if (OEdite[i, j] <> nil) and (OEdite[i, j] is TWinControl) then
        begin
          TWinControl(OEdite[i, j]).parent := FForm;
          TWinControl(OEdite[i, j]).Visible := false;
        end;
  end;

  with oPesquisa.Pagina['Detalhe2'] do
  begin
    for i := 0 to NumLinhas do
      for j := 0 to 2 do
        if (OEdite[i, j] <> nil) and (OEdite[i, j] is TWinControl) then
        begin
          TWinControl(OEdite[i, j]).parent := FForm;
          TWinControl(OEdite[i, j]).Visible := false;
        end;
  end;

  oPesquisa.LimpaPaginas;

end;

procedure TNFiscais_Novo.SelecaoIndex(index: Integer; fazenda, Cfop: String;
  Index_critica: Integer);
var
  oafterscrool: TDataSetNotifyEvent;
  i: Integer;

begin
  //

  oafterscrool := oMestre.oTable.AfterScroll;
  oMestre.oTable.AfterScroll := nil;
  oMestre.oTable.DisableControls;
  oItens.oTable.DisableControls;
  oItens.oTable.AfterScroll := nil;

  with oMestre do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;

  case index of
    0:
      begin
        oMestre.oTable.filtered := false;
        oLoteDisp.DBGrid.Visible := false;
        oNfeLote.DBGrid.Visible := false;
        oVendaDisp.DBGrid.Visible := false;
        oVendaPoDisp.DBGrid.Visible := false;
        oNfeVenda.DBGrid.Visible := false;

      end;
    1:

      begin
        oItens.oTable.AfterScroll := nil;
        if (trim(fazenda) = '') then
          oMestre.oTable.Filter := '(CODFAZ <> '''') ' + ' AND ' +
            '(TPNF = ''E'') and ' + '(PRODFIS = ' + QuotedStr(CACAU_) + ')'
        else
          oMestre.oTable.Filter := '(CODFAZ = ' + QuotedStr(fazenda) + ') ' +
            ' AND ' + '(TPNF = ''E'') and ' + '(PRODFIS = ' +
            QuotedStr(CACAU_) + ')';

        if (trim(Cfop) <> '') then
          oMestre.oTable.Filter := '(CFOP = ' + QuotedStr(Cfop) + ') ' + ' AND '
            + oMestre.oTable.Filter;

        case Index_critica of
          1:
            oMestre.oTable.Filter := '(CRITICA = ' + QuotedStr('Completo') +
              ') ' + ' AND ' + oMestre.oTable.Filter;
          2:
            oMestre.oTable.Filter := '(CRITICA = ' + QuotedStr('Incompleto') +
              ') ' + ' AND ' + oMestre.oTable.Filter;
          3:
            oMestre.oTable.Filter := '(CRITICA = ' + QuotedStr('Nenhuma') + ') '
              + ' AND ' + oMestre.oTable.Filter;
        end;
        oMestre.oTable.filtered := true;
        oItens.oTable.AfterScroll := FiltrosNFeDisp;
        oMestre.oTable.First;
        oLoteDisp.DBGrid.Visible := true;
        oNfeLote.DBGrid.Visible := true;
        oVendaPoDisp.DBGrid.Visible := false;
        oVendaDisp.DBGrid.Visible := false;
        oNfeVenda.DBGrid.Visible := false;

        // oNfeLote.DBGrid.Parent.Visible := false;
        // oVendaDisp.DBGrid.Parent.Visible := false;
      end;
    2:
      begin

        if (trim(fazenda) = '') then
          // '(FIRMA <> '''') ' + ' AND ' +
          oMestre.oTable.Filter := '(PRODFIS = ' + QuotedStr(CACAU_) + ') and '
            + '(TPNF = ''S'')'
        else
          oMestre.oTable.Filter := '(FIRMA = ' + QuotedStr(fazenda) + ') ' +
            ' AND ' + '(PRODFIS = ' + QuotedStr(CACAU_) + ') and ' +
            '(TPNF = ''S'')';

        if (trim(Cfop) <> '') then
          oMestre.oTable.Filter := '(CFOP = ' + QuotedStr(Cfop) + ') ' + ' AND '
            + oMestre.oTable.Filter;

        oMestre.oTable.filtered := true;
        oVendaPoDisp.DBGrid.Visible := false;
        oVendaDisp.DBGrid.DataSource := dsVendaDisp;
         oVendaDisp.ConfigureDBGrid;

       // oMestre.oTable.First;
        oLoteDisp.DBGrid.Visible := false;
        oNfeLote.DBGrid.Visible := false;
        oItens.oTable.AfterScroll := FiltrosVendaDisp;
        oVendaDisp.DBGrid.Visible := true;
        if (oVendaDisp.oTable.RecordCount> 0) then
            oVendaDisp.oTable.First;
        oNfeVenda.DBGrid.Visible := true;

      end;
      3:
      begin   // RESIDUOS DE CACAU PÓ

        if (trim(fazenda) = '') then
          // '(FIRMA <> '''') ' + ' AND ' +
          oMestre.oTable.Filter := '(PRODFIS = ' + QuotedStr(CACAUPO_) + ') and '
            + '(TPNF = ''S'')'
        else
          oMestre.oTable.Filter := '(FIRMA = ' + QuotedStr(fazenda) + ') ' +
            ' AND ' + '(PRODFIS = ' + QuotedStr(CACAUPO_) + ') and ' +
            '(TPNF = ''S'')';

        if (trim(Cfop) <> '') then
          oMestre.oTable.Filter := '(CFOP = ' + QuotedStr(Cfop) + ') ' + ' AND '
            + oMestre.oTable.Filter;

        oMestre.oTable.filtered := true;
       // oMestre.oTable.First;
        oVendaDisp.DBGrid.Visible := false;
        oVendaPoDisp.DBGrid.DataSource := dsVendaPoDisp;
         oVendaPoDisp.ConfigureDBGrid;

        oLoteDisp.DBGrid.Visible := false;
        oNfeLote.DBGrid.Visible := false;
        oItens.oTable.AfterScroll := FiltrosVendaDisp;

        if (oVendaPoDisp.oTable.RecordCount> 0) then
            oVendaPoDisp.oTable.First;
        oVendaPoDisp.DBGrid.Visible := true;
        oNfeVenda.DBGrid.Visible := true;

      end;
  end;
  oMestre.oTable.First;
  while not oMestre.oTable.Eof do
  begin
    if UPPERCASE(copy(oMestre.oTable.FieldByName('Evento').AsString, 1, 4)) = 'CANC'
    then
    begin
      oMestre.oTable.Next;
      continue;
    end;
    FuncaoSoma(oMestre.Campos, oMestre.oTable, false);
    oMestre.oTable.Next;
  end;

  oMestre.oTable.AfterScroll := oafterscrool;
  oMestre.oTable.First;
  oMestre.oTable.EnableControls;
  oItens.oTable.EnableControls;
  oMestre.ColocaTotal;
end;

procedure TNFiscais_Novo.spMontaClick(Sender: TObject);
var
  linhas, numcol, i: Integer;
  // ind, indcontrol, ind2: integer;
  Ano, Mes, Dia: word;
  MaskEdit1, MaskEdit2, MaskEdit3, MaskEdit4, MaskEdit5, MaskEdit6: TMaskEdit;
begin
  // with oEncapsulaProduto do
  // begin

  MaskEdit1 := TMaskEdit.Create(FForm);
  with MaskEdit1 do
  begin
    Left := 98;
    Top := 156;
    Width := 277;
    Height := 21;
    TabStop := false;
    CharCase := ecUpperCase;
    MaxLength := 60;
    TabOrder := 1;
    Text := '';
  end;
  MaskEdit2 := TMaskEdit.Create(FForm);
  with MaskEdit2 do
  begin
    Left := 98;
    Top := 183;
    Width := 277;
    Height := 21;
    TabStop := false;
    CharCase := ecUpperCase;
    TabOrder := 2;
    Text := '';
  end;
  MaskEdit3 := TMaskEdit.Create(FForm);
  with MaskEdit3 do
  begin
    Left := 101;
    Top := 213;
    Width := 277;
    Height := 21;
    TabStop := false;
    CharCase := ecUpperCase;
    TabOrder := 3;
    Text := '';
  end;
  MaskEdit4 := TMaskEdit.Create(FForm);
  with MaskEdit4 do
  begin
    Left := 101;
    Top := 250;
    Width := 277;
    Height := 21;
    TabStop := false;
    CharCase := ecUpperCase;
    TabOrder := 7;
    Text := '';
  end;
  MaskEdit5 := TMaskEdit.Create(FForm);
  with MaskEdit5 do
  begin
    Left := 101;
    Top := 279;
    Width := 277;
    Height := 21;
    TabStop := false;
    CharCase := ecUpperCase;
    TabOrder := 8;
    Text := '';
  end;
  MaskEdit6 := TMaskEdit.Create(FForm);
  with MaskEdit6 do
  begin
    Left := 101;
    Top := 301;
    Width := 277;
    Height := 21;
    TabStop := false;
    CharCase := ecUpperCase;
    TabOrder := 8;
    Text := '';
  end;

  if oPesquisa.Pagina['Mestre'] <> nil then
    exit;

  oPesquisa.linhas.clear;
  oPesquisa.linhas.Add('E_ORIG');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Origem';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit1;

  oPesquisa.linhas.Add('FORN_CLI');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Destino';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit2;

  oPesquisa.linhas.Add('DOC');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Doc.Fiscal';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit4;

  oPesquisa.linhas.Add('CODIGOF');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Codigo Fiscal:';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit5;

  oPesquisa.NovaPagina('Mestre');
  oPesquisa.Pagina['Mestre'].Caption := '&1) Notas Fiscais';

  oPesquisa.linhas.clear;
  oPesquisa.linhas.Add('CONT');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Contrato';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit3;
  // pesquise(

  oPesquisa.linhas.Add('PROD');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Produto:';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit6;
  oPesquisa.NovaPagina('Itens1');
  oPesquisa.Pagina['Itens1'].Caption := '&2) Itens';

  oPesquisa.ActivePageIndex := 0;

  //
end;

procedure TNFiscais_Novo.Valide_Quant_V(Sender: TField);
var
  id_item_nf: Integer;
  adodataset: TAdoDataset;
  bMark: TBytes;
  BeforePost, AfterPost: TDataSetNotifyEvent;
  tfilter: string;
  filtered: boolean;
  totquant: double;
  sdo_item: double;
  oDataSet: TDataSet;
  mensagemerro: boolean;
  oQuery: TAdoDataset;
  str: string;
  i: Integer;
begin // parei aqui
  //
  if TFloatField(Sender).value < 0 then
    raise EInvalidOp.CreateFmt('Numero Negativo???', []);

  if TFloatField(Sender).value = 0 then
    raise EInvalidOp.CreateFmt('Quant ZERO???', []);

  oDataSet := (Sender as TField).DataSet;
  // valor que irá entrar no sdo das nfs
  // se for positivo soma ao saldo
  // se for negativo abate do saldo //
  totquant := oDataSet.FieldByName('QUANTV_ANT').AsFloat -
    TFloatField(Sender).value;

  id_item_nf := oDataSet.FieldByName('id_venda').asInteger;

  adodataset := oVendaDisp.oTable;
  adodataset.DisableControls;
  BeforePost := adodataset.BeforePost;
  AfterPost := adodataset.AfterPost;
  adodataset.BeforePost := nil;
  adodataset.AfterPost := nil;
  mensagemerro := false;
  bMark := adodataset.GetBookmark;
  tfilter := adodataset.Filter;
  filtered := adodataset.filtered;
  adodataset.filtered := false;
  adodataset.Filter := 'ID = ' + inttostr(id_item_nf);
  adodataset.filtered := true;
  if (adodataset.RecordCount > 0) then
  begin
    sdo_item := adodataset.FieldByName('SDOQUANT').AsFloat;
    sdo_item := sdo_item + totquant;
    if (sdo_item < 0) then
    begin
      mensagemerro := true;
    end;
  end
  else
  begin
    oQuery := TAdoDataset.Create(self);

    str := 'SELECT  vendas.id, vendas.data, vendas.safra, vendas.prod, vendas.cont, vendas.quant,'
    +'(valor + ISNULL(compl.VALOR_COMPLEM,0)) valor  ,'
     +'  CAST(ROUND((valor + ISNULL(compl.VALOR_COMPLEM,0))/ quant,2) as float) preco, '

    +'vendas.doc, vendas.firma, vendas.prod_tp, vendas.certif, vendas.quant as sdoquant '
      + ' FROM VENDAS '
      +'  LEFT JOIN  VENDAS_COMPLEM compl ON compl.SAFRA = vendas.safra and compl.PROD = vendas.PROD and compl.CONT = vendas.CONT '
      +'WHERE ' + ' vendas.ID =  ' + inttostr(id_item_nf);

    oQuery := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', oQuery);
    if (oQuery.RecordCount > 0) then
    begin
      adodataset.Insert;
      for i := 0 to adodataset.FieldDefs.Count - 1 do
      begin
        if (oQuery.Fields.FindField(adodataset.Fields[i].FieldName) <> nil) then
          adodataset.FieldByName(adodataset.Fields[i].FieldName).value :=
            oQuery.FieldByName(adodataset.FieldDefs[i].Name).value;
      end;
      adodataset.Post;
    end;
  end;
  adodataset.Filter := tfilter;
  adodataset.filtered := filtered;
  adodataset.GotoBookmark(bMark);
  adodataset.EnableControls;
  adodataset.BeforePost := BeforePost;
  adodataset.AfterPost := AfterPost;
  if mensagemerro then
    raise EInvalidOp.CreateFmt('Quant > Saldo Contrato ?', []);

  //
end;

procedure TNFiscais_Novo.Valide_Quant(Sender: TField);
var
  id_item_nf: Integer;
  adodataset: TAdoDataset;
  bMark: TBytes;
  BeforePost, AfterPost: TDataSetNotifyEvent;
  tfilter: string;
  filtered: boolean;
  totquant: double;
  sdo_item: double;
  oDataSet: TDataSet;
  mensagemerro: boolean;
  oQuery: TAdoDataset;
  str: string;
  i: Integer;
begin
  //
  if TFloatField(Sender).value < 0 then
    raise EInvalidOp.CreateFmt('Numero Negativo???', []);

  if TFloatField(Sender).value = 0 then
    raise EInvalidOp.CreateFmt('Quant ZERO???', []);

  oDataSet := (Sender as TField).DataSet;
  // valor que irá entrar no sdo das nfs
  // se for positivo soma ao saldo
  // se for negativo abate do saldo //
  totquant := oDataSet.FieldByName('KG_ANT').AsFloat -
    TFloatField(Sender).value;

  id_item_nf := oDataSet.FieldByName('LOTE_ID').asInteger;

  adodataset := oLoteDisp.oTable;
  adodataset.DisableControls;
  BeforePost := adodataset.BeforePost;
  AfterPost := adodataset.AfterPost;
  adodataset.BeforePost := nil;
  adodataset.AfterPost := nil;
  mensagemerro := false;
  bMark := adodataset.GetBookmark;
  tfilter := adodataset.Filter;
  filtered := adodataset.filtered;
  adodataset.filtered := false;
  adodataset.Filter := 'ID = ' + inttostr(id_item_nf);
  adodataset.filtered := true;
  if (adodataset.RecordCount > 0) then
  begin
    sdo_item := adodataset.FieldByName('SDOKG_ENT').AsFloat;

    sdo_item := sdo_item + totquant;
    if (sdo_item < 0) then
    begin
      mensagemerro := true;
    end;
  end
  else
  begin
    oQuery := TAdoDataset.Create(self);

    str := ' SELECT id, setor, prod, safra, lote,  dta_ent, benef,   ' +
      ' kg_ent, kg_ent as SDOKG_ENT ' + ' FROM lote WHERE ' + ' ID =  ' +
      inttostr(id_item_nf);
    oQuery := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', oQuery);
    if (oQuery.RecordCount > 0) then
    begin
      adodataset.Insert;
      for i := 0 to adodataset.FieldDefs.Count - 1 do
      begin
        if (oQuery.Fields.FindField(adodataset.Fields[i].FieldName) <> nil) then
          adodataset.FieldByName(adodataset.Fields[i].FieldName).value :=
            oQuery.FieldByName(adodataset.FieldDefs[i].Name).value;
      end;
      adodataset.Post;
    end;
  end;
  adodataset.Filter := tfilter;
  adodataset.filtered := filtered;
  adodataset.GotoBookmark(bMark);
  adodataset.EnableControls;
  adodataset.BeforePost := BeforePost;
  adodataset.AfterPost := AfterPost;
  if mensagemerro then
    raise EInvalidOp.CreateFmt('Quant > Saldo Lote ?', []);

end;

/// // Procedimentos relativos à NFE
///
///

procedure TNFiscais_Novo.LoteDisp_to_NFeLote;

var
  // adodataset: TAdoDataset;
  bMark: TBytes;
  fieldNotify: TFieldNotifyEvent;
  BeforePost, BeforeDelete: TDataSetNotifyEvent;
  AfterPost, AfterDelete: TDataSetNotifyEvent;
  tfilter: string;
  filtered: boolean;
  Lista: TStrings;
  i: Integer;
  totlancado, totalancar, quant: double;
  arrayjson: TJsonArray;
  tid: Integer;
  oArray: TJsonArray;
  str: string;
  oExclua: TStrings;
begin

  // with oEncapsulaFiscais do
  // begin
  if (oLoteDisp.oTable.RecordCount = 0) then
    exit;
  if (UPPERCASE(copy(oMestre.oTable.FieldByName('Evento').AsString,1,4)) = 'CANC') then
  begin
     ShowMessage('Operação Ilegal!! Nota Cancelada!!');
     exit;
  end;

  totalancar := oItens.oTable.FieldByName('cQuant').AsFloat;

  totlancado := 0; // oNfeLote.Campos.Total;
  if (oNfeLote.oTable.RecordCount > 0) then
  begin
    bMark := oNfeLote.oTable.GetBookmark;
    oNfeLote.oTable.DisableControls;
    oNfeLote.oTable.First;
    while (not oNfeLote.oTable.Eof) do
    begin
      totlancado := totlancado + oNfeLote.oTable.FieldByName('KG').AsFloat;
      oNfeLote.oTable.Next;
    end;
    oNfeLote.oTable.GotoBookmark(bMark);
    oNfeLote.oTable.EnableControls;
  end;
  if (totlancado = totalancar) then
  begin
    ShowMessage('Não Há Sdo Quant a Ligar');
    exit;
  end;
  if (totlancado > totalancar) then
  begin
    ShowMessage('Erro Total Lançado Maior que do Item');
    exit;
  end;

  oLoteDisp.oTable.DisableControls;
  bMark := oLoteDisp.oTable.GetBookmark;
  tfilter := oLoteDisp.oTable.Filter;
  filtered := oLoteDisp.oTable.filtered;

  Lista := TStringList.Create();
  for i := 0 to oLoteDisp.DBGrid.SelectedRows.Count - 1 do
  begin
    try
      oLoteDisp.oTable.GotoBookmark(oLoteDisp.DBGrid.SelectedRows.Items[i]);
    except
      continue;
    end;
    Lista.Add(oLoteDisp.oTable.FieldByName('ID').AsString);
  end;

  if Lista.Count = 0 then
  begin
    oLoteDisp.oTable.First;

    while (not oLoteDisp.oTable.Eof) do
    begin
      Lista.Add(oLoteDisp.oTable.FieldByName('ID').AsString);
      oLoteDisp.oTable.Next;
    end;
  end;

  //
  fieldNotify := oNfeLote.oTable.FindField('KG').OnValidate;
  oNfeLote.oTable.FindField('KG').OnValidate := nil;
  BeforePost := oNfeLote.oTable.BeforePost;
  BeforeDelete := oNfeLote.oTable.BeforeDelete;
  AfterPost := oNfeLote.oTable.AfterPost;
  AfterDelete := oNfeLote.oTable.AfterDelete;

  oNfeLote.oTable.BeforePost := nil;
  oNfeLote.oTable.BeforeDelete := nil;
  oNfeLote.oTable.AfterPost := nil;
  oNfeLote.oTable.AfterDelete := nil;

  oExclua := TStringList.Create;
  oExclua.Add('KG_ANT');

  oNfeLote.oTable.DisableControls;
  tid := 1;
  str := 'Select MAX(ID)  from NFE_LOTE';
  arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_ESCRITOR);
  if (arrayjson.size > 0) then
  begin
    tid := strtoInt(arrayjson.Get(0).value) + 1;
  end;
  totalancar := totalancar - totlancado;
  for i := 0 to Lista.Count - 1 do
  begin
    if (totalancar = 0) then
      break;

    oLoteDisp.oTable.filtered := false;
    if oLoteDisp.oTable.RecordCount = 0 then
      break;
    oLoteDisp.oTable.Filter := 'ID = ' + Lista[i];
    oLoteDisp.oTable.filtered := true;

    if (oLoteDisp.oTable.FieldByName('SDOKG_ENT').AsFloat > 0) then
    begin
      quant := oLoteDisp.oTable.FieldByName('SDOKG_ENT').AsFloat;

      if (quant > totalancar) then
      begin
        quant := totalancar;
        // totalancar := 0;
      end;

      with oNfeLote.oTable do
      begin
        try
          Append;

          FieldByName('ID').asInteger := tid;
          inc(tid, 1);
          FieldByName('ITENSNF_ID').asInteger :=
            oMestre.oTable.FieldByName('NFISCAL').asInteger;
                                                 // antes era  oLoteDisp.oTable.FieldByName('ID').asInteger
          FieldByName('LOTE_ID').asInteger := oLoteDisp.oTable.FieldByName('ID_LOTE')
            .asInteger;
          FieldByName('DTA_ENT').asDateTime := oLoteDisp.oTable.FieldByName
            ('DTA_ENT').asDateTime;
          FieldByName('DTA_EMI').asDateTime :=
            oMestre.oTable.FieldByName('DtaEmi').asDateTime;

          FieldByName('PROD').AsString := oLoteDisp.oTable.FieldByName
            ('PROD').AsString;

          FieldByName('LOTE').AsString := oLoteDisp.oTable.FieldByName
            ('LOTE').AsString;
          FieldByName('SETOR').AsString := oLoteDisp.oTable.FieldByName
            ('SETOR').AsString;
          FieldByName('SAFRA').AsString := oLoteDisp.oTable.FieldByName
            ('SAFRA').AsString;
          FieldByName('NFISCAL').asInteger := oMestre.oTable.FieldByName
            ('NFISCAL').asInteger;
          FieldByName('SERIE').asInteger := oMestre.oTable.FieldByName('SERIE')
            .asInteger;
          FieldByName('KG').AsFloat := quant;
          FieldByName('KG_ANT').AsFloat := quant;

          totalancar := totalancar - quant;

          // para combatibilizar com o itensfis..
          FieldByName('FORN_CLI').AsString := '    20  ';
          FieldByName('E_ORIG').AsString := '    ' +
            oLoteDisp.oTable.FieldByName('SETOR').AsString;
          if trim(oLoteDisp.oTable.FieldByName('SETOR').AsString) = '9' then
            FieldByName('E_ORIG').AsString := FieldByName('E_ORIG')
              .AsString + ' 9'
          else
            FieldByName('E_ORIG').AsString := FieldByName('E_ORIG')
              .AsString + '  ';
          FieldByName('CODIGOF').AsString := '122';
          GraveRegistro(oNfeLote.oTable, dmadofinan.PATH_TRABALHO,
            'NFE_LOTE', oExclua);
          Post;
        finally
        end;
      end;

      oLoteDisp.oTable.Edit;
      oLoteDisp.oTable.FieldByName('SDOKG_ENT').AsFloat :=
        oLoteDisp.oTable.FieldByName('SDOKG_ENT').AsFloat - quant;
      oLoteDisp.oTable.Post;
    end;
  end;

  // construa gravação em bloco e soma totais browse
  with oNfeLote do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;

  { oArray := TJsonArray.Create;

    oNfeLote.oTable.

    oNfeLote.oTable.First;
    while not oNfeLote.oTable.eof do
    begin
    FuncaoSoma(oNfeLote.Campos, oNfeLote.oTable, false);
    str := ConstruaInclusao(oNfeLote.oTable, 'NFE_LOTE',oExclua); // , 'ID', oexclua);
    oArray.Add(str);
    oNfeLote.oTable.next;
    end;
    try
    if oArray.Count > 0 then
    GenericoAdoEditeDiversos(oArray, dmadofinan.PATH_TRABALHO);

    except
    showMessage('Erro Inserção registros');
    end;
  }
  oNfeLote.oTable.FindField('KG').OnValidate := fieldNotify;
  oNfeLote.oTable.BeforePost := BeforePost;
  oNfeLote.oTable.BeforeDelete := BeforeDelete;
  oNfeLote.oTable.AfterPost := AfterPost;
  oNfeLote.oTable.AfterDelete := AfterDelete;

  oLoteDisp.oTable.Filter := tfilter;
  oLoteDisp.oTable.filtered := filtered;
  with oLoteDisp do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  with oLoteDisp.oTable do
  begin
    if RecordCount > 0 then
    begin
      First;
      while not Eof do
      begin
        FuncaoSoma(oLoteDisp.Campos, oLoteDisp.oTable, false);
        Next;
      end;
      try
        if oLoteDisp.oTable.BookmarkValid(bMark) then
          oLoteDisp.oTable.GotoBookmark(bMark);
      except
      end;
    end;
  end;

  oLoteDisp.oTable.EnableControls;
  oLoteDisp.ColocaTotal;

  with oNfeLote.oTable do
  begin
    First;
    while not Eof do
    begin
      FuncaoSoma(oNfeLote.Campos, oNfeLote.oTable, false);
      Next;
    end;
  end;

  with oNfeLote.oTable do
  begin
    First;
    EnableControls;
  end;
  oNfeLote.ColocaTotal;
  // end;

end;

procedure TNFiscais_Novo.VendaDisp_to_NFeVenda;
var
  // adodataset: TAdoDataset;
  bMark: TBytes;
  fieldNotify: TFieldNotifyEvent;
  BeforePost, BeforeDelete: TDataSetNotifyEvent;
  AfterPost, AfterDelete: TDataSetNotifyEvent;
  tfilter: string;
  filtered: boolean;
  Lista: TStrings;
  i: Integer;
  totlancado, totalancar, quant: double;
  arrayjson: TJsonArray;
  tid: Integer;
  oArray: TJsonArray;
  str: string;
  oExclua: TStrings;
  firma_unica: string;
begin

  // with oEncapsulaFiscais do
  // begin
  if (oVendaDisp.oTable.RecordCount = 0) then
    exit;

//  totalancar := oItens.oTable.FieldByName('cQuant').AsFloat;

 totalancar :=  0;

 if (oItens.oTable.RecordCount > 0) then
 begin
    bMark := oItens.oTable.GetBookmark;
    oItens.oTable.DisableControls;

    oItens.oTable.First;
    while (not oItens.oTable.Eof) do
    begin
      totalancar := totalancar + oItens.oTable.FieldByName
        ('cQuant').AsFloat;
      oItens.oTable.Next;
    end;
    oItens.oTable.GotoBookmark(bMark);
    oItens.oTable.EnableControls;
  end;




  totlancado := 0; // oNFeVenda.Campos.Total;
  if (oNfeVenda.oTable.RecordCount > 0) then
  begin
    bMark := oNfeVenda.oTable.GetBookmark;
    oNfeVenda.oTable.DisableControls;

    oNfeVenda.oTable.First;
    while (not oNfeVenda.oTable.Eof) do
    begin
      totlancado := totlancado + oNfeVenda.oTable.FieldByName
        ('QUANT_V').AsFloat;
      oNfeVenda.oTable.Next;
    end;
    oNfeVenda.oTable.GotoBookmark(bMark);
    oNfeVenda.oTable.EnableControls;
  end;
  if (totlancado = totalancar) then
  begin
    ShowMessage('Não Há Sdo Quant a Ligar');
    exit;
  end;
  if (totlancado > totalancar) then
  begin
    ShowMessage('Erro Total Lançado Maior que do Item');
    exit;
  end;

  oVendaDisp.oTable.DisableControls;
  bMark := oVendaDisp.oTable.GetBookmark;
  tfilter := oVendaDisp.oTable.Filter;
  filtered := oVendaDisp.oTable.filtered;
  firma_unica := trim(oMestre.oTable.FieldByName('FIRMA').AsString);
  Lista := TStringList.Create();
  for i := 0 to oVendaDisp.DBGrid.SelectedRows.Count - 1 do
  begin
    try
      oVendaDisp.oTable.GotoBookmark(oVendaDisp.DBGrid.SelectedRows.Items[i]);
    except
      continue;
    end;
    if firma_unica = '' then
      firma_unica := oVendaDisp.oTable.FieldByName('FIRMA').AsString
    else if (firma_unica <> oVendaDisp.oTable.FieldByName('FIRMA').AsString)
    then
      continue;
    Lista.Add(oVendaDisp.oTable.FieldByName('VENDAS_ID').AsString);
  end;

  if Lista.Count = 0 then
  begin
    oVendaDisp.oTable.First;
    firma_unica := trim(oMestre.oTable.FieldByName('FIRMA').AsString);
    while (not oVendaDisp.oTable.Eof) do
    begin
      if firma_unica = '' then
        firma_unica := oVendaDisp.oTable.FieldByName('FIRMA').AsString
      else if (firma_unica <> oVendaDisp.oTable.FieldByName('FIRMA').AsString)
      then
      begin
        oVendaDisp.oTable.Next;
        continue;
      end;
      Lista.Add(oVendaDisp.oTable.FieldByName('VENDAS_ID').AsString);

      oVendaDisp.oTable.Next;
    end;
  end;

  if (trim(oMestre.oTable.FieldByName('FIRMA').AsString) = '') and
    (trim(firma_unica) <> '') then
  begin
    oMestre.oTable.Edit;
    oMestre.oTable.FieldByName('FIRMA').AsString := firma_unica;
    oMestre.oTable.Post;
  end;

  //
  fieldNotify := oNfeVenda.oTable.FindField('QUANT_V').OnValidate;
  oNfeVenda.oTable.FindField('QUANT_V').OnValidate := nil;
  BeforePost := oNfeVenda.oTable.BeforePost;
  BeforeDelete := oNfeVenda.oTable.BeforeDelete;
  AfterPost := oNfeVenda.oTable.AfterPost;
  AfterDelete := oNfeVenda.oTable.AfterDelete;

  oNfeVenda.oTable.BeforePost := nil;
  oNfeVenda.oTable.BeforeDelete := nil;
  oNfeVenda.oTable.AfterPost := nil;
  oNfeVenda.oTable.AfterDelete := nil;

  oExclua := TStringList.Create;
  oExclua.Add('QUANTV_ANT');

  oNfeVenda.oTable.DisableControls;
  tid := 1;
  str := 'Select MAX(ID)  from NFE_VENDA';
  arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_ESCRITOR);
  if (arrayjson.size > 0) then
  begin
    tid := strtoInt(arrayjson.Get(0).value) + 1;
  end;


  totalancar := totalancar - totlancado;
  for i := 0 to Lista.Count - 1 do
  begin
    if (totalancar = 0) then
      break;

    oVendaDisp.oTable.filtered := false;
    if oVendaDisp.oTable.RecordCount = 0 then
      break;
    oVendaDisp.oTable.Filter := 'VENDAS_ID = ' + Lista[i];
    oVendaDisp.oTable.filtered := true;

    if (oVendaDisp.oTable.FieldByName('SDOQUANT').AsFloat > 0) then
    begin
      quant := oVendaDisp.oTable.FieldByName('SDOQUANT').AsFloat;

      if (quant > totalancar) then
      begin
        quant := totalancar;
        // totalancar := 0;
      end;

      with oNfeVenda.oTable do
      begin
        try
          Append;

          FieldByName('ID').asInteger := tid;
          inc(tid, 1);
          FieldByName('ID_ITENS').asInteger :=
            oMestre.oTable.FieldByName('NFISCAL').asInteger;

          FieldByName('ID_VENDA').asInteger := oVendaDisp.oTable.FieldByName
            ('VENDAS_ID').asInteger;
          FieldByName('DTA_VENDA').asDateTime := oVendaDisp.oTable.FieldByName
            ('DATA').asDateTime;
          FieldByName('DTA_EMI').asDateTime :=
            oMestre.oTable.FieldByName('DtaEmi').asDateTime;

          FieldByName('PROD').AsString := oVendaDisp.oTable.FieldByName
            ('PROD').AsString;
          FieldByName('CONT').AsString := oVendaDisp.oTable.FieldByName
            ('CONT').AsString;

          FieldByName('SAFRA').AsString := oVendaDisp.oTable.FieldByName
            ('SAFRA').AsString;
          FieldByName('FIRMA').AsString := oVendaDisp.oTable.FieldByName
            ('FIRMA').AsString;

          FieldByName('NFISCAL').asInteger := oMestre.oTable.FieldByName
            ('NFISCAL').asInteger;
          FieldByName('SERIE').asInteger := oMestre.oTable.FieldByName('SERIE')
            .asInteger;
          // prod_tp, certif
          FieldByName('PROD_TP').asInteger := oVendaDisp.oTable.FieldByName
            ('PROD_TP').asInteger;
          FieldByName('CERTIF').asInteger := oVendaDisp.oTable.FieldByName
            ('CERTIF').asInteger;

          FieldByName('QUANT_V').AsFloat := quant;
          FieldByName('QUANTV_ANT').AsFloat := quant;

          totalancar := totalancar - quant;

          FieldByName('E_ORIG').AsString := '    20  ';
          // não tem forn_cli
          // FieldByName('FIRMA').AsString :=  oVendaDisp.oTable.FieldByName('FIRMA').AsString;
          FieldByName('CODIGOF').AsString := '511';
          // FieldByName('CONT').AsString := oVendaDisp.oTable.FieldByName('SAFRA').AsString+
          // oVendaDisp.oTable.FieldByName('CONT').AsString;

          GraveRegistro(oNfeVenda.oTable, dmadofinan.PATH_TRABALHO,
            'NFE_VENDA', oExclua);
          Post;
        finally
        end;
      end;

      oVendaDisp.oTable.Edit;
      oVendaDisp.oTable.FieldByName('SDOQUANT').AsFloat :=
        oVendaDisp.oTable.FieldByName('SDOQUANT').AsFloat - quant;
      oVendaDisp.oTable.Post;
    end;
  end;

  // construa gravação em bloco e soma totais browse
  with oNfeVenda do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;

  oNfeVenda.oTable.FindField('QUANT_V').OnValidate := fieldNotify;
  oNfeVenda.oTable.BeforePost := BeforePost;
  oNfeVenda.oTable.BeforeDelete := BeforeDelete;
  oNfeVenda.oTable.AfterPost := AfterPost;
  oNfeVenda.oTable.AfterDelete := AfterDelete;

  oVendaDisp.oTable.Filter := tfilter;
  oVendaDisp.oTable.filtered := filtered;
  with oVendaDisp do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  with oVendaDisp.oTable do
  begin
    if RecordCount > 0 then
    begin
      First;
      while not Eof do
      begin
        FuncaoSoma(oVendaDisp.Campos, oVendaDisp.oTable, false);
        Next;
      end;
      try
        if oVendaDisp.oTable.BookmarkValid(bMark) then
          oVendaDisp.oTable.GotoBookmark(bMark);
      except
      end;
    end;
  end;

  oVendaDisp.oTable.EnableControls;
  oVendaDisp.ColocaTotal;

  with oNfeVenda.oTable do
  begin
    First;
    while not Eof do
    begin
      FuncaoSoma(oNfeVenda.Campos, oNfeVenda.oTable, false);
      Next;
    end;
  end;

  with oNfeVenda.oTable do
  begin
    First;
    EnableControls;
  end;
  oNfeVenda.ColocaTotal;
  // end;

  //
end;


procedure TNFiscais_Novo.VendaPoDisp_to_NFeVenda;
var
  // adodataset: TAdoDataset;
  bMark: TBytes;
  fieldNotify: TFieldNotifyEvent;
  BeforePost, BeforeDelete: TDataSetNotifyEvent;
  AfterPost, AfterDelete: TDataSetNotifyEvent;
  tfilter: string;
  filtered: boolean;
  Lista: TStrings;
  i: Integer;
  totlancado, totalancar, quant: double;
  arrayjson: TJsonArray;
  tid: Integer;
  oArray: TJsonArray;
  str: string;
  oExclua: TStrings;
  firma_unica: string;
begin

  // with oEncapsulaFiscais do
  // begin
  if (oVendaPoDisp.oTable.RecordCount = 0) then
    exit;

//  totalancar := oItens.oTable.FieldByName('cQuant').AsFloat;

 totalancar :=  0;

 if (oItens.oTable.RecordCount > 0) then
 begin
    bMark := oItens.oTable.GetBookmark;
    oItens.oTable.DisableControls;

    oItens.oTable.First;
    while (not oItens.oTable.Eof) do
    begin
      totalancar := totalancar + oItens.oTable.FieldByName
        ('cQuant').AsFloat;
      oItens.oTable.Next;
    end;
    oItens.oTable.GotoBookmark(bMark);
    oItens.oTable.EnableControls;
  end;




  totlancado := 0; // oNFeVenda.Campos.Total;
  if (oNfeVenda.oTable.RecordCount > 0) then
  begin
    bMark := oNfeVenda.oTable.GetBookmark;
    oNfeVenda.oTable.DisableControls;

    oNfeVenda.oTable.First;
    while (not oNfeVenda.oTable.Eof) do
    begin
      totlancado := totlancado + oNfeVenda.oTable.FieldByName
        ('QUANT_V').AsFloat;
      oNfeVenda.oTable.Next;
    end;
    oNfeVenda.oTable.GotoBookmark(bMark);
    oNfeVenda.oTable.EnableControls;
  end;
  if (totlancado = totalancar) then
  begin
    ShowMessage('Não Há Sdo Quant a Ligar');
    exit;
  end;
  if (totlancado > totalancar) then
  begin
    ShowMessage('Erro Total Lançado Maior que do Item');
    exit;
  end;

  oVendaPoDisp.oTable.DisableControls;
  bMark := oVendaPoDisp.oTable.GetBookmark;
  tfilter := oVendaPoDisp.oTable.Filter;
  filtered := oVendaPoDisp.oTable.filtered;
  firma_unica := trim(oMestre.oTable.FieldByName('FIRMA').AsString);
  Lista := TStringList.Create();
  for i := 0 to oVendaPoDisp.DBGrid.SelectedRows.Count - 1 do
  begin
    try
      oVendaPoDisp.oTable.GotoBookmark(oVendaPoDisp.DBGrid.SelectedRows.Items[i]);
    except
      continue;
    end;
    if firma_unica = '' then
      firma_unica := oVendaPoDisp.oTable.FieldByName('FIRMA').AsString
    else if (firma_unica <> oVendaPoDisp.oTable.FieldByName('FIRMA').AsString)
    then
      continue;
    Lista.Add(oVendaPoDisp.oTable.FieldByName('VENDAS_ID').AsString);
  end;

  if Lista.Count = 0 then
  begin
    oVendaPoDisp.oTable.First;
    firma_unica := trim(oMestre.oTable.FieldByName('FIRMA').AsString);
    while (not oVendaPoDisp.oTable.Eof) do
    begin
      if firma_unica = '' then
        firma_unica := oVendaPoDisp.oTable.FieldByName('FIRMA').AsString
      else if (firma_unica <> oVendaPoDisp.oTable.FieldByName('FIRMA').AsString)
      then
      begin
        oVendaPoDisp.oTable.Next;
        continue;
      end;
      Lista.Add(oVendaPoDisp.oTable.FieldByName('VENDAS_ID').AsString);

      oVendaPoDisp.oTable.Next;
    end;
  end;

  if (trim(oMestre.oTable.FieldByName('FIRMA').AsString) = '') and
    (trim(firma_unica) <> '') then
  begin
    oMestre.oTable.Edit;
    oMestre.oTable.FieldByName('FIRMA').AsString := firma_unica;
    oMestre.oTable.Post;
  end;

  //
  fieldNotify := oNfeVenda.oTable.FindField('QUANT_V').OnValidate;
  oNfeVenda.oTable.FindField('QUANT_V').OnValidate := nil;
  BeforePost := oNfeVenda.oTable.BeforePost;
  BeforeDelete := oNfeVenda.oTable.BeforeDelete;
  AfterPost := oNfeVenda.oTable.AfterPost;
  AfterDelete := oNfeVenda.oTable.AfterDelete;

  oNfeVenda.oTable.BeforePost := nil;
  oNfeVenda.oTable.BeforeDelete := nil;
  oNfeVenda.oTable.AfterPost := nil;
  oNfeVenda.oTable.AfterDelete := nil;

  oExclua := TStringList.Create;
  oExclua.Add('QUANTV_ANT');

  oNfeVenda.oTable.DisableControls;
  tid := 1;
  str := 'Select MAX(ID)  from NFE_VENDA';
  arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_ESCRITOR);
  if (arrayjson.size > 0) then
  begin
    tid := strtoInt(arrayjson.Get(0).value) + 1;
  end;


  totalancar := totalancar - totlancado;
  for i := 0 to Lista.Count - 1 do
  begin
    if (totalancar = 0) then
      break;

    oVendaPoDisp.oTable.filtered := false;
    if oVendaPoDisp.oTable.RecordCount = 0 then
      break;
    oVendaPoDisp.oTable.Filter := 'VENDAS_ID = ' + Lista[i];
    oVendaPoDisp.oTable.filtered := true;

    if (oVendaPoDisp.oTable.FieldByName('SDOQUANT').AsFloat > 0) then
    begin
      quant := oVendaPoDisp.oTable.FieldByName('SDOQUANT').AsFloat;

      if (quant > totalancar) then
      begin
        quant := totalancar;
        // totalancar := 0;
      end;

      with oNfeVenda.oTable do
      begin
        try
          Append;

          FieldByName('ID').asInteger := tid;
          inc(tid, 1);
          FieldByName('ID_ITENS').asInteger :=
            oMestre.oTable.FieldByName('NFISCAL').asInteger;

          FieldByName('ID_VENDA').asInteger := oVendaPoDisp.oTable.FieldByName
            ('VENDAS_ID').asInteger;
          FieldByName('DTA_VENDA').asDateTime := oVendaPoDisp.oTable.FieldByName
            ('DATA').asDateTime;
          FieldByName('DTA_EMI').asDateTime :=
            oMestre.oTable.FieldByName('DtaEmi').asDateTime;
          // PARA A GERAçÂO DATA NFISCAL de VENDA DO BANCO DE DADOS TEM QUE SER CAcAU '  1'
          FieldByName('PROD').AsString := '  1';
          //oVendaPoDisp.oTable.FieldByName('PROD').AsString;
          FieldByName('CONT').AsString := oVendaPoDisp.oTable.FieldByName
            ('CONT').AsString;

          FieldByName('SAFRA').AsString := oVendaPoDisp.oTable.FieldByName
            ('SAFRA').AsString;
          FieldByName('FIRMA').AsString := oVendaPoDisp.oTable.FieldByName
            ('FIRMA').AsString;

          FieldByName('NFISCAL').asInteger := oMestre.oTable.FieldByName
            ('NFISCAL').asInteger;
          FieldByName('SERIE').asInteger := oMestre.oTable.FieldByName('SERIE')
            .asInteger;
          // prod_tp, certif        E O PROD_TIPO = 4
          FieldByName('PROD_TP').asInteger := 4;//oVendaPoDisp.oTable.FieldByName
            //('PROD_TP').asInteger;
          FieldByName('CERTIF').asInteger := oVendaPoDisp.oTable.FieldByName
            ('CERTIF').asInteger;

          FieldByName('QUANT_V').AsFloat := quant;
          FieldByName('QUANTV_ANT').AsFloat := quant;

          totalancar := totalancar - quant;
          /// ALTERAR
         // FieldByName('E_ORIG').AsString := '    20  ';
         // FieldByName('CODIGOF').AsString := '511';

          GraveRegistro(oNfeVenda.oTable, dmadofinan.PATH_TRABALHO,
            'NFE_VENDA', oExclua);
          Post;
        finally
        end;
      end;

      oVendaPoDisp.oTable.Edit;
      oVendaPoDisp.oTable.FieldByName('SDOQUANT').AsFloat :=
        oVendaPoDisp.oTable.FieldByName('SDOQUANT').AsFloat - quant;
      oVendaPoDisp.oTable.Post;
    end;
  end;

  // construa gravação em bloco e soma totais browse
  with oNfeVenda do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;

  oNfeVenda.oTable.FindField('QUANT_V').OnValidate := fieldNotify;
  oNfeVenda.oTable.BeforePost := BeforePost;
  oNfeVenda.oTable.BeforeDelete := BeforeDelete;
  oNfeVenda.oTable.AfterPost := AfterPost;
  oNfeVenda.oTable.AfterDelete := AfterDelete;

  oVendaPoDisp.oTable.Filter := tfilter;
  oVendaPoDisp.oTable.filtered := filtered;
  with oVendaPoDisp do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  with oVendaPoDisp.oTable do
  begin
    if RecordCount > 0 then
    begin
      First;
      while not Eof do
      begin
        FuncaoSoma(oVendaPoDisp.Campos, oVendaPoDisp.oTable, false);
        Next;
      end;
      try
        if oVendaPoDisp.oTable.BookmarkValid(bMark) then
          oVendaPoDisp.oTable.GotoBookmark(bMark);
      except
      end;
    end;
  end;

  oVendaPoDisp.oTable.EnableControls;
  oVendaPoDisp.ColocaTotal;

  with oNfeVenda.oTable do
  begin
    First;
    while not Eof do
    begin
      FuncaoSoma(oNfeVenda.Campos, oNfeVenda.oTable, false);
      Next;
    end;
  end;

  with oNfeVenda.oTable do
  begin
    First;
    EnableControls;
  end;
  oNfeVenda.ColocaTotal;
  // end;

  //
end;



procedure TNFiscais_Novo.Lerconfiguracao;
Var
  IniFile: String;
  Ini: TIniFile;
  Ok: boolean;
  StreamMemo: TMemoryStream;

 { edtAguardar_Text, edtTentativas_Text, edtIntervalo_Text: string;
  edtProxyHost_Text, edtProxyPorta_Text, edtProxyUser_Text,
    edtProxySenha_Text: string;
  }
begin
  exit;
  IniFile := ChangeFileExt(Application.ExeName, '.ini');

  Ini := TIniFile.Create(IniFile);
  try
    // {$IFDEF ACBrNFeOpenSSL}
    { Label2.Top     := 56;
      edtSenha.Top   := 72;
      gbCertificado.Height := 144;
      edtCaminho.Text  := Ini.ReadString( 'Certificado','Caminho' ,'') ;
      edtSenha.Text    := Ini.ReadString( 'Certificado','Senha'   ,'') ;
      ACBrNFe1.Configuracoes.Certificados.Certificado  := edtCaminho.Text;
      ACBrNFe1.Configuracoes.Certificados.Senha        := edtSenha.Text;
      edtNumSerie.Visible := False;
      Label25.Visible := False;
      sbtnGetCert.Visible := False; }
    // {$ELSE}
    { edtNumSerie.Text := Ini.ReadString( 'Certificado','NumSerie','') ;
      edtSenha.Text    := Ini.ReadString( 'Certificado','Senha'   ,'') ;
      ACBrNFe1.Configuracoes.Certificados.NumeroSerie := edtNumSerie.Text;
      edtNumSerie.Text := ACBrNFe1.Configuracoes.Certificados.NumeroSerie;
      Label1.Caption := 'Informe o número de série do certificado'#13+
      'Disponível no Internet Explorer no menu'#13+
      'Ferramentas - Opções da Internet - Conteúdo '#13+
      'Certificados - Exibir - Detalhes - '#13+
      'Número do certificado';
      Label2.Top     := 136;
      edtSenha.Top   := 152;
      gbCertificado.Height := 184;
      Label2.Visible := True;
      edtSenha.Visible   := True;
      edtCaminho.Visible := False;
      sbtnCaminhoCert.Visible := False; }
    // {$ENDIF}

    // cbxAtualizarXML.Checked    := Ini.ReadBool(   'Geral','AtualizarXML',True) ;
    // cbxExibirErroSchema.Checked    := Ini.ReadBool(   'Geral','ExibirErroSchema',True) ;
    // edtFormatoAlerta.Text    := Ini.ReadString( 'Geral','FormatoAlerta'  ,'TAG:%TAGNIVEL% ID:%ID%/%TAG%(%DESCRICAO%) - %MSG%.') ;
    // cbFormaEmissao.ItemIndex := Ini.ReadInteger( 'Geral','FormaEmissao',0) ;
    // cbModeloDF.ItemIndex := Ini.ReadInteger( 'Geral','ModeloDF',0) ;
    // cbVersaoDF.ItemIndex := Ini.ReadInteger( 'Geral','VersaoDF',0) ;
    // edtIdToken.Text      := Ini.ReadString( 'Geral','IdToken'  ,'') ;
    // edtToken.Text        := Ini.ReadString( 'Geral','Token'  ,'') ;
    // ckSalvar.Checked     := Ini.ReadBool(   'Geral','Salvar'      ,True) ;
    // cbxRetirarAcentos.Checked := Ini.ReadBool(   'Geral','RetirarAcentos',True) ;
    // edtPathLogs.Text     := Ini.ReadString( 'Geral','PathSalvar'  ,PathWithDelim(ExtractFilePath(Application.ExeName))+'Logs') ;
    // edtPathSchemas.Text  := Ini.ReadString( 'Geral','PathSchemas'  ,PathWithDelim(ExtractFilePath(Application.ExeName))+'Schemas\'+GetEnumName(TypeInfo(TpcnVersaoDF), integer(cbVersaoDF.ItemIndex) )) ;

    with ACBrNFe1.Configuracoes.Geral do
    begin
      RetirarAcentos := true;
      AtualizarXMLCancelado := Ini.ReadBool('Geral', 'AtualizarXML', true);
      ExibirErroSchema := Ini.ReadBool('Geral', 'ExibirErroSchema', true);
      FormatoAlerta := Ini.ReadString('Geral', 'FormatoAlerta',
        'TAG:%TAGNIVEL% ID:%ID%/%TAG%(%DESCRICAO%) - %MSG%.');
      // edtFormatoAlerta.Text;
      FormaEmissao := TpcnTipoEmissao(Ini.ReadInteger('Geral',
        'FormaEmissao', 0));
      ModeloDF := TpcnModeloDF(Ini.ReadInteger('Geral', 'ModeloDF', 0));
      VersaoDF := TpcnVersaoDF(Ini.ReadInteger('Geral', 'VersaoDF', 0));
      IdCSC := Ini.ReadString('Geral', 'IdToken', ''); // edtIdToken.Text;
      CSC := IdCSC; // edtToken.Text;
      Salvar := Ini.ReadBool('Geral', 'Salvar', true); // ckSalvar.Checked;
      ACBrNFe1.Configuracoes.Arquivos.PathSalvar := Ini.ReadString('Geral', 'PathSalvar',
        PathWithDelim(ExtractFilePath(Application.ExeName)) + 'Logs');
      // edtPathLogs.Text;
      ACBrNFe1.Configuracoes.Arquivos.PathSchemas := Ini.ReadString('Geral', 'PathSchemas',
        PathWithDelim(ExtractFilePath(Application.ExeName)) + 'Schemas\' +
        GetEnumName(TypeInfo(TpcnVersaoDF), Integer(Ini.ReadInteger('Geral',
        'VersaoDF', 0)))); // edtPathSchemas.Text;
    end;

    // cbUF.ItemIndex        := cbUF.Items.IndexOf(Ini.ReadString( 'WebService','UF','BA')) ;
    // rgTipoAmb.ItemIndex   := Ini.ReadInteger( 'WebService','Ambiente'  ,0) ;
    // cbxVisualizar.Checked  := Ini.ReadBool(    'WebService','Visualizar',False) ;
    // cbxSalvarSOAP.Checked := Ini.ReadBool(    'WebService','SalvarSOAP',False) ;
    // cbxAjustarAut.Checked  := Ini.ReadBool(   'WebService','AjustarAut' ,False) ;
   { edtAguardar_Text := Ini.ReadString('WebService', 'Aguardar', '0');
    edtTentativas_Text := Ini.ReadString('WebService', 'Tentativas', '5');
    edtIntervalo_Text := Ini.ReadString('WebService', 'Intervalo', '0');
    edtProxyHost_Text := Ini.ReadString('Proxy', 'Host', '');
    edtProxyPorta_Text := Ini.ReadString('Proxy', 'Porta', '');
    edtProxyUser_Text := Ini.ReadString('Proxy', 'User', '');
    edtProxySenha_Text := Ini.ReadString('Proxy', 'Pass', '');

    with ACBrNFe1.Configuracoes.WebServices do
    begin
      UF := Ini.ReadString('WebService', 'UF', 'BA'); // cbUF.Text;
      Ambiente := StrToTpAmb(Ok, inttostr(Ini.ReadInteger('WebService',
        'Ambiente', 0) + 1));
      Visualizar := Ini.ReadBool('WebService', 'Visualizar', false);;
      // cbxVisualizar.Checked;
      Salvar := Ini.ReadBool('WebService', 'SalvarSOAP', false);
      // cbxSalvarSOAP.Checked;
      AjustaAguardaConsultaRet := Ini.ReadBool('WebService', 'AjustarAut',
        false); // cbxAjustarAut.Checked;

      if NaoEstaVazio(edtAguardar_Text) then
        AguardarConsultaRet := SeSenao(strtoInt(edtAguardar_Text) <
          1000, strtoInt(edtAguardar_Text) * 1000, strtoInt(edtAguardar_Text))
      else
        edtAguardar_Text := inttostr(AguardarConsultaRet);

      if NaoEstaVazio(edtTentativas_Text) then
        Tentativas := strtoInt(edtTentativas_Text)
      else
        edtTentativas_Text := inttostr(Tentativas);

      if NaoEstaVazio(edtIntervalo_Text) then
        IntervaloTentativas := SeSenao(strtoInt(edtIntervalo_Text) <
          1000, strtoInt(edtIntervalo_Text) * 1000, strtoInt(edtIntervalo_Text))
      else
        edtIntervalo_Text :=
          inttostr(ACBrNFe1.Configuracoes.WebServices.IntervaloTentativas);

      ProxyHost := edtProxyHost_Text;
      ProxyPort := edtProxyPorta_Text;
      ProxyUser := edtProxyUser_Text;
      ProxyPass := edtProxySenha_Text;
    end;
    }
    // cbxSalvarArqs.Checked      := Ini.ReadBool(   'Arquivos','Salvar'     ,false);
    // cbxPastaMensal.Checked     := Ini.ReadBool(   'Arquivos','PastaMensal',false);
    // cbxAdicionaLiteral.Checked := Ini.ReadBool(   'Arquivos','AddLiteral' ,false);
    // cbxEmissaoPathNFe.Checked  := Ini.ReadBool(   'Arquivos','EmissaoPathNFe',false);
    // cbxSalvaCCeCancelamentoPathEvento.Checked  := Ini.ReadBool(   'Arquivos','SalvarCCeCanPathEvento',false);
    // cbxSepararPorCNPJ.Checked  := Ini.ReadBool(   'Arquivos','SepararPorCNPJ',false);
    // cbxSepararPorModelo.Checked  := Ini.ReadBool(   'Arquivos','SepararPorModelo',false);
    // edtPathNFe.Text            := Ini.ReadString( 'Arquivos','PathNFe'    ,'') ;
    // edtPathCan.Text            := Ini.ReadString( 'Arquivos','PathCan'    ,'') ;
    // edtPathInu.Text            := Ini.ReadString( 'Arquivos','PathInu'    ,'') ;
    // edtPathDPEC.Text           := Ini.ReadString( 'Arquivos','PathDPEC'   ,'') ;
    // edtPathCCe.Text            := Ini.ReadString( 'Arquivos','PathCCe'   ,'') ;
    // edtPathEvento.Text         := Ini.ReadString( 'Arquivos','PathEvento','') ;

    with ACBrNFe1.Configuracoes.Arquivos do
    begin
      Salvar := Ini.ReadBool('Arquivos', 'Salvar', false);
      // cbxSalvarArqs.Checked;
      SepararPorMes := Ini.ReadBool('Arquivos', 'PastaMensal', false);
      // cbxPastaMensal.Checked;
      AdicionarLiteral := Ini.ReadBool('Arquivos', 'AddLiteral', false);
      // cbxAdicionaLiteral.Checked;
      EmissaoPathNFe := Ini.ReadBool('Arquivos', 'EmissaoPathNFe', false);
      // cbxEmissaoPathNFe.Checked;
      SalvarEvento := Ini.ReadBool('Arquivos', 'SalvarCCeCanPathEvento',
        false); // cbxSalvaCCeCancelamentoPathEvento.Checked;
      SepararPorCNPJ := Ini.ReadBool('Arquivos', 'SepararPorCNPJ', false);
      // cbxSepararPorCNPJ.Checked;
      SepararPorModelo := Ini.ReadBool('Arquivos', 'SepararPorModelo', false);
      // cbxSepararPorModelo.Checked;
      PathNFe := Ini.ReadString('Arquivos', 'PathNFe', '');
      //PathCan := Ini.ReadString('Arquivos', 'PathCan', ''); // edtPathCan.Text;
      //PathCCe := Ini.ReadString('Arquivos', 'PathCCe', ''); // edtPathCCe.Text;
      PathInu := Ini.ReadString('Arquivos', 'PathInu', ''); // edtPathInu.Text;
     // PathDPEC := Ini.ReadString('Arquivos', 'PathDPEC', '');
      // edtPathDPEC.Text;
      PathEvento := Ini.ReadString('Arquivos', 'PathEvento', '');
      // edtPathEvento.Text;
    end;

    { edtEmitCNPJ.Text       := Ini.ReadString( 'Emitente','CNPJ'       ,'') ;
      edtEmitIE.Text         := Ini.ReadString( 'Emitente','IE'         ,'') ;
      edtEmitRazao.Text      := Ini.ReadString( 'Emitente','RazaoSocial','') ;
      edtEmitFantasia.Text   := Ini.ReadString( 'Emitente','Fantasia'   ,'') ;
      edtEmitFone.Text       := Ini.ReadString( 'Emitente','Fone'       ,'') ;
      edtEmitCEP.Text        := Ini.ReadString( 'Emitente','CEP'        ,'') ;
      edtEmitLogradouro.Text := Ini.ReadString( 'Emitente','Logradouro' ,'') ;
      edtEmitNumero.Text     := Ini.ReadString( 'Emitente','Numero'     ,'') ;
      edtEmitComp.Text       := Ini.ReadString( 'Emitente','Complemento','') ;
      edtEmitBairro.Text     := Ini.ReadString( 'Emitente','Bairro'     ,'') ;
      edtEmitCodCidade.Text  := Ini.ReadString( 'Emitente','CodCidade'  ,'') ;
      edtEmitCidade.Text     :=Ini.ReadString( 'Emitente','Cidade'     ,'') ;
      edtEmitUF.Text         := Ini.ReadString( 'Emitente','UF'         ,'') ;

      edtSmtpHost.Text      := Ini.ReadString( 'Email','Host'   ,'') ;
      edtSmtpPort.Text      := Ini.ReadString( 'Email','Port'   ,'') ;
      edtSmtpUser.Text      := Ini.ReadString( 'Email','User'   ,'') ;
      edtSmtpPass.Text      := Ini.ReadString( 'Email','Pass'   ,'') ;
      edtEmailAssunto.Text  := Ini.ReadString( 'Email','Assunto','') ;
      cbEmailSSL.Checked    := Ini.ReadBool(   'Email','SSL'    ,False) ;
      StreamMemo := TMemoryStream.Create;
      Ini.ReadBinaryStream( 'Email','Mensagem',StreamMemo) ;
      mmEmailMsg.Lines.LoadFromStream(StreamMemo);
      StreamMemo.Free;
    }
    // rgTipoDanfe.ItemIndex     := Ini.ReadInteger( 'DANFE','Tipo'       ,0) ;
    // edtLogoMarca.Text         := Ini.ReadString( 'DANFE','LogoMarca'   ,'') ;
    if ACBrNFe1.DANFE <> nil then
    begin
      ACBrNFe1.DANFE.TipoDANFE :=
        StrToTpImp(Ok, inttostr(Ini.ReadInteger('DANFE', 'Tipo', 0) + 1));
      ACBrNFe1.DANFE.Logo := Ini.ReadString('DANFE', 'LogoMarca', '');
      // edtLogoMarca.Text;
    end;
  finally
    Ini.Free;
  end;

end;

procedure TNFiscais_Novo.BusqueContaPlacon;
var
  cnpj: string;
  desc2: string;
  numconta: string;
begin

  if (adoNFiscal = nil) or (adoNFiscal.RecordCount = 0) then
    exit;

  // dmadofinan.
  adoNFiscal.Sort := 'CNPJ_DEST';
  adoNFiscal.First;
  dmadofinan.AtualQuery('FORN_CLI');
  with dmadofinan.QrFornCli do
  begin
    // open;
    filtered := false;
    while (not adoNFiscal.Eof) do
    begin
      cnpj := adoNFiscal.FieldByName('CNPJ_DEST').AsString;
      Filter := 'CGC = ' + QuotedStr(trim(cnpj));
      filtered := true;
      numconta := '';
      desc2 := '';
      if RecordCount > 0 then
      begin
        numconta := FieldByName('NUMCONTA').AsString;
        desc2 := FieldByName('DESC2').AsString;
      end;
      while (not adoNFiscal.Eof) and
        (cnpj = adoNFiscal.FieldByName('CNPJ_DEST').AsString) do
      begin
        if (numconta <> '') or (desc2 <> '') then
        begin
          adoNFiscal.Edit;
          // AdoNFiscal.FieldByName('FIRMA').AsString := numconta;
          adoNFiscal.FieldByName('CREDITO').AsString := desc2;
          if (desc2 = '') then
            adoNFiscal.FieldByName('CREDITO').AsString := numconta;
          adoNFiscal.FieldByName('EMISSOR').AsString := numconta;

          adoNFiscal.Post;
        end;
        adoNFiscal.Next;
      end;

    end;

    filtered := false;
  end;

end;


end.
