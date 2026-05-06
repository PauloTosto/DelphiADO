unit fNFXML_Apoio;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Data.DB, Vcl.Grids, Vcl.DBGrids,
  Vcl.DBCtrls,
  Vcl.ExtCtrls, Vcl.Buttons, ComObj, MSXML, Xml.xmldom, Xml.XMLIntf,
  Xml.Win.msxmldom, Xml.XMLDoc, Vcl.StdCtrls, class_xml, ntableado,
  Vcl.ComCtrls,
  Vcl.DBActns, System.Actions, adodb, Vcl.ActnList, Vcl.ImgList, Vcl.ToolWin,
  funcoes_server, funcoes_edite, funcoes_conversao, //AcroPDFLib_TLB, Acrobat_TLB,
  Vcl.OleServer, Eventos_SetGet_Text, funcoes_prev, Vcl.StdActns, Clipbrd,
  metodoexposto, JSON, funcoes_uti;

type

  // exporta dados para o PGRC
  TClassExporteDados_PGRC = class(TWinControl)

  private
    oMestre, oMaterial, oAlmoxarifado, oGerencial,
      oPagamento: TAdoFiltroEspecial;

    oItensAlmoxarifado, oItensGerencial: TAdoFiltroEspecial;

  public

    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;

    procedure CarregueFiltros(aMestre, aPagamento, aMaterial, aAlmoxarifado,
      aGerencial, aItensAlmoxarifado, aItensGerencial: TAdoFiltroEspecial);

    procedure Execute;

  end;

implementation

uses u_dmadofinan;

procedure TClassExporteDados_PGRC.CarregueFiltros(aMestre, aPagamento,
  aMaterial, aAlmoxarifado, aGerencial, aItensAlmoxarifado, aItensGerencial
  : TAdoFiltroEspecial);
begin
  oMestre := aMestre;
  oPagamento := aPagamento;
  oMaterial := aMaterial;
  oAlmoxarifado := aAlmoxarifado;
  oGerencial := aGerencial;
  oItensGerencial := aItensGerencial;
  oItensAlmoxarifado := aItensAlmoxarifado;

end;

constructor TClassExporteDados_PGRC.Create(AOwner: TComponent);
begin
  inherited;

end;

destructor TClassExporteDados_PGRC.Destroy;
begin

  inherited;
end;

procedure TClassExporteDados_PGRC.Execute;

// funcão que cria mov_id e id para mov_fin,mov_pgrc e mov_apro

  function Trig_INC_PgRC(DataSet: TDataSet; nometabela: string): Boolean;
  var
    tid, tmov_id: integer;
    ClassTeste: TServerMethods1Client;
    arrayjson: TJsonArray;
    str: string;
  begin
    result := True;
    // if DataSet.State in [dsInsert] then
    // begin
    try
      tid := 1;
      tmov_id := 1;
      if (not Dmadofinan.SQLConnection1.Connected) then
        Dmadofinan.SQLConnection1.Connected := True;
      ClassTeste := TServerMethods1Client.Create
        (Dmadofinan.SQLConnection1.DBXConnection);
      str := 'Select MAX(ID),MAX(MOV_ID)  from ' + nometabela;
      arrayjson := ClassTeste.PesquisaNomes(Dmadofinan.UD_SERVER +
        Dmadofinan.path_escritor, str, '');
      if (arrayjson.Size > 0) then
      begin
        tid := StrtoInt(arrayjson.Get(0).value) + 1;
        tmov_id := StrtoInt(arrayjson.Get(1).value) + 1;
      end;
      if tmov_id <> 0 then
        with DataSet do
          FieldbyName('MOV_ID').AsInteger := tmov_id;
      if tid <> 0 then
        with DataSet do
          FieldbyName('ID').AsInteger := tid;
    except
      result := false;
    end;
    // end;

  end;
  function Crie_Id(DataSet: TDataSet; nometabela: string): integer;
  var
    tid, tmov_id: integer;
    ClassTeste: TServerMethods1Client;
    arrayjson: TJsonArray;
    str: string;
  begin
    result := 1;
    try
      if (not Dmadofinan.SQLConnection1.Connected) then
        Dmadofinan.SQLConnection1.Connected := True;
      ClassTeste := TServerMethods1Client.Create
        (Dmadofinan.SQLConnection1.DBXConnection);
      str := 'Select MAX(ID)  from ' + nometabela;
      arrayjson := ClassTeste.PesquisaNomes(Dmadofinan.UD_SERVER +
        Dmadofinan.path_escritor, str, '');
      if (arrayjson.Size > 0) then
      begin
        try
          if (arrayjson.Get(0).value <> '') then
            result := StrtoInt(arrayjson.Get(0).value) + 1;
        except
        end;
      end;

    except

    end;
  end;

  function RateieValores_Material_para_Outros(id_mestre: integer;
    valornota, desconto: double): Boolean;
  var
    BMark_mat, BMark_IAlmox, BMark_IGerencial: TBytes;
    tfilter_mat, tfilter_IAlmox, tfilter_IGerencial: string;
    filtered_mat, filtered_IAlmox, filtered_IGerencial: Boolean;
    valoritens: double;
    valor, resto: double;
    quant, maior: double;
    bMarkPivo: TBytes;
    tipoarq: string;
    obeforepost: TDataSetNotifyEvent;

  begin
    tfilter_mat := oMaterial.oTable.Filter;
    filtered_mat := oMaterial.oTable.filtered;
    BMark_mat := oMaterial.oTable.GetBookmark;

    oMaterial.oTable.DisableControls;
    ///
    tfilter_IAlmox := oItensAlmoxarifado.oTable.Filter;
    filtered_IAlmox := oItensAlmoxarifado.oTable.filtered;
    BMark_IAlmox := oItensAlmoxarifado.oTable.GetBookmark;
    oItensAlmoxarifado.oTable.DisableControls;

    tfilter_IGerencial := oItensGerencial.oTable.Filter;
    filtered_IGerencial := oItensGerencial.oTable.filtered;
    BMark_IGerencial := oItensGerencial.oTable.GetBookmark;
    oItensGerencial.oTable.DisableControls;

    // rotina..coloca valores descontados
    oMaterial.oTable.filtered := false;
    oMaterial.oTable.Filter := 'MOV_ID_ORIG = ' + inttostr(id_mestre);
    oMaterial.oTable.filtered := True;

    // if (oMaterial.oTable.

    valoritens := 0;
    oMaterial.oTable.First;
    while not oMaterial.oTable.eof do
    begin
      valoritens := valoritens + oMaterial.oTable.FieldbyName('VALOR').asFloat;
      oMaterial.oTable.next;
    end;

    if (valoritens <> valornota) then
    begin
      obeforepost := oMaterial.oTable.BeforePost;
      oMaterial.oTable.BeforePost := nil;

      maior := 0;
      tipoarq := '';
      bMarkPivo := nil;
      resto := valornota;
      // valor := valornota + desconto;

      oMaterial.oTable.First;
      while not oMaterial.oTable.eof do
      begin
        oMaterial.oTable.Edit;
        oMaterial.oTable.FieldbyName('VALOR').asFloat :=
          ptRound((oMaterial.oTable.FieldbyName('VALOR').asFloat / valoritens) *
          valornota, 2);
        if oMaterial.oTable.FieldbyName('VALOR').asFloat > maior then
        begin
          maior := oMaterial.oTable.FieldbyName('VALOR').asFloat;
          bMarkPivo := oMaterial.oTable.GetBookmark;
        end;
        resto := resto - oMaterial.oTable.FieldbyName('VALOR').asFloat;
        oMaterial.oTable.Post;
        oMaterial.oTable.next;
      end;
      if (resto <> 0) and (bMarkPivo <> nil) then
      begin
        oMaterial.oTable.GotoBookmark(bMarkPivo);
        oMaterial.oTable.Edit;
        oMaterial.oTable.FieldbyName('VALOR').asFloat :=
          oMaterial.oTable.FieldbyName('VALOR').asFloat + resto;
        oMaterial.oTable.Post;
      end;
      oMaterial.oTable.BeforePost := obeforepost;
    end;

    // rotina..............
    oMaterial.oTable.First;
    oMaterial.oTable.filtered := false;
    oMaterial.oTable.Filter := 'MOV_ID_ORIG = ' + inttostr(id_mestre);
    oMaterial.oTable.filtered := True;
    while not oMaterial.oTable.eof do
    begin
      valor := oMaterial.oTable.FieldbyName('VALOR').asFloat;
      // valorForn :=  oMaterial.oTable.FieldbyName('VALOR').asFloat +
      // oMaterial.oTable.FieldbyName('VALOR').asFloat
      if (oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat <> 0) then
        quant := oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat
      else
        quant := oMaterial.oTable.FieldbyName('QUANT').asFloat;
      maior := 0;
      tipoarq := '';
      bMarkPivo := nil;
      resto := valor;
      oItensAlmoxarifado.oTable.filtered := false;
      oItensAlmoxarifado.oTable.Filter := 'MAT_ID = ' +
        inttostr(oMaterial.oTable.FieldbyName('ID').AsInteger);
      oItensAlmoxarifado.oTable.filtered := True;
      while not(oItensAlmoxarifado.oTable.eof) do
      begin
        oItensAlmoxarifado.oTable.Edit;
        oItensAlmoxarifado.oTable.FieldbyName('VALOR').asFloat :=
          ptRound(valor * (oItensAlmoxarifado.oTable.FieldbyName('QUANT')
          .asFloat / quant), 2);
        oItensAlmoxarifado.oTable.Post;
        if (oItensAlmoxarifado.oTable.FieldbyName('VALOR').asFloat > maior) then
        begin
          maior := oItensAlmoxarifado.oTable.FieldbyName('VALOR').asFloat;
          tipoarq := 'ALMOX';
          bMarkPivo := oItensAlmoxarifado.oTable.GetBookmark;
        end;
        resto := resto - oItensAlmoxarifado.oTable.FieldbyName('VALOR').asFloat;
        oItensAlmoxarifado.oTable.next;
      end;
      oItensGerencial.oTable.filtered := false;
      oItensGerencial.oTable.Filter := 'MAT_ID = ' +
        inttostr(oMaterial.oTable.FieldbyName('ID').AsInteger);
      oItensGerencial.oTable.filtered := True;
      while not(oItensGerencial.oTable.eof) do
      begin
        oItensGerencial.oTable.Edit;
        oItensGerencial.oTable.FieldbyName('VALOR').asFloat :=
          ptRound(valor * (oItensGerencial.oTable.FieldbyName('QUANT').asFloat /
          quant), 2);
        oItensGerencial.oTable.Post;
        if (oItensGerencial.oTable.FieldbyName('VALOR').asFloat > maior) then
        begin
          maior := oItensGerencial.oTable.FieldbyName('VALOR').asFloat;
          tipoarq := 'GERENCIAL';
          bMarkPivo := oItensGerencial.oTable.GetBookmark;
        end;
        resto := resto - oItensGerencial.oTable.FieldbyName('VALOR').asFloat;
        oItensGerencial.oTable.next;
      end;
      if (resto <> 0.0) and (bMarkPivo <> nil) then
      begin
        if tipoarq = 'GERENCIAL' then
        begin
          oItensGerencial.oTable.GotoBookmark(bMarkPivo);
          oItensGerencial.oTable.Edit;
          oItensGerencial.oTable.FieldbyName('VALOR').asFloat :=
            oItensGerencial.oTable.FieldbyName('VALOR').asFloat + resto;
          oItensGerencial.oTable.Post;
        end
        else
        begin
          oItensAlmoxarifado.oTable.GotoBookmark(bMarkPivo);
          oItensAlmoxarifado.oTable.Edit;
          oItensAlmoxarifado.oTable.FieldbyName('VALOR').asFloat :=
            oItensAlmoxarifado.oTable.FieldbyName('VALOR').asFloat + resto;
          oItensAlmoxarifado.oTable.Post;
        end;
      end;
      oMaterial.oTable.next;
    end;

    oMaterial.oTable.Filter := tfilter_mat;
    oMaterial.oTable.filtered := filtered_mat;
    oMaterial.oTable.GotoBookmark(BMark_mat);
    oMaterial.oTable.EnableControls;

    oItensAlmoxarifado.oTable.Filter := tfilter_IAlmox;
    oItensAlmoxarifado.oTable.filtered := filtered_IAlmox;
    oItensAlmoxarifado.oTable.GotoBookmark(BMark_IAlmox);
    oItensAlmoxarifado.oTable.EnableControls;

    oItensGerencial.oTable.Filter := tfilter_IGerencial;
    oItensGerencial.oTable.filtered := filtered_IGerencial;
    oItensGerencial.oTable.GotoBookmark(BMark_IGerencial);
    oItensGerencial.oTable.EnableControls;

  end;
  function retirezerosfinais(tcampo: string): string;
  begin
    result := tcampo;
    if copy(tcampo, length(tcampo) - 2) = '000' then
      result := copy(tcampo, 1, length(tcampo) - 3)
    else if copy(tcampo, length(tcampo) - 1) = '00' then
      result := copy(tcampo, 1, length(tcampo) - 2)
    else if copy(tcampo, length(tcampo)) = '0' then
      result := copy(tcampo, 1, length(tcampo) - 1);
  end;

  function Arme_Almoxarifado(oQrMov_PgRc: TDataSet): TAdoDataset;
  var

    BMark_Almox, BMark_IAlmox: TBytes;
    tfilter_Almox, tfilter_IAlmox: string;
    filtered_IAlmox, filtered_Almox: Boolean;

  begin
    result := TAdoDataset.Create(self);
    result := DevolveQuery('Select * from movest where id = null',
      Dmadofinan.path_escritor, '', result);
    // SELECT  id, data, cod, tipo, quant, punit, deposito, forn, setor, gleba, quadra,
    // valor, doc, datac, tipo2, codser, tipo_cat, prod, num_mod, centro, obs, mov_id,
    // quant_pa, quant_fr, vlr_pa, vlr_fr, muda_int, numero
    {
      data
      datac
      cod
      tipo = 'E'
      tipo2 = ''
      quant
      valor
      forn -> EMISSOR (NUMCONTA)
      DEPOSITO
      DOC = NF
      MOV_ID - > ref mov_pgrc
      NUMERO - antigo gerado
    }
    oAlmoxarifado.oTable.DisableControls;
    BMark_Almox := oAlmoxarifado.oTable.GetBookmark;

    tfilter_IAlmox := oItensAlmoxarifado.oTable.Filter;
    filtered_IAlmox := oItensAlmoxarifado.oTable.filtered;
    BMark_IAlmox := oItensAlmoxarifado.oTable.GetBookmark;
    oItensAlmoxarifado.oTable.DisableControls;

    with oAlmoxarifado.oTable do
    begin
      // para cada entrada de almoxarifado = 1 record
      First;
      while not eof do
      begin
        oItensAlmoxarifado.oTable.filtered := false;
        oItensAlmoxarifado.oTable.Filter := 'MOV_ID = ' +
          FieldbyName('ID').asString;
        oItensAlmoxarifado.oTable.filtered := True;
        if (oItensAlmoxarifado.oTable.ReCordCount > 0) then
        begin
          oItensAlmoxarifado.oTable.First;
          while (not oItensAlmoxarifado.oTable.eof) do
          begin
            result.Insert;
            result.FieldbyName('DATA').AsDateTime :=
              oQrMov_PgRc.FieldbyName('DATA').AsDateTime;
            result.FieldbyName('DATAC').AsDateTime := result.FieldbyName('DATA')
              .AsDateTime;
            result.FieldbyName('TIPO').asString := 'E';
            result.FieldbyName('TIPO2').asString := '';
            result.FieldbyName('DEPOSITO').asString :=
              oAlmoxarifado.oTable.FieldbyName('DEPOSITO').asString;
            result.FieldbyName('DOC').asString :=
              oQrMov_PgRc.FieldbyName('DOC_FISC').asString;
            result.FieldbyName('MOV_ID').AsInteger :=
              oQrMov_PgRc.FieldbyName('ID').AsInteger;
            result.FieldbyName('FORN').asString :=
              oQrMov_PgRc.FieldbyName('EMISSOR').asString;

            // codigo do material, quant, valor
            result.FieldbyName('COD').asString :=
              oItensAlmoxarifado.oTable.FieldbyName('CODMAT').asString;
            result.FieldbyName('QUANT').asFloat :=
              oItensAlmoxarifado.oTable.FieldbyName('QUANT').asFloat;
            result.FieldbyName('VALOR').asFloat :=
              oItensAlmoxarifado.oTable.FieldbyName('VALOR').asFloat;

            result.Post;
            oItensAlmoxarifado.oTable.next;
          end;
        end;
        next;
      end;
    end;

    oItensAlmoxarifado.oTable.Filter := tfilter_IAlmox;
    oItensAlmoxarifado.oTable.filtered := filtered_IAlmox;
    oItensAlmoxarifado.oTable.GotoBookmark(BMark_IAlmox);
    oItensAlmoxarifado.oTable.EnableControls;

    oAlmoxarifado.oTable.GotoBookmark(BMark_Almox);
    oAlmoxarifado.oTable.EnableControls;

  end;
  function Arme_Gerencial(oQrMov_PgRc: TDataSet): TAdoDataset;
  var

    BMark_Gerencial, BMark_IGerencial: TBytes;
    tfilter_Gerencial, tfilter_IGerencial, tsort: string;
    filtered_IGerencial, filtered_Gerencial: Boolean;
    // primeiravez, Inserte: Boolean;
    tcampo, thistorico: string;
    valor: double;
    virgula: string;
  begin
    result := TAdoDataset.Create(self);
    result := DevolveQuery('Select * from ctacentr where id = null',
      Dmadofinan.path_escritor, '', result);

    // SELECT id, data, doc, setor, gleba, num_mod, codser, perc, valor, tipomov, quant, codmat,
    // mov_id, quadra, dbcr, historico, icodser, muda_int
    {
      data
      setor
      gleba
      quadra
      num_mod
      codser
      icodser -> importante
      DBCR = 'D'
      VALOR
      tipomov
    }

    oGerencial.oTable.DisableControls;
    BMark_Gerencial := oGerencial.oTable.GetBookmark;

    tfilter_IGerencial := oItensGerencial.oTable.Filter;
    filtered_IGerencial := oItensGerencial.oTable.filtered;
    tsort := oItensGerencial.oTable.Sort;
    BMark_IGerencial := oItensGerencial.oTable.GetBookmark;
    oItensGerencial.oTable.DisableControls;

    with oGerencial.oTable do
    begin
      First;
      while not eof do
      begin

        oItensGerencial.oTable.filtered := false;
        oItensGerencial.oTable.Filter := '(MOV_ID = ' + FieldbyName('ID')
          .asString + ')' + ' AND ' + '(CODMAT <> '''' )';
        oItensGerencial.oTable.filtered := True;

        if (oItensGerencial.oTable.ReCordCount > 0) then
        begin
          oItensGerencial.oTable.First;
          while (not oItensGerencial.oTable.eof) do
          begin
            result.Insert;
            result.FieldbyName('DATA').AsDateTime :=
              oQrMov_PgRc.FieldbyName('DATA').AsDateTime;
            result.FieldbyName('DBCR').asString := 'D';

            result.FieldbyName('DOC').asString :=
              oQrMov_PgRc.FieldbyName('DOC_FISC').asString;
            result.FieldbyName('MOV_ID').AsInteger :=
              oQrMov_PgRc.FieldbyName('ID').AsInteger;
            // result.FieldbyName('FORN').asString :=
            // oQrMov_PgRc.FieldbyName('EMISSOR').asString;

            result.FieldbyName('CODSER').asString :=
              oGerencial.oTable.FieldbyName('CODSER').asString;
            result.FieldbyName('NUM_MOD').asString :=
              oGerencial.oTable.FieldbyName('NUM_MOD').asString;
            result.FieldbyName('SETOR').asString :=
              oGerencial.oTable.FieldbyName('SETOR').asString;
            result.FieldbyName('GLEBA').asString :=
              oGerencial.oTable.FieldbyName('GLEBA').asString;
            result.FieldbyName('QUADRA').asString :=
              oGerencial.oTable.FieldbyName('QUADRA').asString;
            // codigo do material, quant, valor

            result.FieldbyName('CODMAT').asString :=
              oItensGerencial.oTable.FieldbyName('CODMAT').asString;
            result.FieldbyName('QUANT').asFloat :=
              oItensGerencial.oTable.FieldbyName('QUANT').asFloat;
            result.FieldbyName('VALOR').asFloat :=
              oItensGerencial.oTable.FieldbyName('VALOR').asFloat;
            result.FieldbyName('ICODSER').AsInteger :=
              ICodser_ClassMat(ESTOQUE_TPMAT(result.FieldbyName('CODMAT')
              .asString));
            if result.FieldbyName('ICODSER').AsInteger = 0 then
              result.FieldbyName('ICODSER').asFloat :=
                oGerencial.oTable.FieldbyName('ICODSER').asFloat;

            result.FieldbyName('HISTORICO').asString := 'PG ' +
              result.FieldbyName('QUANT').asString + ' ' +
              EstoqueDesc_Unid(result.FieldbyName('CODMAT').asString);

            result.Post;
            oItensGerencial.oTable.next;

          end;
        end;
        oItensGerencial.oTable.filtered := false;
        oItensGerencial.oTable.Filter := '(MOV_ID = ' + FieldbyName('ID')
          .asString + ') ' + ' AND ' + '(CODMAT = '''' )';
        oItensGerencial.oTable.filtered := True;
        oItensGerencial.oTable.Sort := 'VALOR';

        if (oItensGerencial.oTable.ReCordCount > 0) then
        begin
          valor := 0;
          thistorico := '';
          virgula := ' ';
          result.Insert;
          result.FieldbyName('DATA').AsDateTime :=
            oQrMov_PgRc.FieldbyName('DATA').AsDateTime;
          result.FieldbyName('DBCR').asString := 'D';

          result.FieldbyName('DOC').asString :=
            oQrMov_PgRc.FieldbyName('DOC_FISC').asString;
          result.FieldbyName('MOV_ID').AsInteger :=
            oQrMov_PgRc.FieldbyName('ID').AsInteger;
          result.FieldbyName('ICODSER').asFloat := oGerencial.oTable.FieldbyName
            ('ICODSER').asFloat;
          result.FieldbyName('CODSER').asString := oGerencial.oTable.FieldbyName
            ('CODSER').asString;
          result.FieldbyName('NUM_MOD').asString :=
            oGerencial.oTable.FieldbyName('NUM_MOD').asString;
          result.FieldbyName('SETOR').asString := oGerencial.oTable.FieldbyName
            ('SETOR').asString;
          result.FieldbyName('GLEBA').asString := oGerencial.oTable.FieldbyName
            ('GLEBA').asString;
          result.FieldbyName('QUADRA').asString := oGerencial.oTable.FieldbyName
            ('QUADRA').asString;

          oItensGerencial.oTable.First;

          while (not oItensGerencial.oTable.eof) do
          begin
            valor := valor + oItensGerencial.oTable.FieldbyName
              ('VALOR').asFloat;
            tcampo := oItensGerencial.oTable.FieldbyName('QUANT').asString + ' '
              + Palavras(oItensGerencial.oTable.FieldbyName('HISTORICO')
              .asString, 2) + ' (' +
              trim(oItensGerencial.oTable.FieldbyName('UNID').asString) + ')';
            if (thistorico <> '') then
              virgula := ','
            else
              thistorico := 'PG ';
            thistorico := thistorico + virgula + tcampo;

            oItensGerencial.oTable.next;
          end;

          result.FieldbyName('VALOR').asFloat := valor;
          result.FieldbyName('HISTORICO').asString := thistorico;
          result.Post;

        end;

        next;
      end;
    end;

    oItensGerencial.oTable.Filter := tfilter_IGerencial;
    oItensGerencial.oTable.filtered := filtered_IGerencial;
    oItensGerencial.oTable.GotoBookmark(BMark_IGerencial);
    oItensGerencial.oTable.EnableControls;
    oItensGerencial.oTable.Sort := tsort;
    oGerencial.oTable.GotoBookmark(BMark_Gerencial);
    oGerencial.oTable.EnableControls;

  end;
  function Grave_tabela_NCM(id_mestre: string): Boolean;
  var
    QrNCM: TAdoDataset;
    id: integer;
    jaexiste: Boolean;
  begin
    oMaterial.oTable.DisableControls;
    oMaterial.oTable.filtered := false;
    oMaterial.oTable.Filter := '(MOV_ID_ORIG = ' + id_mestre +
      ') AND (CODMAT <> '''')';
    oMaterial.oTable.filtered := True;

    if (oMaterial.oTable.ReCordCount > 0) then
    begin
      Dmadofinan.AtualQuery('CADEST');
      QrNCM := TAdoDataset.Create(self);
      QrNCM := DevolveQuery('SELECT * FROM NF_CADEST WHERE id = null',
        Dmadofinan.path_escritor, '', QrNCM);
      id := Crie_Id(QrNCM, 'NF_CADEST');

      oMaterial.oTable.First;
      while not oMaterial.oTable.eof do
      begin
        Dmadofinan.QrCadMat.filtered := false;
        Dmadofinan.QrCadMat.Filter := 'COD = ' +
          QuotedStr(oMaterial.oTable.FieldbyName('CODMAT').asString);
        Dmadofinan.QrCadMat.filtered := True;
        if (Dmadofinan.QrCadMat.ReCordCount = 0) then
        begin
          ShowMEssage('CODIGO:' + oMaterial.oTable.FieldbyName('CODMAT')
            .asString + ' Fora do CAdest????');
          oMaterial.oTable.next;
          Continue;
        end;
        QrNCM.filtered := false;
        QrNCM.Filter := 'CADEST_ID = ' + Dmadofinan.QrCadMat.FieldbyName
          ('ID').asString;
        QrNCM.filtered := True;
        jaexiste := false;
        if (QrNCM.ReCordCount > 0) then
        begin
          // ID_NCM  caso já exista uma relação verifica se é a mesma  ou seja se

          while (not QrNCM.eof) do
          begin
            if (QrNCM.FieldbyName('ID_NCM')
              .asString = oMaterial.oTable.FieldbyName('NCM').asString) and
              (QrNCM.FieldbyName('UNID_NCM')
              .asString = oMaterial.oTable.FieldbyName('UNID').asString) then
            begin
              jaexiste := True;
              QrNCM.Edit;
              QrNCM.FieldbyName('OCORRE').AsInteger :=
                QrNCM.FieldbyName('OCORRE').AsInteger + 1;
              GraveRegistro(QrNCM, Dmadofinan.path_escritor, 'NF_CADEST');
              QrNCM.Post;
            end;
            QrNCM.next;
          end;
        end;

        if not jaexiste then
        begin // se não houver nenhum codigo NCM ligado faça a inserção dessa relação
          QrNCM.Insert;
          QrNCM.FieldbyName('ID').AsInteger := id;
          QrNCM.FieldbyName('CADEST_ID').AsInteger :=
            Dmadofinan.QrCadMat.FieldbyName('ID').AsInteger;
          QrNCM.FieldbyName('ID_NCM').asString :=
            oMaterial.oTable.FieldbyName('NCM').asString;
          QrNCM.FieldbyName('OCORRE').AsInteger := 1;
          QrNCM.FieldbyName('UNID_NCM').asString :=
            oMaterial.oTable.FieldbyName('UNID').asString;
          QrNCM.FieldbyName('UNID_CAD').asString :=
            Dmadofinan.QrCadMat.FieldbyName('UNID').asString;
          if (oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat <> 0.0) and
            (oMaterial.oTable.FieldbyName('QUANT').asFloat <> 0.0) then
            QrNCM.FieldbyName('RELACAO').asFloat :=
              ptRound(oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat /
              oMaterial.oTable.FieldbyName('QUANT').asFloat, 4);

          QrNCM.Post;
          InsereRegistroComID(QrNCM, Dmadofinan.path_escritor,
            'NF_CADEST', 0, nil);
          INC(id, 1);
        end;
        // se existe um código correspondente cheque se o codigo NCM é o mesmo
        oMaterial.oTable.next;
      end;

    end;

  end;

var
  tliteral, temissor: string;
  id_mestre, id: integer;
  qrMov_pgrc, QrMov_fin, Qr_aprop, Qrmovest, QrCtacentr, QrENF: TAdoDataset;
  // qrNCM :TAdoDataSet;
  { TClassExporteDados_PGRC }
  beforedelete: TDataSetNotifyEvent;
begin
  //
  // Verifica primeiro se os dados do oMestre estão consistentes
  if oMestre.oTable.FieldbyName('CREDITO').asString = '' then
  begin
    ShowMEssage('Falta Preencher o Crédito');
    exit;
  end;

  try

    qrMov_pgrc := TAdoDataset.Create(self);
    QrMov_fin := TAdoDataset.Create(self);

    qrMov_pgrc := DevolveQuery('Select * from mov_Pgrc where id = null',
      Dmadofinan.path_escritor, '', qrMov_pgrc);
    // SELECT id, data, valor, debito, credito, tipo, tp_fin, doc,
    // hist, tipo_doc, forn, venc, doc_dupl, nhist, doc_fisc, emissor, data_emi, obs,
    // mov_id, outro_id, serienf, basecalc, isento, outros, icms, livro, codigof, muda_int
    with oMestre.oTable do
    begin
      qrMov_pgrc.Insert;
      qrMov_pgrc.FieldbyName('DATA').AsDateTime := FieldbyName('DATA')
        .AsDateTime;
      qrMov_pgrc.FieldbyName('DATA_EMI').AsDateTime := FieldbyName('DATA_EMI')
        .AsDateTime;
      qrMov_pgrc.FieldbyName('VALOR').asFloat := FieldbyName('VALOR').asFloat;
      qrMov_pgrc.FieldbyName('EMISSOR').asString :=
        Ache_Emissor(FieldbyName('CREDITO').asString);
      qrMov_pgrc.FieldbyName('CREDITO').asString :=
        FieldbyName('CREDITO').asString;
      qrMov_pgrc.FieldbyName('TIPO').asString := 'P';
      qrMov_pgrc.FieldbyName('TP_FIN').AsBoolean := false;
      qrMov_pgrc.FieldbyName('DOC').asString := FieldbyName('DOC').asString;
      // n.NF
      qrMov_pgrc.FieldbyName('DOC_FISC').asString := FieldbyName('DOC_FISC')
        .asString; // n.NF + n.serie
      qrMov_pgrc.FieldbyName('FORN').asString := FieldbyName('FORN').asString;
      Trig_INC_PgRC(qrMov_pgrc, 'MOV_PGRC.DBF');
      qrMov_pgrc.Post;
    end;

    // verificar como vai ser o rateio do desconto
    RateieValores_Material_para_Outros(oMestre.oTable.FieldbyName('ID')
      .AsInteger, oMestre.oTable.FieldbyName('VALOR').asFloat,
      oMestre.oTable.FieldbyName('DESCONTO').asFloat);

    QrMov_fin := DevolveQuery('Select * from mov_fin where id = null',
      Dmadofinan.path_escritor, '', QrMov_fin);
    // select id, data, valor, debito, credito, tipo, tp_fin, tp_ok, doc,
    // mov_id, outro_id, serienf, basecalc, isento, outros, icms, livro, codigof,muda_int

    try
      with oMestre.oTable do
      begin

        oPagamento.oTable.First;
        while not oPagamento.oTable.eof do
        begin
          QrMov_fin.Insert;
          // rever a DATA
          QrMov_fin.FieldbyName('DATA').AsDateTime :=
            oPagamento.oTable.FieldbyName('DATA').AsDateTime;

          QrMov_fin.FieldbyName('VENC').AsDateTime :=
            QrMov_fin.FieldbyName('DATA').AsDateTime;

          QrMov_fin.FieldbyName('DATA_EMI').AsDateTime :=
            FieldbyName('DATA_EMI').AsDateTime;

          QrMov_fin.FieldbyName('VALOR').asFloat :=
            oPagamento.oTable.FieldbyName('VALOR').asFloat;
          QrMov_fin.FieldbyName('TP_FIN').AsBoolean := True;
          QrMov_fin.FieldbyName('TIPO').asString := 'P';
          if QrMov_fin.FieldbyName('HIST').asString = '' then
            QrMov_fin.FieldbyName('HIST').asString := 'PAGAM ' + 'NF ' +
              FieldbyName('DOC_FISC').asString;
          QrMov_fin.FieldbyName('DEBITO').asString :=
            FieldbyName('CREDITO').asString;
          QrMov_fin.FieldbyName('DOC_FISC').asString :=
            FieldbyName('DOC_FISC').asString;
          QrMov_fin.FieldbyName('EMISSOR').asString :=
            FieldbyName('EMISSOR').asString;

          QrMov_fin.FieldbyName('OUTRO_ID').AsInteger :=
            oMestre.oTable.FieldbyName('MOV_ID').AsInteger;

          QrMov_fin.FieldbyName('FORN').asString :=
            oPagamento.oTable.FieldbyName('FORN').asString;

          QrMov_fin.FieldbyName('CREDITO').asString :=
            oPagamento.oTable.FieldbyName('CREDITO').asString;;
          QrMov_fin.Post;
          oPagamento.oTable.next;
        end;
      end;
    except
      ShowMEssage('Erro ao Preparar a Pagar');
      raise;
    end;

    try
      Qrmovest := Arme_Almoxarifado(qrMov_pgrc);
    except
      ShowMEssage('Erro ao Preparar Almoxarifado');
      raise;
    end;

    try
      QrCtacentr := Arme_Gerencial(qrMov_pgrc);
    except
      ShowMEssage('Erro ao Preparar Gerencial');
      raise;
    end;

  except
    ShowMEssage('Gravação não foi realizada');
    exit;
  end;
  // começa gravação
  try
    try
      qrMov_pgrc.Edit;
      Trig_INC_PgRC(qrMov_pgrc, 'MOV_PGRC');
      qrMov_pgrc.Post;
      InsereRegistroComID(qrMov_pgrc, Dmadofinan.path_escritor,
        'MOV_PGRC', 0, nil);
    except
      ShowMEssage('Erro ao gravar MOV_PGRC');
      raise;
    end;
    try
      QrMov_fin.First;
      while not QrMov_fin.eof do
      begin
        QrMov_fin.Edit;
        Trig_INC_PgRC(QrMov_fin, 'MOV_FIN.DBF');
        QrMov_fin.FieldbyName('OUTRO_ID').AsInteger :=
          qrMov_pgrc.FieldbyName('MOV_ID').AsInteger;
        QrMov_fin.Post;
        InsereRegistroComID(QrMov_fin, Dmadofinan.path_escritor,
          'MOV_FIN', 0, nil);
        QrMov_fin.next;
      end;
    except
      ShowMEssage('Erro ao gravar MOV_FIN');
      raise;
    end;
    try
      QrCtacentr.First;
      id := Crie_Id(QrCtacentr, 'CTACENTR');
      while not QrCtacentr.eof do
      begin
        QrCtacentr.Edit;
        QrCtacentr.FieldbyName('ID').AsInteger := id;
        QrCtacentr.FieldbyName('MOV_ID').AsInteger :=
          qrMov_pgrc.FieldbyName('MOV_ID').AsInteger;
        INC(id, 1);
        QrCtacentr.Post;
        InsereRegistroComID(QrCtacentr, Dmadofinan.path_escritor,
          'CTACENTR', 0, nil);
        QrCtacentr.next;
      end;
    except
      ShowMEssage('Erro ao gravar CTACENTR');
      raise;
    end;
    try
      Qrmovest.First;
      id := Crie_Id(Qrmovest, 'MOVEST');
      while not Qrmovest.eof do
      begin
        Qrmovest.Edit;
        Qrmovest.FieldbyName('ID').AsInteger := id;
        Qrmovest.FieldbyName('MOV_ID').AsInteger :=
          qrMov_pgrc.FieldbyName('MOV_ID').AsInteger;
        INC(id, 1);
        Qrmovest.Post;
        InsereRegistroComID(Qrmovest, Dmadofinan.path_escritor,
          'MOVEST', 0, nil);
        Qrmovest.next;
      end;
    except
      ShowMEssage('Erro ao gravar MOVEST');
      raise;
    end;

    try
      QrENF := TAdoDataset.Create(self);
      QrENF := DevolveQuery('SELECT * FROM NF_REFER where id = null',
        Dmadofinan.path_escritor, '', QrENF);
      QrENF.Insert;
      QrENF.FieldbyName('ID').AsInteger := Crie_Id(QrENF, 'NF_REFER');
      QrENF.FieldbyName('ID_ENF').asString := oMestre.oTable.FieldbyName
        ('ID_ENF').asString;
      QrENF.FieldbyName('SERIE').asString := oMestre.oTable.FieldbyName
        ('VERSAO').asString;
      QrENF.FieldbyName('MOV_ID').AsInteger := qrMov_pgrc.FieldbyName('MOV_ID')
        .AsInteger;
      QrENF.Post;
      InsereRegistroComID(QrENF, Dmadofinan.path_escritor, 'NF_REFER', 0, nil);
    except
      ShowMEssage('Erro ao gravar NF_REFER');
      raise;
    end;

  except
    ShowMEssage
      ('Problemas ao Gravar! Exclua o que foi ainda Gravado no PG_RC!');
    exit;
  end;

  Grave_tabela_NCM(oMestre.oTable.FieldbyName('ID').asString);

  oPagamento.oTable.filtered := false;
  oPagamento.oTable.Filter := 'MOV_ID = ' + oMestre.oTable.FieldbyName
    ('ID').asString;
  oPagamento.oTable.filtered := True;

  oMaterial.oTable.filtered := false;
  oMaterial.oTable.Filter := 'MOV_ID = ' + oMestre.oTable.FieldbyName
    ('ID').asString;
  oMaterial.oTable.filtered := True;
  oMaterial.oTable.First;

  oGerencial.oTable.filtered := false;
  oGerencial.oTable.Filter := 'NF_ID = ' + oMestre.oTable.FieldbyName
    ('ID').asString;
  oGerencial.oTable.filtered := True;
  oGerencial.oTable.First;

  oAlmoxarifado.oTable.filtered := false;
  oAlmoxarifado.oTable.Filter := 'NF_ID = ' + oMestre.oTable.FieldbyName
    ('ID').asString;
  oAlmoxarifado.oTable.filtered := True;
  oAlmoxarifado.oTable.First;

  beforedelete := oMaterial.oTable.beforedelete;
  oMaterial.oTable.beforedelete := nil;
  oMaterial.oTable.First;
  while not oMaterial.oTable.eof do
    oMaterial.oTable.Delete;
  oMaterial.oTable.beforedelete := beforedelete;

  beforedelete := oGerencial.oTable.beforedelete;
  oGerencial.oTable.beforedelete := nil;
  if (oGerencial.oTable.ReCordCount > 0) then
  begin
    oGerencial.oTable.First;
    while not oGerencial.oTable.eof do
      oGerencial.oTable.Delete;
  end;
  oGerencial.oTable.beforedelete := beforedelete;

  beforedelete := oAlmoxarifado.oTable.beforedelete;
  oAlmoxarifado.oTable.beforedelete := nil;
  if (oAlmoxarifado.oTable.ReCordCount > 0) then
  begin
    oAlmoxarifado.oTable.First;
    while not oAlmoxarifado.oTable.eof do
      oAlmoxarifado.oTable.Delete;
  end;
  oAlmoxarifado.oTable.beforedelete := beforedelete;

  oMestre.oTable.Delete;

  if (oMestre.oTable.ReCordCount = 0) then
  begin     //gerenc
    oItensGerencial.oTable.filtered := false;
    beforedelete := oItensGerencial.oTable.beforedelete;
    oItensGerencial.oTable.beforedelete := nil;
    oItensGerencial.oTable.First;
    if (oItensGerencial.oTable.ReCordCount > 0) then
    begin

      while not oItensGerencial.oTable.eof do
        oItensGerencial.oTable.Delete;
    end;
    oItensGerencial.oTable.beforedelete := beforedelete;
         ///Almox
    beforedelete := oItensAlmoxarifado.oTable.beforedelete;
    oItensAlmoxarifado.oTable.filtered := false;
    oItensAlmoxarifado.oTable.beforedelete := nil;
    if (oItensAlmoxarifado.oTable.ReCordCount > 0) then
    begin
      oItensAlmoxarifado.oTable.First;
      while not oItensAlmoxarifado.oTable.eof do
        oItensAlmoxarifado.oTable.Delete;
    end;
    oItensAlmoxarifado.oTable.beforedelete := beforedelete;

  end;

  ShowMEssage('Sucesso Gravação');




  // DevolveQuery('Select * from ctacentr where id = null',
  // Dmadofinan.path_escritor, '', QrCtacentr);
  // SELECT id, data, doc, setor, gleba, num_mod, codser, perc, valor, tipomov, quant, codmat,
  // mov_id, quadra, dbcr, historico, icodser, muda_int
  {
    data
    setor
    gleba
    quadra
    num_mod
    codser
    icodser -> importante
    DBCR = 'D'
    VALOR
    tipomov
  }

  { id_mestre := oMestre.oTable.FieldbyName('ID').AsInteger;
    tliteral := 'Credito:' + oMestre.oTable.FieldbyName('CREDITO').asString +
    Chr(13) + Chr(10);
    tliteral := tliteral + 'Valor:' + oMestre.oTable.FieldbyName('VALOR').asString
    + Chr(13) + Chr(10);

    { tliteral := 'Periodo:' + FormatDateTime('dd/mm/yyyy', dtData1.date) + ' a '
    + FormatDateTime('dd/mm/yyyy', dtData2.date) + Chr(13) + Chr(10);
    tliteral := tliteral + 'Altera Tabela ' + cbTabelas.Text + Chr(13)
    + Chr(10);
    if (tsetor <> tsetor2) and (tsetor2 <> '') AND (tsetor <> '') then
    begin
    tliteral := tliteral + 'Setor: ' + tsetor + ' para ' + tsetor2 + Chr(13)
    + Chr(10);
    end;
    if (tcentro <> tcentro2) and (tcentro2 <> '') AND (tcentro <> '') then
    begin
    tliteral := tliteral + 'Centro: ' + tcentro + ' para ' + tcentro2 +
    Chr(13) + Chr(10);
    end;
    if (tquadra <> tquadra2) and (tquadra2 <> '') AND (tquadra <> '') then
    begin
    tliteral := tliteral + 'Quadra: ' + tquadra + ' para ' + tquadra2 +
    Chr(13) + Chr(10);
    end;
    if (tnum <> tnum2) and (tnum2 <> '') AND (tnum <> '') then
    begin
    tliteral := tliteral + 'Modelo: ' + tnum + ' para ' + tnum2 + Chr(13)
    + Chr(10);
    end;
    if (tcodser <> tcodser2) and (tcodser2 <> '') AND (tcodser <> '') then
    begin
    tliteral := tliteral + 'Servico: ' + tcodser + ' para ' + tcodser2 +
    Chr(13) + Chr(10);
    end;
  }

  // if Application.MessageBox(PwideChar(tliteral + 'Confirma?'), 'Decida',
  // MB_YESNO) = IDNO then
  // exit;

end;

end.
