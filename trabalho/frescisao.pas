unit frescisao;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs,

  Grids, ComCtrls, NumEdit, StdCtrls, Mask, ExtCtrls, Buttons,
  DBctrls, DBGrids, funcoes_obj, DB, ADODB, funcoes_server,
  funcoesfiltro, funcoes_check, dbfuncoes, ufuncoes, funcoes_hist, fPadraoOk,
  QuickRpt, QRCtrls, QRextra, Printers, ActnList, fqrCLT, funcoes_conversao,
  OleServer, ExcelXP, clipbrd, WordXP, Word2000, Excel2000,
  funcoes_trab_cliente, funcoes_trab_servidor, funcoes_uti, DBXJSON,
  MetodoExposto; // Clipbrd unit

type
  TREgServico = class(TObject)
    SETOR: string;
    TRAB: string;
    CENTRO: string;
    QUADRA: string;
    NUMMOD: string;
    CODSER: string;
    CONTABANCO: string;
    SALARIO: double;
    GRATIF: double;
    FGTS: double;
    FERIAS: double;
    DECIMO: double;
    EDUC: double;
    TERC: double;
    ADIANT: double;
    SALFAM: double;
    INSS: double;
    CUSTOTOT: double;
    SALCONTRIB: double;
    QUANT: double;
    SALMEDIO: double;
    Demi, Admi, DataLanc: TDateTime;
    TipoDemi: string;
    Adiantamento: Boolean;
    Constructor create;
  end;

  TFrmRescisao = class(TForm)
    Panel1: TPanel;
    sbExcel: TSpeedButton;
    spMonta: TSpeedButton;
    sbLimpaFiltro: TSpeedButton;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    sbTransfere: TSpeedButton;
    sbmatricial: TSpeedButton;
    dtData1: TDateTimePicker;
    rbRelatorio: TRadioGroup;
    datatar1: TDateTimePicker;
    Datatar2: TDateTimePicker;
    MaskEdit1: TMaskEdit;
    MaskEdit2: TMaskEdit;
    MaskEdit3: TMaskEdit;
    EDValor: TEditNum;
    cbTransferencia: TComboBox;
    PnPesquisa: TPanel;
    pnString: TPanel;
    SBCabecalho: TStatusBar;
    sgRelatorio: TStringGrid;
    sbTotais: TStatusBar;
    ExcelApplication1: TExcelApplication;
    WordApplication1: TWordApplication;
    cbImposto: TCheckBox;
    procedure sbConsultaClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure sbSaidaClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure spMontaClick(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);
    procedure dtData1Change(Sender: TObject);
    procedure sbmatricialClick(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure sbTransfereClick(Sender: TObject);
    private
      { Private declarations }

      dataUltAtual: TDateTime;
      tipoUltAtual: string;

      adocltfolha: TAdoDAtaSet;
      adocltadian: TAdoDAtaSet;
      adocltcad: TAdoDAtaSet;
      AdoAux, AdoAuxDet: TAdoDAtaSet;
      procedure ImprimeRescisao;

      // function sbTransfereDemi: Boolean;
      function sbAdoTransfereDemi: Boolean;

      // procedure tblMovFinBeforePost(DataSet: TDataSet);
      function Trig_INC_PgRC(DataSet: TDataSet): Boolean;
      function Pre_Inc_Det1(DataSet: TDataSet): Boolean;
      function Pre_Inc_Mestre(DataSet: TDataSet): Boolean;
      procedure tblMovFinBeforePost(DataSet: TDataSet);
      procedure tblCtaCentroBeforePost(DataSet: TDataSet);

      procedure AdoMonteDemitidoTransf;

      Procedure CrieCampos_AdoAux;
      Function GraveRegistrosAdoAux(Assinatura: string;
        oServ: TREgServico): Boolean;
    public
      { Public declarations }
      inicio, fim: TDateTime;
      oPesquisa: TPesquisa;

      Recalcula: Boolean;
      ListaServico: TStrings;
      ListaTRansf: TStrings;
      ListaRescisao: TStrings;
      oRegTotais: TRegRelatorio;
      oAtualFolha: TAtualizaFolha_Cliente;
      eCheque: Boolean;
      { procedure Filtro;
        procedure Filtro_Gleba;
        procedure Filtro_Servico;
        procedure FiltroAdiant;
        procedure Sefip; }
      // procedure FiltroAvulsoTarefa;
      // procedure Transferencia;
      procedure TransfDemitidos;
      // procedure MonteTransferencia;
      // procedure MonteDemitidoTransf;
      // Procedure SimulaPassivo;
      // procedure ImprimeReciboExcel;

  end;

  TObjRescisao = class(TObject)
    NOME, COD, SETOR: string;

    SALBASE: double;
    SALMED: double;

    SALARIO: double;
    GRATIF: double;
    DIAS: double;
    ADIANT: double;
    SALFAM: double;
    HORAS: double;
    VLRHORAS: double;
    DOMINGOS: double;
    VLRDOMINGOS: double;

    SDOSALARIORESC : double;



    FGTS: double; // entra

    AFAST: string;

    MULTAFGTS: double;

    FGTSMESANTERIOR: double;
    FERIAS: double;
    FERIASPROP: double;
    FERIASTERC: double;
    MMFERIASPROP: integer;

    AVISOINDZFERIAS: double;
    AVISOINDZFERIASTERC: double;

    DECIMO: double;
    NPERDEC: double;
    ADIANTDEC: double;
    AVISODEC: double;
    INSS_DEC: double;

    IRFONTE: double;

    NFILHOS: integer;
    DIASDEMI: integer;

    INSS: double;

    AVISOINDZ: double;
    SALCONTRIB: double;
    ISIND: double;

    ANOSINDZ: integer;
    VL_INDEN: double;
    SALMESANT: double;

    AVISO_MESES : integer;


    Demi, Admi, Aviso, OPCAO, NASC, AQUIS_INI, AQUIS_FIM: TDateTime;
    TipoDemi, PIS, CTPS, SERIE, CPF, MAE, CBO, CATEGORIA: string;
    Constructor create;

  end;

  TObjAux = class(TObject)
    VALOR: double;
    SALMED: double;
    ADIANT: double;
    FERIAS_PGRC: double;
    DECIMO_PGRC: double;
    IndList: TList;
    SETOR, Descricao: string;
    DEBITO: String;
    CREDITO: string;
    TipoLancamento: string;
    dtaDebito, dtaCredito: TDateTime;
    Demi, Admi: TDateTime;
    TipoDemi, TRAB: string;
    NoAltera: Boolean;
    Constructor create;

  end;

var
  FrmRescisao: TFrmRescisao;

implementation

uses u_dmadofinan, fatualizafolha;
{$R *.dfm}

procedure TFrmRescisao.CrieCampos_AdoAux;
begin

  AdoAux.Recordset := nil;
  AdoAux.FieldDefs.Clear;
  AdoAux.Fields.Clear;

  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'OUTRO_ID';
      DataType := ftInteger;
    end;

  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'TRAB';
      DataType := ftString;
      Size := 4;
    end;

  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'CHAVE';
      DataType := ftString;
      Size := 3;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'TRAB_OUTRO';
      // quando for um lancamento de fgts do trabalhador referido ao lancamento da chave tal
      DataType := ftString;
      Size := 4;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'CHAVE_OUTRO';
      // quando for um lancamento de fgts do trabalhador referido ao lancamento da chave tal
      DataType := ftString;
      Size := 3;
    end;

  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'CHAVEINDEX';
      DataType := ftString;
      Size := 9;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'ASSINATURA';
      DataType := ftString;
      Size := 21;
    end;

  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftString;
      Size := 2;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'NUMMOD';
      DataType := ftString;
      Size := 2;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'CODSER';
      DataType := ftString;
      Size := 3;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'CENTRO';
      DataType := ftString;
      Size := 4;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'QUADRA';
      DataType := ftString;
      Size := 3;
    end;

  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'DESCRICAO';
      DataType := ftString;
      Size := 40;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'DEBITO';
      DataType := ftString;
      Size := 40;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'CREDITO';
      DataType := ftString;
      Size := 40;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPOLANCAMENTO';
      DataType := ftString;
      Size := 40;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPODEMI';
      DataType := ftString;
      Size := 2;
    end;

  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'VALOR';
      DataType := ftBCD;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'SALMED';
      DataType := ftBCD;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'ADIANT';
      DataType := ftBCD;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'FERIAS_PGRC';
      DataType := ftBCD;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'DECIMO_PGRC';
      DataType := ftBCD;
    end;

  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'ADMI';
      DataType := ftDate;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'DEMI';
      DataType := ftDate;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'DTADEBITO';
      DataType := ftDate;
    end;
  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'DTACREDITO';
      DataType := ftDate;
    end;

  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'NoAltera';
      DataType := ftBoolean;
    end;

  with AdoAux.FieldDefs.AddFieldDef do
    begin
      Name := 'Indice';
      DataType := ftInteger;
    end;

  AdoAux.CreateDataSet;

  AdoAuxDet.Recordset := nil;
  AdoAuxDet.FieldDefs.Clear;
  AdoAuxDet.Fields.Clear;

  with AdoAuxDet.FieldDefs.AddFieldDef do
    begin
      Name := 'CHAVE';
      DataType := ftString;
      Size := 3;
    end;
  with AdoAuxDet.FieldDefs.AddFieldDef do
    begin
      Name := 'CHAVEINDEX';
      DataType := ftString;
      Size := 9;
    end;
  with AdoAuxDet.FieldDefs.AddFieldDef do
    begin
      Name := 'ASSINATURA';
      DataType := ftString;
      Size := 21;
    end;

  AdoAuxDet.CreateDataSet;

end;

procedure TFrmRescisao.dtData1Change(Sender: TObject);
begin
  datatar1.Date := PrimeiroDiaMes((Sender as TDateTimePicker).DateTime);
  Datatar2.Date := UltimodiaMes((Sender as TDateTimePicker).DateTime);

end;

procedure TFrmRescisao.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := caFree;
end;

procedure TFrmRescisao.FormCreate(Sender: TObject);
var
  Ano, Mes, Dia: word;

begin
  Recalcula := false;
  adocltfolha := TAdoDAtaSet.create(self);
  adocltadian := TAdoDAtaSet.create(self);
  adocltcad := TAdoDAtaSet.create(self);
  AdoAux := TAdoDAtaSet.create(self);
  AdoAuxDet := TAdoDAtaSet.create(self);
  dataUltAtual := 0;
  tipoUltAtual := '-1';

  oRegTotais := TRegRelatorio.create;

  ListaServico := TStringList.create;
  ListaTRansf := TStringList.create;
  ListaRescisao := TStringList.create;

  dtData1.Date := UltimodiaMes(Date); // EncodeDate(Ano,Mes,Dia);

  // dtCheque.Date := dtData1.Date;

  DecodeDate(Date, Ano, Mes, Dia);

  datatar1.Date := EncodeDate(Ano, Mes, 01);
  Datatar2.Date := dtData1.Date;

  oPesquisa := TPesquisa.create(self);
  oPesquisa.Parent := PnPesquisa;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;
  oPesquisa.Top := 0;
  oPesquisa.Align := alclient;
  sbExcel.Visible := false;

  oAtualFolha := TAtualizaFolha_Cliente.create(self);
  oAtualFolha.diretoriobase := dmadofinan.PATH_BASICO;
  // dmadofinan.UD_SERVER+dmadofinan.PATH_BASICO;
  oAtualFolha.Gera_Arquivo();
  oAtualFolha.Enche_TabCodigo;

end;

procedure TFrmRescisao.FormDestroy(Sender: TObject);
begin
  oRegTotais.Free;
  ListaServico.Destroy;
  ListaTRansf.Destroy;
  ListaRescisao.Destroy;
  oPesquisa.Destroy;
  oAtualFolha.Destroy;
  AdoAux.Destroy;
end;

procedure TFrmRescisao.sbConsultaClick(Sender: TObject);
var
  vCursor: TCursor;
  Ano, Mes, Dia: word;
begin
  eCheque := false;
  ListaServico.Clear;
  vCursor := Screen.cursor;
  Screen.cursor := CRHourGlass;

  if (dataUltAtual = 0) or (trunc(dataUltAtual) <> trunc(dtData1.DateTime)) or
    (tipoUltAtual <> oAtualFolha.Tipo) then
    begin
      DecodeDate(dtData1.DateTime, Ano, Mes, Dia);
      oAtualFolha.inicio := EncodeDate(Ano, Mes, 1);
      oAtualFolha.fim := UltimodiaMes(dtData1.DateTime);
      inicio := EncodeDate(Ano, Mes, 1);
      fim := UltimodiaMes(dtData1.DateTime);
      oAtualFolha.DataDigitada := dtData1.DateTime;

      oAtualFolha.salmin := oAtualFolha.Valor_SalMin(fim);
      oAtualFolha.FGTS := oAtualFolha.Valor_TaxaFGts(fim);

    end;
  if (rbRelatorio.itemindex = 0) then // 9
    TransfDemitidos
  else
    exit;

  Screen.cursor := vCursor;

  if (ListaServico.Count > 0) then
    begin
      if (rbRelatorio.itemindex = 0) then
        AdoMonteDemitidoTransf;

      sgRelatorio.SetFocus;
    end
  else
    begin
      sgRelatorio.RowCount := 0;
      ShowMessage('Sem Lançamentos! Atualize!');
    end;

  // oAtualFOlha.Destroy;

end;

procedure TFrmRescisao.sbLimpaFiltroClick(Sender: TObject);
var
  i, j: integer;

begin

  if oPesquisa.Pagina['Geral'] = nil then
    exit;

  with oPesquisa.Pagina['Geral'] do
    begin
      for i := 0 to NumLinhas do
        for j := 0 to 2 do
          if (oEdite[i, j] <> nil) and (oEdite[i, j] is TWinControl) then
            begin
              TWinControl(oEdite[i, j]).Parent := self;
              TWinControl(oEdite[i, j]).Visible := false;
            end;
    end;

  oPesquisa.LimpaPaginas;

end;

procedure TFrmRescisao.sbmatricialClick(Sender: TObject);

begin

  if rbRelatorio.itemindex = 0 then
    begin
      ImprimeRescisao;
      exit;
    end;

end;

procedure TFrmRescisao.sbSaidaClick(Sender: TObject);
begin
  Close;
end;

procedure TFrmRescisao.TransfDemitidos;
var
  i, j, ind, indnum, indser, z, depende: integer;
  tret: Boolean;
  oServ: TREgServico;
  ttipoDemi: string;
  inicio, tfim: TDateTime;
  Ano, Mes, Dia, ano2, mes2, dia2: word;
  nper: integer;
  tcentro, tsetor, tnum, tcodser, tcod, tsetorfolha, ttrab: string;
  tinss, tsal, totdecimo, tadiant: double;
  oFerias: TFerias;
  TotMulta, DecimoAviso: double;
  tnovadata, tinicioAquis, tDemi, tadmi, tmesanterior: TDateTime;
  contferias: integer;
  contaviso: integer;
  objResc: TObjRescisao;
  MeioMes: integer;
  adocltcad, adoCltAdiant, adofgtsmesanterior: TAdoDAtaSet;
  str: string;
  datastring: string;
  ofolhaatualserver: TAtualizaFolha;
  ClassTeste: TServerMethods1Client;
  resultado: TJSONArray;
  vCursor: TCursor;
  totadiant, difadiant: double;
  totsalfam, dif, totsalario: double;
  i_inicio, i_fim, i_maior, diastrab: integer;
  faltas: integer;
  fatorDiasFerias, tbaseferias: double;
  ListaSelecao: TStringList;
begin
  Screen.cursor := vCursor;

  ListaServico.Clear;
  ListaRescisao.Clear;

  // oAtualFolha.Gera_Arquivo();

  DecodeDate(dtData1.Date, Ano, Mes, Dia);
  inicio := EncodeDate(Ano, Mes, 01);

  adocltcad := TAdoDAtaSet.create(self);
  str := 'SELECT   *  FROM  CLTCAD ' +
    ' WHERE  (alltrim(dtos(admi)) <> '''') AND  ' +
  // admitidos depois do dia 1 do mes..
    ' ( ADMI < CTOD(''' + formatdatetime('mm/dd/yyyy', fim) + ''') ) ';

  str := str +
    ' AND ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 6) = '''
    + formatdatetime('yyyymm', fim) + '''))';

  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
    str := str + ' AND ' + datastring;

  adocltcad := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adocltcad);

  adocltcad.First;
  with adocltcad do
    begin
      while not Eof do
        begin

          if (FieldbyName('DEMI').asFloat = 0) then
            begin
              next;
              continue;
            end;
          if (formatdatetime('yyyymm', FieldbyName('DEMI').AsDateTime) <>
            formatdatetime('yyyymm', oAtualFolha.inicio)) then
            begin
              next;
              continue;
            end;
          if (not FieldbyName('ADMI').isnull) and
            (FieldbyName('ADMI').AsDateTime >= oAtualFolha.fim) then
            begin
              next;
              continue;
            end;

          tsetorfolha := copy(FieldbyName('GLECAD').asString, 1, 2);
          tcentro := FieldbyName('GLECAD').asString;
          ttrab := FieldbyName('CODCAD').asString;
          tDemi := FieldbyName('DEMI').AsDateTime;
          tadmi := FieldbyName('ADMI').AsDateTime;
          ttipoDemi := FieldbyName('TIPODEMI').asString;
          tsetor := tsetorfolha;

          objResc := TObjRescisao.create;

          with objResc do
            begin
              COD := ttrab;
              NOME := FieldbyName('NOMECAD').asString;
              SETOR := tsetorfolha;
              Demi := tDemi;
              TipoDemi := ttipoDemi;
              Admi := tadmi;
              PIS := FieldbyName('inscpis').asString;
              CTPS := FieldbyName('carttrab').asString;
              SERIE := FieldbyName('serie').asString;
              CPF := FieldbyName('cpf').asString;
              MAE := FieldbyName('MAE').asString;
              CBO := FieldbyName('CBO').asString;
              CATEGORIA := FieldbyName('CATEGORIA').asString;
              NASC := FieldbyName('NASC').AsDateTime;
              OPCAO := FieldbyName('OPCAO').AsDateTime;
              //ANOSINDZ := oAtualFolha.VerifiqueAnosIndez(Admi, OPCAO);
              ANOSINDZ := 0;
              NFILHOS := oAtualFolha.Pesquise_Dep(ttrab, tDemi);
            end;

          DecodeDate(tDemi, ano2, mes2, dia2);

          objResc.DIASDEMI := dia2;

          if FieldbyName('SALRESC').asFloat <> 0 then
            begin
              objResc.SALBASE := FieldbyName('SALRESC').asFloat;
              objResc.SALMED := objResc.SALBASE;
            end
          else
            begin
              objResc.SALBASE :=
                ptRound(oAtualFolha.CalcSalBase(FieldbyName('CODCAD').asString,
                FieldbyName('SALBASE').asFloat, FieldbyName('ADMI').AsDateTime,
                FieldbyName('DEMI').AsDateTime), 2);
              objResc.SALMED := oAtualFolha.CalcSalMedio
                (FieldbyName('CODCAD').asString,
                UmAnoaMenos(FieldbyName('DEMI').AsDateTime) + 1,
                FieldbyName('DEMI').AsDateTime, objResc.SALBASE) +
                objResc.SALBASE;
            end;

          if objResc.ANOSINDZ > 0 then
            objResc.VL_INDEN := ptRound(objResc.SALMED * objResc.ANOSINDZ, 2)
          else
            objResc.VL_INDEN := 0;

          // \\\\\pega o FGTS DO MES ANTERIOR PARA OS CASOS DE DEMITIDOS ATE O DIA 7 e os tipos específicos de demissão
          objResc.FGTSMESANTERIOR := 0;
          //
          DecodeDate(tDemi, Ano, Mes, Dia);

          if (((objResc.TipoDemi = 'I1') or (objResc.TipoDemi = 'I3')) AND
            (Dia <= 7)) then
            begin
              tmesanterior := PrimeiroDiaMes(tDemi) - 1;
              str := 'SELECT  SUM(FGTS) FGTSANTERIOR ' + ' FROM  CLTFOLHA ' +
                ' WHERE    ( trab = ''' + objResc.COD + ''') ' +
                ' AND  (substr(dtos(data), 1, 6) = ''' +
                formatdatetime('yyyymm', tmesanterior) + ''') ';

              adofgtsmesanterior := TAdoDAtaSet.create(self);
              adofgtsmesanterior := DevolveQuery(str, dmadofinan.PATH_TRABALHO,
                '', adofgtsmesanterior);
              if adofgtsmesanterior.RecordCount > 0 then
                begin
                  objResc.FGTSMESANTERIOR := adofgtsmesanterior.FieldbyName
                    ('FGTSANTERIOR').asFloat;
                end;
              adofgtsmesanterior.Destroy;
            end;


          // salario mes anterior...

          // Pega o adiantamento de salario para os demitidos após quinzena
          // DecodeDate(tDemi, Ano, Mes, Dia);
          if tDemi > DtaPagQuinzena(EncodeDate(Ano, Mes, 15)) then
            begin
              str := 'SELECT  SUM(CLTADIAN.ADIANT) ADIANT ' + ' FROM  CLTADIAN '
                + ' WHERE    ( trab = ''' + objResc.COD + ''') ' +
                ' AND  (substr(dtos(data), 1, 6) = ''' +
                formatdatetime('yyyymm', tDemi) + ''') ';

              adocltadian := TAdoDAtaSet.create(self);
              adocltadian := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
                adocltadian);
              with adocltadian do
                begin
                  while not(Eof = true) do
                    begin
                      objResc.ADIANT := objResc.ADIANT +
                        FieldbyName('ADIANT').asFloat;
                      next;
                    end;
                end;
              adocltadian.Destroy;
            end;

          tmesanterior := PrimeiroDiaMes(tDemi) - 1;
          str := 'SELECT  CLTFOLHA.DATA,CLTFOLHA.TRAB,SUM(CLTFOLHA.salario) AS salario, SUM(CLTFOLHA.gratif) AS gratif, '
            + ' SUM(CLTFOLHA.QUANT) AS QUANT,SUM(CLTFOLHA.inss) AS inss, SUM(CLTFOLHA.salfam) AS salfam, SUM(CLTFOLHA.irfonte) AS irfonte, SUM(CLTFOLHA.educ) AS educ, SUM(CLTFOLHA.terc) AS terc, SUM(CLTFOLHA.fgts) AS fgts, '
            + '  SUM(CLTFOLHA.decimo+CLTFOLHA.fgts_dec) AS decimo, SUM(CLTFOLHA.ferias+CLTFOLHA.fgts_fe) AS ferias, SUM(CLTFOLHA.vlr_hxa) AS vlr_hxa, SUM(CLTFOLHA.hx) AS hx, SUM(CLTFOLHA.vlr_hxn) '
            + ' AS vlr_hxn, SUM(CLTFOLHA.hxa) AS hxa, SUM(CLTFOLHA.hxn) AS hxn, SUM(CLTFOLHA.hxs) AS hxs, SUM(CLTFOLHA.vlr_hxs) AS vlr_hxs '
            + ' FROM  CLTFOLHA ' + ' WHERE    ( CLTFOLHA.trab = ''' +
            FieldbyName('CODCAD').asString + ''') ' +
            ' AND ( (substr(dtos(CLTFOLHA.data), 1, 6) = ''' +
            formatdatetime('yyyymm', inicio) + ''') ' +
             ' OR  (substr(dtos(CLTFOLHA.data), 1, 6) = ''' +
            formatdatetime('yyyymm', tmesanterior) + ''') )' +

            ' AND  (TIPO = ''D'') ';
          str := str + ' GROUP BY CLTFOLHA.TRAB,CLTFOLHA.DATA';

          adocltfolha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
            adocltfolha);
          adocltfolha.First;
          with adocltfolha do
            begin
              tinss := 0;
              tsal := 0;

              while not(Eof = true) do
                begin

                  if (formatdatetime('yyyymm', inicio)
                    = formatdatetime('yyyymm', FieldbyName('DATA').AsDateTime))
                  then
                    begin
                      ind := ListaServico.IndexOf
                        ('D' + tsetorfolha + FieldbyName('TRAB').asString +
                        '              ');

                      if ind = -1 then
                        begin
                          oServ := TREgServico.create;

                          with oServ do
                            begin
                              TRAB := objResc.COD;
                              Demi := tDemi;
                              TipoDemi := ttipoDemi;
                              Admi := tadmi;
                              ADIANT := objResc.ADIANT;
                            end;
                          ListaServico.AddObject
                            ('D' + tsetorfolha + FieldbyName('TRAB').asString +
                            '              ', oServ);
                          ind := ListaServico.IndexOf
                            ('D' + tsetorfolha + FieldbyName('TRAB').asString +
                            '              ');
                        end
                      else
                        oServ := TREgServico(ListaServico.Objects[ind]);
                      with oServ do
                        begin
                          EDUC := EDUC + FieldbyName('EDUC').asFloat; //
                          TERC := TERC + FieldbyName('TERC').asFloat; //
                          FGTS := FGTS + FieldbyName('FGTS').asFloat; //
                          SALFAM := SALFAM + FieldbyName('SALFAM').asFloat; //
                          INSS := INSS + FieldbyName('INSS').asFloat; //
                          DECIMO := DECIMO + FieldbyName('DECIMO').asFloat;
                          FERIAS := FERIAS + FieldbyName('FERIAS').asFloat;
                          SALARIO := SALARIO + FieldbyName('SALARIO').asFloat +
                            FieldbyName('GRATIF').asFloat +
                            FieldbyName('VLR_HXA').asFloat +
                            FieldbyName('VLR_HXN').asFloat +
                            FieldbyName('VLR_HXS').asFloat;
                          SALMEDIO := objResc.SALMED;
                          QUANT := QUANT + FieldbyName('QUANT').asFloat;
                          CUSTOTOT :=
                            (SALARIO + FGTS + FERIAS + DECIMO + EDUC + TERC);
                        end;
                      ListaServico.Objects[ind] := oServ;

                      with objResc do
                        begin
                          DIAS := DIAS + FieldbyName('HX').asFloat;
                          HORAS := HORAS + FieldbyName('HXA').asFloat +
                            FieldbyName('HXN').asFloat;
                          VLRHORAS := VLRHORAS + FieldbyName('VLR_HXA').asFloat
                            + FieldbyName('VLR_HXN').asFloat;;
                          DOMINGOS := DOMINGOS + FieldbyName('HXS').asFloat;
                          VLRDOMINGOS := VLRDOMINGOS +
                            FieldbyName('VLR_HXS').asFloat;
                          GRATIF := GRATIF + FieldbyName('GRATIF').asFloat;
                          SALFAM := SALFAM + FieldbyName('SALFAM').asFloat;
                          // ????
                          INSS := INSS + FieldbyName('INSS').asFloat; //
                          SALARIO := SALARIO + FieldbyName('SALARIO').asFloat;
                          IRFONTE := IRFONTE + FieldbyName('IRFONTE').asFloat;
                          SDOSALARIORESC := SDOSALARIORESC + FieldbyName('SALARIO').asFloat +
                            FieldbyName('GRATIF').asFloat +
                            FieldbyName('VLR_HXA').asFloat +
                            FieldbyName('VLR_HXN').asFloat +
                            FieldbyName('VLR_HXS').asFloat;


                        end;
                    end
                  else
                    begin
                      with objResc do
                        begin

                          SALMESANT := SALMESANT + FieldbyName('VLR_HXA').asFloat
                            + FieldbyName('VLR_HXN').asFloat + FieldbyName('VLR_HXS').asFloat+
                           FieldbyName('SALARIO').asFloat;
                        end;
                    end;

                  next;
                end;

            end;

          DecodeDate(UltimodiaMes(tDemi), ano2, mes2, dia2);

          if objResc.FGTSMESANTERIOR > 0 then
            begin // Pagemnto FGTS MES ANTERIOR PARA DEMITIDOS ATE DIA 7...
              tnum := ModeloCod('PAGTO ENCARGOS');
              tcodser := ServicoCod('FGTS');
              ind := ListaServico.IndexOf('U' + tsetorfolha + ttrab + tcentro +
                '   ' + tnum + tcodser);
              if ind = -1 then
                begin
                  oServ := TREgServico.create;
                  with oServ do
                    begin
                      SETOR := tsetor;
                      CENTRO := tcentro;
                      TRAB := objResc.COD;
                      QUADRA := '';
                      NUMMOD := tnum;
                      CODSER := tcodser;
                      SALARIO := 0;
                      INSS := 0;
                      TERC := 0;
                      SALFAM := 0;
                      CUSTOTOT := 0;
                      QUANT := 0;
                      Demi := tDemi;
                      TipoDemi := ttipoDemi;
                      Admi := tadmi;

                    end;
                  ListaServico.AddObject('U' + tsetorfolha + ttrab + tcentro +
                    '   ' + tnum + tcodser, oServ);
                  ind := ListaServico.IndexOf('U' + tsetorfolha + ttrab +
                    tcentro + '   ' + tnum + tcodser);
                end
              else
                oServ := TREgServico(ListaServico.Objects[ind]);

              with oServ do
                begin
                  SALARIO := SALARIO + objResc.FGTSMESANTERIOR;
                  CUSTOTOT := SALARIO;
                end;
              ListaServico.Objects[ind] := oServ;
            end;

          // tinicioAquis := FieldbyName('ADMI').AsDateTime;

          tnovadata := oAtualFolha.NovaDataAquis(FieldbyName('CODCAD').asString,
            FieldbyName('ADMI').AsDateTime, dtData1.Date);

          TotMulta := 0;
          DecimoAviso := 0;
          if FieldbyName('AVISO').asString = 'X' then
            begin
              objResc.AVISOINDZ := objResc.SALMED;
              contaviso := 1;
              objResc.AVISO_MESES := 1;
            end
          else
            begin
              contaviso := 0;
              objResc.AVISOINDZ := 0;
              objResc.AVISO_MESES := 0;
            end;

          // data do aviso
          objResc.Aviso := (FieldbyName('DEMI').AsDateTime - 29);

          if (not FieldbyName('VLRFGTS').isnull) then
            TotMulta := ptTruncRound(FieldbyName('VLRFGTS').asFloat / 2, 2);

          if (ttipoDemi <> 'I1') then
            TotMulta := 0; // antigo 'A'

          contferias := 0;
          // TotFerias := 0;
          objResc.FERIAS := 0;
          while (tnovadata <= FieldbyName('DEMI').AsDateTime) do
            begin
              objresc.AQUIS_INI := UmAnoaMenos(tnovadata) + 1;
              objresc.AQUIS_FIM := tnovadata;
              faltas := oAtualFolha.FaltasInJustificadas
                (UmAnoaMenos(tnovadata) + 1, tnovadata,
                FieldbyName('CODCAD').asString);
              fatorDiasFerias := DireitoFerias_Faltas(faltas);
              tbaseferias :=
                ptRound(objResc.SALMED * (fatorDiasFerias / 30), 2);
              objResc.FERIAS := objResc.FERIAS + tbaseferias;
              tnovadata := UmAnoaMais(tnovadata + 1) - 1;
            end;
          MeioMes := 15;
          nper := 0;
          if (tnovadata > FieldbyName('DEMI').AsDateTime) or (contaviso > 0)
          then
            begin
              tinicioAquis := UmAnoaMenos(tnovadata) + 1;
              DecodeDate(FieldbyName('DEMI').AsDateTime, Ano, Mes, Dia);
              if Mes = 2 then
                MeioMes := 14;
              DecodeDate(tinicioAquis, ano2, mes2, dia2);
              nper := contaviso + ((Ano - ano2) * 12);
              nper := nper + (Mes - mes2);
              if (Dia < dia2) then
                begin
                  if ((Dia - dia2) - 1) < (MeioMes * -1) then
                    nper := nper - 1;
                end
              else if (((Dia - dia2) + 1) >= MeioMes) then
                begin
                  if trunc(objResc.DIAS / 8) >= MeioMes then
                    nper := nper + 1;
                end;
              objResc.FERIASPROP := ptRound((objResc.SALMED * nper) / 12, 2);
              faltas := oAtualFolha.FaltasInJustificadas(tinicioAquis,
                FieldbyName('DEMI').AsDateTime, FieldbyName('CODCAD').asString);
              fatorDiasFerias := DireitoFerias_Faltas(faltas);
              tbaseferias :=
                ptRound(objResc.FERIASPROP * (fatorDiasFerias / 30), 2);
              objResc.FERIASPROP := tbaseferias;
            end;

          if (contaviso > 0) and (objResc.FERIASPROP > 0) then
            begin
              objResc.AVISOINDZFERIAS :=
                ptRound(((1 / nper) * objResc.FERIASPROP), 2);
              objResc.FERIASPROP := objResc.FERIASPROP -
                objResc.AVISOINDZFERIAS;
              objResc.AVISOINDZFERIASTERC :=
                ptRound(objResc.AVISOINDZFERIAS / 3, 2);
              objResc.AVISOINDZFERIAS := objResc.AVISOINDZFERIAS +
                objResc.AVISOINDZFERIASTERC;
            end;

          objResc.FERIASTERC :=
            ptRound((objResc.FERIAS + objResc.FERIASPROP) / 3, 2);

          if (ttipoDemi = 'H ') then
            begin
              objResc.FERIAS := 0;
              objResc.FERIASPROP := 0;
              objResc.FERIASTERC := 0;
              nper := 0;
            end;

          objResc.MMFERIASPROP := nper;

          // Lança Férias, (Férias, Pro

          if objResc.FERIAS > 0 then
            begin // Ferias vencidas pagas na rescisao
              tnum := ModeloCod('PAGTO ENCARGOS');
              tcodser := ServicoCod('FERIAS');
              ind := ListaServico.IndexOf('A' + tsetorfolha + ttrab + tcentro +
                '   ' + tnum + tcodser);
              if ind = -1 then
                begin
                  oServ := TREgServico.create;
                  with oServ do
                    begin
                      SETOR := tsetor;
                      CENTRO := tcentro;
                      TRAB := objResc.COD;
                      QUADRA := '';
                      NUMMOD := tnum;
                      CODSER := tcodser;
                      Demi := tDemi;
                      TipoDemi := ttipoDemi;
                      Admi := tadmi;

                    end;
                  ListaServico.AddObject('A' + tsetorfolha + ttrab + tcentro +
                    '   ' + tnum + tcodser, oServ);
                  ind := ListaServico.IndexOf('A' + tsetorfolha + ttrab +
                    tcentro + '   ' + tnum + tcodser);
                end
              else
                oServ := TREgServico(ListaServico.Objects[ind]);

              with oServ do
                begin
                  SALARIO := SALARIO + objResc.FERIAS;
                  CUSTOTOT := SALARIO;
                end;
              ListaServico.Objects[ind] := oServ;
            end;

          if objResc.FERIASPROP > 0 then
            begin // Ferias Proporcionais
              tnum := ModeloCod('PAGTO ENCARGOS');
              tcodser := ServicoCod('FERIAS');
              ind := ListaServico.IndexOf('B' + tsetorfolha + ttrab + tcentro +
                '   ' + tnum + tcodser);
              if ind = -1 then
                begin
                  oServ := TREgServico.create;
                  with oServ do
                    begin
                      SETOR := tsetor;
                      CENTRO := tcentro;
                      QUADRA := '';
                      TRAB := objResc.COD;
                      NUMMOD := tnum;
                      CODSER := tcodser;
                      Demi := FieldbyName('DEMI').AsDateTime;
                      TipoDemi := FieldbyName('TIPODEMI').asString;
                      Admi := tadmi;
                    end;
                  ListaServico.AddObject('B' + tsetorfolha + ttrab + tcentro +
                    '   ' + tnum + tcodser, oServ);
                  ind := ListaServico.IndexOf('B' + tsetorfolha + ttrab +
                    tcentro + '   ' + tnum + tcodser);
                end
              else
                oServ := TREgServico(ListaServico.Objects[ind]);

              with oServ do
                begin
                  SALARIO := SALARIO + objResc.FERIASPROP;
                  CUSTOTOT := SALARIO;
                end;
              ListaServico.Objects[ind] := oServ;
            end;

          if objResc.FERIASTERC > 0 then
            begin // Terc Sobre Ferias  pagas na rescisao
              tnum := ModeloCod('PAGTO ENCARGOS');
              tcodser := ServicoCod('FERIAS');
              ind := ListaServico.IndexOf('C' + tsetorfolha + ttrab + tcentro +
                '   ' + tnum + tcodser);
              if ind = -1 then
                begin
                  oServ := TREgServico.create;
                  with oServ do
                    begin
                      SETOR := tsetor;
                      CENTRO := tcentro;
                      TRAB := objResc.COD;
                      QUADRA := '';
                      NUMMOD := tnum;
                      CODSER := tcodser;
                      SALARIO := 0;
                      INSS := 0;
                      TERC := 0;
                      SALFAM := 0;
                      CUSTOTOT := 0;
                      QUANT := 0;
                      Demi := tDemi;
                      TipoDemi := ttipoDemi;
                      Admi := tadmi;

                    end;
                  ListaServico.AddObject('C' + tsetorfolha + ttrab + tcentro +
                    '   ' + tnum + tcodser, oServ);
                end
              else
                oServ := TREgServico(ListaServico.Objects[ind]);

              with oServ do
                begin
                  SALARIO := SALARIO + objResc.FERIASTERC;
                  CUSTOTOT := SALARIO;
                end;
              // ListaServico.Objects[ind] := oServ;
            end;

          // Aviso Indenizado Ferias + 1/3
          if objResc.AVISOINDZFERIAS > 0 then
            begin
              tnum := ModeloCod('ENCARGOS PAGOS');
              tcodser := ServicoCod('FERIAS PAGAS');

              ind := ListaServico.IndexOf('R' + tsetorfolha + ttrab + tcentro +
                '   ' + tnum + tcodser);
              if ind = -1 then
                begin
                  oServ := TREgServico.create;
                  with oServ do
                    begin
                      SETOR := tsetor;
                      CENTRO := tcentro;
                      TRAB := objResc.COD;
                      QUADRA := '';
                      NUMMOD := tnum;
                      CODSER := tcodser;

                      Demi := tDemi;
                      TipoDemi := ttipoDemi;
                      Admi := tadmi;

                    end;
                  ListaServico.AddObject('R' + tsetorfolha + ttrab + tcentro +
                    '   ' + tnum + tcodser, oServ);
                end
              else
                oServ := TREgServico(ListaServico.Objects[ind]);

              with oServ do
                begin
                  SALARIO := SALARIO + objResc.AVISOINDZFERIAS;
                  CUSTOTOT := SALARIO;
                end;

            end;

          // Calculo de Decimo Terceiro
          totdecimo := 0;
          tadiant := 0;

          nper := oAtualFolha.NPeridoDecimo(FieldbyName('ADMI').AsDateTime,
            tDemi, FieldbyName('CODCAD').asString);

          if nper > 0 then
            begin
              DecodeDate(tDemi, Ano, Mes, Dia);
              tadiant := oAtualFolha.VlrAdiantDecimo(EncodeDate(Ano, 01, 01),
                tDemi, FieldbyName('CODCAD').asString);
              totdecimo := ptRound(((nper * objResc.SALMED) / 12), 2);
              if contaviso > 0 then
                begin
                  objResc.AVISODEC := ptRound((objResc.SALMED / 12), 2);
                end;
              if (totdecimo - tadiant) < 0 then
                totdecimo := 0;
            end;
          if (ttipoDemi = 'H ') then
            begin
              totdecimo := 0;
              objResc.AVISODEC := 0;
            end;

          with objResc do
            begin
              INSS_DEC := oAtualFolha.CalcInss(FieldbyName('DEMI').asFloat,
                totdecimo);
              DECIMO := totdecimo - tadiant;
              NPERDEC := nper;
              ADIANTDEC := tadiant;

            end;

          if (objResc.DECIMO) > 0 then
            begin // Decimo Pago na Rescisão
              tnum := ModeloCod('PAGTO ENCARGOS');
              tcodser := ServicoCod('DECIMO');
              ind := ListaServico.IndexOf('E' + tsetorfolha + ttrab + tcentro +
                '   ' + tnum + tcodser);
              if ind = -1 then
                begin
                  oServ := TREgServico.create;
                  with oServ do
                    begin
                      SETOR := tsetor;
                      CENTRO := tcentro;
                      TRAB := objResc.COD;
                      QUADRA := '';
                      NUMMOD := tnum;
                      CODSER := tcodser;
                      Demi := tDemi;
                      TipoDemi := ttipoDemi;

                    end;
                  ListaServico.AddObject('E' + tsetorfolha + ttrab + tcentro +
                    '   ' + tnum + tcodser, oServ);
                end
              else
                oServ := TREgServico(ListaServico.Objects[ind]);

              with oServ do
                begin
                  SALARIO := SALARIO + objResc.DECIMO;; // totdecimo - tadiant;
                  FGTS := FGTS + ptTruncRound
                    (((oAtualFolha.Valor_TaxaFGts(FieldbyName('DEMI')
                    .AsDateTime) / 100) * (objResc.DECIMO + tadiant)), 2);
                  INSS := INSS + oAtualFolha.CalcInss
                    (FieldbyName('DEMI').asFloat, (objResc.DECIMO + tadiant));
                  TERC := TERC + ptTruncRound((objResc.DECIMO + tadiant) *
                    0.002, 2);
                  CUSTOTOT := SALARIO;
                end;
            end;



          // parcelas do aviso indezinado

          if contaviso > 0 then

            if objResc.AVISOINDZ > 0 then
              begin // Aviso Indenizadoo
                tnum := ModeloCod('ENCARGOS PAGOS');
                tcodser := ServicoCod('AVISO INDENIZADO');
                ind := ListaServico.IndexOf('F' + tsetorfolha + ttrab + tcentro
                  + '   ' + tnum + tcodser);
                if ind = -1 then
                  begin
                    oServ := TREgServico.create;
                    with oServ do
                      begin
                        SETOR := tsetor;
                        CENTRO := tcentro;
                        TRAB := objResc.COD;
                        QUADRA := '';
                        NUMMOD := tnum;
                        CODSER := tcodser;
                        Demi := tDemi;
                        TipoDemi := ttipoDemi;
                        Admi := tadmi;

                      end;
                    ListaServico.AddObject('F' + tsetorfolha + ttrab + tcentro +
                      '   ' + tnum + tcodser, oServ);
                  end
                else
                  oServ := TREgServico(ListaServico.Objects[ind]);
                objResc.AVISOINDZ := objResc.SALMED;
                with oServ do
                  begin
                    SALARIO := SALARIO + objResc.AVISOINDZ;
                    FGTS := FGTS +
                      ptTruncRound
                      (((oAtualFolha.Valor_TaxaFGts(FieldbyName('DEMI')
                      .AsDateTime) / 100) * objResc.AVISOINDZ), 2);
                    CUSTOTOT := SALARIO;
                  end;

              end;

          if objResc.AVISODEC > 0 then
            begin // DecimodoAviso Pago na Rescisão
              tnum := ModeloCod('ENCARGOS PAGOS');
              tcodser := ServicoCod('DECIMO TERCEIRO INDENIZAD');

              ind := ListaServico.IndexOf('H' + tsetorfolha + ttrab + tcentro +
                '   ' + tnum + tcodser);
              if ind = -1 then
                begin
                  oServ := TREgServico.create;
                  with oServ do
                    begin
                      SETOR := tsetor;
                      CENTRO := tcentro;
                      TRAB := objResc.COD;
                      QUADRA := '';
                      NUMMOD := tnum;
                      CODSER := tcodser;
                      Demi := tDemi;
                      TipoDemi := ttipoDemi;

                    end;
                  ListaServico.AddObject('H' + tsetorfolha + ttrab + tcentro +
                    '   ' + tnum + tcodser, oServ);
                end
              else
                oServ := TREgServico(ListaServico.Objects[ind]);

              with oServ do
                begin
                  SALARIO := SALARIO + objResc.AVISODEC;
                  FGTS := FGTS + ptTruncRound
                    (((oAtualFolha.Valor_TaxaFGts(FieldbyName('DEMI')
                    .AsDateTime) / 100) * objResc.AVISODEC), 2);
                  CUSTOTOT := SALARIO;
                end;
            end;

          // Multa FGTS
          if TotMulta > 0 then
            begin // Aviso Indenizadoo
              tnum := ModeloCod('ENCARGOS PAGOS');
              tcodser := ServicoCod('MULTA S/ FGTS');
              ind := ListaServico.IndexOf('G' + tsetorfolha + ttrab + tcentro +
                '   ' + tnum + tcodser);
              if ind = -1 then
                begin
                  oServ := TREgServico.create;
                  with oServ do
                    begin
                      SETOR := tsetor;
                      CENTRO := tcentro;
                      QUADRA := '';
                      NUMMOD := tnum;
                      TRAB := objResc.COD;
                      CODSER := tcodser;
                      Demi := tDemi;
                      TipoDemi := ttipoDemi;
                      Admi := tadmi;

                    end;
                  ListaServico.AddObject('G' + tsetorfolha + ttrab + tcentro +
                    '   ' + tnum + tcodser, oServ);
                  // ind := ListaServico.IndexOf('G' + tsetorfolha + ttrab +
                  // tcentro + '   ' + tnum + tcodser);
                end
              else
                oServ := TREgServico(ListaServico.Objects[ind]);

              with oServ do
                begin
                  SALARIO := SALARIO + TotMulta;
                  CUSTOTOT := SALARIO;
                end;

              objResc.MULTAFGTS := TotMulta;

            end;

          objResc.SDOSALARIORESC := objResc.SDOSALARIORESC + objResc.SALFAM -
                                   (objResc.INSS+ObjREsc.ADIANT);
          ListaRescisao.AddObject(objResc.COD, objResc);

          next;
        end;

    end;
  adocltcad.Destroy;

end;

Function TFrmRescisao.GraveRegistrosAdoAux(Assinatura: string;
  oServ: TREgServico): Boolean;

  Function GraveDetalhe(Assinatura, chaveindex, chave: string): Boolean;
  begin
    result := false;
    AdoAuxDet.Insert;
    AdoAuxDet.FieldbyName('CHAVEINDEX').asString := chaveindex;
    AdoAuxDet.FieldbyName('ASSINATURA').asString := Assinatura;
    AdoAuxDet.FieldbyName('CHAVE').asString := chave;
    AdoAuxDet.Post;
  end;
  Function GraveMestre(tsetor, ttrab, chave, tdescricao, tdebito, tcredito,
    TipoLancamento, trab_outro, chave_outro: string;
    dtaCredito, dtaDebito: TDate; tvalor: double; oServ: TREgServico): Boolean;
  begin
    result := false;
    with AdoAux do
      begin
        Filter := 'CHAVEINDEX = ''' + tsetor + '''';
        Filtered := true;
        if RecordCount = 0 then
          begin
            Insert;
            FieldbyName('CHAVEINDEX').asString := tsetor;
            FieldbyName('ASSINATURA').asString := Assinatura;
            FieldbyName('TRAB').asString := ttrab;
            FieldbyName('CHAVE').asString := chave;
            FieldbyName('TRAB_OUTRO').asString := trab_outro;
            FieldbyName('CHAVE_OUTRO').asString := chave_outro;

            FieldbyName('DESCRICAO').asString := tdescricao;
            FieldbyName('DEBITO').asString := tdebito;
            FieldbyName('CREDITO').asString := tcredito;
            FieldbyName('SETOR').asString := oServ.SETOR;
            // verificar
            FieldbyName('DTACREDITO').AsDateTime := dtaCredito;
            FieldbyName('DTADEBITO').AsDateTime := dtaDebito;
            FieldbyName('TIPOLANCAMENTO').asString := TipoLancamento;

            FieldbyName('DEMI').AsDateTime := oServ.Demi;
            FieldbyName('ADMI').AsDateTime := oServ.Admi;
            FieldbyName('TIPODEMI').asString := oServ.TipoDemi;
            FieldbyName('SALMED').asFloat := oServ.SALMEDIO;
            FieldbyName('VALOR').asFloat := FieldbyName('VALOR')
              .asFloat + tvalor;

            FieldbyName('NUMMOD').asString := oServ.NUMMOD;
            FieldbyName('CODSER').asString := oServ.CODSER;
            FieldbyName('CENTRO').asString := oServ.CENTRO;
            FieldbyName('QUADRA').asString := oServ.QUADRA;
            Post;
            { GraveDetalhe(FieldbyName('ASSINATURA').asString,
              FieldbyName('CHAVEINDEX').asString, FieldbyName('CHAVE')
              .asString);
            }
          end
        else
          begin
            Edit;
            FieldbyName('VALOR').asFloat := FieldbyName('VALOR')
              .asFloat + tvalor;
            Post;
            { GraveDetalhe(FieldbyName('ASSINATURA').asString,
              FieldbyName('CHAVEINDEX').asString, FieldbyName('CHAVE')
              .asString); }

          end;
        Filtered := false;
      end;

  end;

var
  tsetor: string;
  ttrab, tdescricao, tdebito, tcredito: string;
  tvalor: double;
  chave, TipoLancamento: string;
  dtaDebito, dtaCredito: TDate;
begin
  result := true;
  with AdoAux do
    begin

      // a)Tipos do Financeiro
  // (D) 1 - Folha Diaristas salario líquido (salario + salfam) -(inss + adiant)
      {   // Só Serão Lançaco no financeiro
          tdebito := 'PROV # FOLHA';
          tcredito := tdebito;

          tvalor := oServ.SALARIO + oServ.SALFAM - (oServ.INSS + oServ.ADIANT);
          TipoLancamento := 'SDO SALARIO RESCISÃO ';
          // para os saldos de salario
          tsetor := copy(Assinatura, 2, 6) + 'A01';
          chave := 'A01';
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          ttrab := oServ.TRAB;

          /// Geral INSS
          tsetor := '999999' + 'A06';
          ttrab := '';
          tdescricao := 'GERAL ';
          dtaDebito := dataPgInss(dtData1.Date);
          dtaCredito := UltimodiaMes(dtData1.Date);
          tdebito := 'IMP # INSS';
          tcredito := tdebito;
          chave := 'A06';
          tvalor := oServ.INSS - oServ.SALFAM + oServ.TERC;
          TipoLancamento := 'INSS S/ SDO SALARIO E DECIMO';
          ///////////////////////////////////////////////////

          // FGTS  (depende do tipo da demissão)
          if (oServ.TipoDemi = 'J ') or (oServ.TipoDemi = 'H ') then
            begin
              tsetor := '999999' + 'A07';  //
              ttrab := '';
              tdescricao := 'GERAL ';
              dtaDebito := dataPgFgts(dtData1.Date);
              dtaCredito := UltimodiaMes(dtData1.Date);
            end
          else
            begin
              tsetor := copy(Assinatura, 2, 6) + 'A07';
              ttrab := oServ.TRAB;
              tdescricao := CLTCadNome(copy(tsetor, 3, 4));
              dtaDebito := oServ.Demi;
              dtaCredito := oServ.Demi;
            end;
          tdebito := 'IMP # FGTS';
          tcredito := tdebito;
          chave := 'A07';
          tvalor := oServ.FGTS;
          TipoLancamento := 'FGTS S/ SALARIO E DECIMO';

           }
  // 2 - (E) DECIMO PAGO NA RESCISAO

     {    ttrab := oServ.TRAB;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdebito := 'IMP # DECIMO';
          tcredito := tdebito;
          tvalor := oServ.SALARIO - oServ.INSS;
          TipoLancamento := 'PAGO DECIMO RESCISÃO ';
         ///////////////////////////////////////////
           // Geral INSS
          tsetor := '999999' + 'A06';
          ttrab := '';
          tdescricao := 'GERAL ';
          TipoLancamento := 'INSS S/ SDO SALARIO RESCISÕES';
          dtaDebito := dataPgInss(dtData1.Date);
          dtaCredito := UltimodiaMes(dtData1.Date);
          tdebito := 'IMP # INSS';
          tcredito := tdebito;
          chave := 'A06';
          tvalor := oServ.INSS + oServ.TERC;
        //////////////////////////////////////////////
           // FGTS  (depende do tipo da demissão)
          if (oServ.TipoDemi = 'J ') or (oServ.TipoDemi = 'H ') then
            begin
              tsetor := '999999' + 'A07';
              ttrab := '';
              tdescricao := 'GERAL ';
              TipoLancamento := 'FGTS S/ SDO SALARIO e DECIMO RESCISÕES';
              dtaDebito := dataPgFgts(dtData1.Date);
              // se for justa causa é no mesmo dia
              dtaCredito := UltimodiaMes(dtData1.Date);
            end
          else
            begin
              tsetor := copy(Assinatura, 2, 6) + 'A07';
              ttrab := oServ.TRAB;
              tdescricao := CLTCadNome(copy(tsetor, 3, 4));
              TipoLancamento := 'FGTS S/ SDO SALARIO';
              dtaDebito := oServ.Demi;
              dtaCredito := oServ.Demi;

            end;
          tdebito := 'IMP # FGTS';
          tcredito := tdebito;
          chave := 'A07';
          tvalor := oServ.FGTS;

      }

     // 3 (A) - FERIAS VENCIDAS

     {
          tsetor := copy(Assinatura, 2, 6) + 'A03';
          ttrab := oServ.TRAB;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdebito := 'PROV # FERIAS';
          tcredito := tdebito;
          chave := 'A03';
          tvalor := oServ.SALARIO;
          TipoLancamento := 'PAG. FERIAS VENCIDAS RESCISÃO';

      }

      // 4 (B) FERIAS PROPORCIONAIS
       {
          tsetor := copy(Assinatura, 2, 6) + 'A04';
          ttrab := oServ.TRAB;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdebito := 'PROV # FERIAS';
          tcredito := tdebito;
          chave := 'A04';
          tvalor := oServ.SALARIO;
          TipoLancamento := 'PAG. FERIAS PROPORCIONAIS RESCISÃO';
       }

       // 5 (C)  FERIAS 1/3  PROPORCIONAIS
        {
           tsetor := copy(Assinatura, 2, 6) + 'A05';
          ttrab := oServ.TRAB;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdebito := 'PROV # FERIAS';
          tcredito := tdebito;
          chave := 'A05';
          tvalor := oServ.SALARIO;
          TipoLancamento := 'PAG. 1/3 FERIAS RESCISÃO';
        }

       // 6  INSS INSS S/ SDO SALARIO E DECIMO (Não aparece Nome do TRabalhador)

       // 7 FGTS FGTS S/ SALARIO E DECIMO  ( aparece trab e geral (quando  tipo rescisao ( J ou H

      //8 (F) AVISO INDENIZADO   + FGTS(11)
       {   ttrab := oServ.TRAB;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdebito := 'PROV # FOLHA';
          tcredito := tdebito;
          chave := 'A08';
          tvalor := oServ.SALARIO;
          TipoLancamento := 'AVISO INDENIZADO';

          FGTS   tipo A11
         /////////////////////////////
         if (oServ.TipoDemi = 'J ') or (oServ.TipoDemi = 'H ') then
            begin
              tsetor := '999999' + 'A11';
              ttrab := '';
              tdescricao := 'GERAL ';
              dtaDebito := dataPgFgts(dtData1.Date);
              // se for justa causa é no mesmo dia
              dtaCredito := UltimodiaMes(dtData1.Date);
              TipoLancamento := 'FGTS AVISO INDEN ';

            end
          else
            begin
              tsetor := copy(Assinatura, 2, 6) + 'A11';
              ttrab := oServ.TRAB;
              tdescricao := CLTCadNome(copy(tsetor, 3, 4));
              TipoLancamento := 'FGTS AVISO INDEN ';
              dtaDebito := oServ.Demi;
              dtaCredito := oServ.Demi;

            end;
          tdebito := 'IMP # FGTS';
          tcredito := tdebito;
          chave := 'A11';
          tvalor := oServ.FGTS;
          }

      // 9 (H) PAGO 13. DO AVISO INDENIZADO  + FGTS (11)
       {
          tsetor := copy(Assinatura, 2, 6) + 'A09';
          ttrab := oServ.TRAB;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdebito := 'IMP # DECIMO';
          tcredito := tdebito;
          chave := 'A09';
          tvalor := oServ.SALARIO;
          TipoLancamento := 'PAGO 13. DO AVISO INDENIZADO ';

         ////  FGTS (11)
          if (oServ.TipoDemi = 'J ') or (oServ.TipoDemi = 'H ') then
            begin
              tsetor := '999999' + 'A11';
              ttrab := '';
              tdescricao := 'GERAL ';
              dtaDebito := dataPgFgts(dtData1.Date);
              // se for justa causa é no mesmo dia
              dtaCredito := UltimodiaMes(dtData1.Date);
              TipoLancamento := 'FGTS AVISO INDEN ';

            end
          else
            begin
              tsetor := copy(Assinatura, 2, 6) + 'A11';
              ttrab := oServ.TRAB;
              tdescricao := CLTCadNome(copy(tsetor, 3, 4));
              TipoLancamento := 'FGTS AVISO INDEN ';
              dtaDebito := oServ.Demi;
              dtaCredito := oServ.Demi;

            end;
          tdebito := 'IMP # FGTS';
          tcredito := tdebito;
          chave := 'A11';
          tvalor := oServ.FGTS;
        }
      // 10 (G)   MULTA FGTS
        {
          ttrab := oServ.TRAB;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdebito := 'IMP # FGTS';
          tcredito := tdebito;
          chave := 'A10';
          tvalor := oServ.SALARIO;
          TipoLancamento := 'MULTA FGTS';
        }
       // 11  FGTS do AVISO INDENIZADO e DO DECIMO DO AVISO INDENIZADO

       // 12 (U) //FGTS DO MES ANTERIOR
      {    ttrab := oServ.TRAB;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdebito := 'IMP # FGTS';
          tcredito := tdebito;
          chave := 'A12';
          tvalor := oServ.SALARIO;
          TipoLancamento := 'FGTS MES ANTERIOR';
          }

      // 13 (R) 'FERIAS DO AVISO INDENIZ.'
      {    ttrab := oServ.TRAB;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdebito := 'PROV # FERIAS';
          tcredito := tdebito;
          chave := 'A13';
          tvalor := oServ.SALARIO;
          TipoLancamento := 'FERIAS DO AVISO INDENIZ.';
       }




      if copy(Assinatura, 1, 1) = 'D' then
        begin
          tdebito := 'PROV # FOLHA';
          tcredito := tdebito;

          tvalor := oServ.SALARIO + oServ.SALFAM - (oServ.INSS + oServ.ADIANT);
          TipoLancamento := 'SDO SALARIO RESCISÃO ';
          // para os saldos de salario
          tsetor := copy(Assinatura, 2, 6) + 'A01';
          chave := 'A01';
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          ttrab := oServ.TRAB;

          GraveMestre(tsetor, ttrab, chave, tdescricao, tdebito, tcredito,
            TipoLancamento, '', '', dtaCredito, dtaDebito, tvalor, oServ);

          tsetor := '999999' + 'A06';
          ttrab := '';
          tdescricao := 'GERAL ';
          dtaDebito := dataPgInss(dtData1.Date);
          dtaCredito := UltimodiaMes(dtData1.Date);
          tdebito := 'IMP # INSS';
          tcredito := tdebito;
          chave := 'A06';
          tvalor := oServ.INSS - oServ.SALFAM + oServ.TERC;
          TipoLancamento := 'INSS S/ SDO SALARIO E DECIMO';
          GraveMestre(tsetor, ttrab, chave, tdescricao, tdebito, tcredito,
            TipoLancamento, '', '', dtaCredito, dtaDebito, tvalor, oServ);

          if (oServ.TipoDemi = 'J ') or (oServ.TipoDemi = 'H ') then
            begin
              tsetor := '999999' + 'A07';
              ttrab := '';
              tdescricao := 'GERAL ';
              dtaDebito := dataPgFgts(dtData1.Date);
              dtaCredito := UltimodiaMes(dtData1.Date);
            end
          else
            begin
              tsetor := copy(Assinatura, 2, 6) + 'A07';
              ttrab := oServ.TRAB;
              tdescricao := CLTCadNome(copy(tsetor, 3, 4));
              dtaDebito := oServ.Demi;
              dtaCredito := oServ.Demi;
            end;
          tdebito := 'IMP # FGTS';
          tcredito := tdebito;
          chave := 'A07';
          tvalor := oServ.FGTS;
          TipoLancamento := 'FGTS S/ SALARIO E DECIMO';
          GraveMestre(tsetor, ttrab, chave, tdescricao, tdebito, tcredito,
            TipoLancamento, '', '', dtaCredito, dtaDebito, tvalor, oServ);

          exit;
        end;
      ///

      if copy(Assinatura, 1, 1) = 'E' then
        begin
          tsetor := copy(Assinatura, 2, 6) + 'A02';
          ttrab := oServ.TRAB;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdebito := 'IMP # DECIMO';
          tcredito := tdebito;
          chave := 'A02';
          tvalor := oServ.SALARIO - oServ.INSS;
          TipoLancamento := 'PAGO DECIMO RESCISÃO ';
          GraveMestre(tsetor, ttrab, chave, tdescricao, tdebito, tcredito,
            TipoLancamento, '', '', dtaCredito, dtaDebito, tvalor, oServ);

          tsetor := '999999' + 'A06';
          ttrab := '';
          tdescricao := 'GERAL ';
          TipoLancamento := 'INSS S/ SDO SALARIO RESCISÕES';
          dtaDebito := dataPgInss(dtData1.Date);
          dtaCredito := UltimodiaMes(dtData1.Date);
          tdebito := 'IMP # INSS';
          tcredito := tdebito;
          chave := 'A06';
          tvalor := oServ.INSS + oServ.TERC;

          GraveMestre(tsetor, ttrab, chave, tdescricao, tdebito, tcredito,
            TipoLancamento, '', '', dtaCredito, dtaDebito, tvalor, oServ);

          if (oServ.TipoDemi = 'J ') or (oServ.TipoDemi = 'H ') then
            begin
              tsetor := '999999' + 'A07';
              ttrab := '';
              tdescricao := 'GERAL ';
              TipoLancamento := 'FGTS S/ SDO SALARIO e DECIMO RESCISÕES';
              dtaDebito := dataPgFgts(dtData1.Date);
              // se for justa causa é no mesmo dia
              dtaCredito := UltimodiaMes(dtData1.Date);
            end
          else
            begin
              tsetor := copy(Assinatura, 2, 6) + 'A07';
              ttrab := oServ.TRAB;
              tdescricao := CLTCadNome(copy(tsetor, 3, 4));
              TipoLancamento := 'FGTS S/ SDO SALARIO';
              dtaDebito := oServ.Demi;
              dtaCredito := oServ.Demi;

            end;
          tdebito := 'IMP # FGTS';
          tcredito := tdebito;
          chave := 'A07';
          tvalor := oServ.FGTS;
          GraveMestre(tsetor, ttrab, chave, tdescricao, tdebito, tcredito,
            TipoLancamento, '', '', dtaCredito, dtaDebito, tvalor, oServ);
          exit;
        end;
      if copy(Assinatura, 1, 1) = 'H' then
        begin
          tsetor := copy(Assinatura, 2, 6) + 'A09';
          ttrab := oServ.TRAB;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdebito := 'IMP # DECIMO';
          tcredito := tdebito;
          chave := 'A09';
          tvalor := oServ.SALARIO;
          TipoLancamento := 'PAGO 13. DO AVISO INDENIZADO ';
          GraveMestre(tsetor, ttrab, chave, tdescricao, tdebito, tcredito,
            TipoLancamento, '', '', dtaCredito, dtaDebito, tvalor, oServ);

          if (oServ.TipoDemi = 'J ') or (oServ.TipoDemi = 'H ') then
            begin
              tsetor := '999999' + 'A11';
              ttrab := '';
              tdescricao := 'GERAL ';
              dtaDebito := dataPgFgts(dtData1.Date);
              // se for justa causa é no mesmo dia
              dtaCredito := UltimodiaMes(dtData1.Date);
              TipoLancamento := 'FGTS AVISO INDEN ';

            end
          else
            begin
              tsetor := copy(Assinatura, 2, 6) + 'A11';
              ttrab := oServ.TRAB;
              tdescricao := CLTCadNome(copy(tsetor, 3, 4));
              TipoLancamento := 'FGTS AVISO INDEN ';
              dtaDebito := oServ.Demi;
              dtaCredito := oServ.Demi;

            end;
          tdebito := 'IMP # FGTS';
          tcredito := tdebito;
          chave := 'A11';
          tvalor := oServ.FGTS;
          GraveMestre(tsetor, ttrab, chave, tdescricao, tdebito, tcredito,
            TipoLancamento, oServ.TRAB, 'A09', dtaCredito, dtaDebito,
            tvalor, oServ);
          exit;
        end;
      if copy(Assinatura, 1, 1) = 'A' then
        begin
          tsetor := copy(Assinatura, 2, 6) + 'A03';
          ttrab := oServ.TRAB;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdebito := 'PROV # FERIAS';
          tcredito := tdebito;
          chave := 'A03';
          tvalor := oServ.SALARIO;
          TipoLancamento := 'PAG. FERIAS VENCIDAS RESCISÃO';
          GraveMestre(tsetor, ttrab, chave, tdescricao, tdebito, tcredito,
            TipoLancamento, '', '', dtaCredito, dtaDebito, tvalor, oServ);
          exit;
        end;

      if copy(Assinatura, 1, 1) = 'B' then
        begin
          tsetor := copy(Assinatura, 2, 6) + 'A04';
          ttrab := oServ.TRAB;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdebito := 'PROV # FERIAS';
          tcredito := tdebito;
          chave := 'A04';
          tvalor := oServ.SALARIO;
          TipoLancamento := 'PAG. FERIAS PROPORCIONAIS RESCISÃO';
          GraveMestre(tsetor, ttrab, chave, tdescricao, tdebito, tcredito,
            TipoLancamento, '', '', dtaCredito, dtaDebito, tvalor, oServ);
          exit;
        end;
      if copy(Assinatura, 1, 1) = 'C' then
        begin
          tsetor := copy(Assinatura, 2, 6) + 'A05';
          ttrab := oServ.TRAB;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdebito := 'PROV # FERIAS';
          tcredito := tdebito;
          chave := 'A05';
          tvalor := oServ.SALARIO;
          TipoLancamento := 'PAG. 1/3 FERIAS RESCISÃO';
          GraveMestre(tsetor, ttrab, chave, tdescricao, tdebito, tcredito,
            TipoLancamento, '', '', dtaCredito, dtaDebito, tvalor, oServ);
          exit;
        end;
      if copy(Assinatura, 1, 1) = 'F' then
        begin
          tsetor := copy(Assinatura, 2, 6) + 'A08';
          ttrab := oServ.TRAB;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdebito := 'PROV # FOLHA';
          tcredito := tdebito;
          chave := 'A08';
          tvalor := oServ.SALARIO;
          TipoLancamento := 'AVISO INDENIZADO';
          GraveMestre(tsetor, ttrab, chave, tdescricao, tdebito, tcredito,
            TipoLancamento, '', '', dtaCredito, dtaDebito, tvalor, oServ);

          if (oServ.TipoDemi = 'J ') or (oServ.TipoDemi = 'H ') then
            begin
              tsetor := '999999' + 'A11';
              ttrab := '';
              tdescricao := 'GERAL ';
              dtaDebito := dataPgFgts(dtData1.Date);
              // se for justa causa é no mesmo dia
              dtaCredito := UltimodiaMes(dtData1.Date);
              TipoLancamento := 'FGTS AVISO INDEN ';

            end
          else
            begin
              tsetor := copy(Assinatura, 2, 6) + 'A11';
              ttrab := oServ.TRAB;
              tdescricao := CLTCadNome(copy(tsetor, 3, 4));
              TipoLancamento := 'FGTS AVISO INDEN ';
              dtaDebito := oServ.Demi;
              dtaCredito := oServ.Demi;

            end;
          tdebito := 'IMP # FGTS';
          tcredito := tdebito;
          chave := 'A11';
          tvalor := oServ.FGTS;
          GraveMestre(tsetor, ttrab, chave, tdescricao, tdebito, tcredito,
            TipoLancamento, oServ.TRAB, 'A08', dtaCredito, dtaDebito,
            tvalor, oServ);
          exit;
        end;
      if copy(Assinatura, 1, 1) = 'G' then
        begin
          tsetor := copy(Assinatura, 2, 6) + 'A10';
          ttrab := oServ.TRAB;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdebito := 'IMP # FGTS';
          tcredito := tdebito;
          chave := 'A10';
          tvalor := oServ.SALARIO;
          TipoLancamento := 'MULTA FGTS';
          GraveMestre(tsetor, ttrab, chave, tdescricao, tdebito, tcredito,
            TipoLancamento, '', '', dtaCredito, dtaDebito, tvalor, oServ);
          exit;
        end;

      if copy(Assinatura, 1, 1) = 'U' then
        begin
          tsetor := copy(Assinatura, 2, 6) + 'A12';
          ttrab := oServ.TRAB;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdebito := 'IMP # FGTS';
          tcredito := tdebito;
          chave := 'A12';
          tvalor := oServ.SALARIO;
          TipoLancamento := 'FGTS MES ANTERIOR';
          GraveMestre(tsetor, ttrab, chave, tdescricao, tdebito, tcredito,
            TipoLancamento, '', '', dtaCredito, dtaDebito, tvalor, oServ);
          exit;
        end;
      if copy(Assinatura, 1, 1) = 'R' then
        begin
          tsetor := copy(Assinatura, 2, 6) + 'A13';
          ttrab := oServ.TRAB;
          tdescricao := CLTCadNome(copy(tsetor, 3, 4));
          dtaDebito := oServ.Demi;
          dtaCredito := oServ.Demi;
          tdebito := 'PROV # FERIAS';
          tcredito := tdebito;
          chave := 'A13';
          tvalor := oServ.SALARIO;
          TipoLancamento := 'FERIAS DO AVISO INDENIZ.';
          GraveMestre(tsetor, ttrab, chave, tdescricao, tdebito, tcredito,
            TipoLancamento, '', '', dtaCredito, dtaDebito, tvalor, oServ);
          exit;
        end;

    end;
end;

procedure TFrmRescisao.AdoMonteDemitidoTransf;
var
  tret: Boolean;
  z, i, ind, ind1, colunas, linhas: integer;
  ponto: Tpoint;
  col_fixas: integer;

  objAux: TObjAux;
  totais: array [1 .. 14] of double;

  tsetor, ttrab, tdescricao: string;
  cont_id: integer;

  // objResc : TobjRescisao;

begin

  CrieCampos_AdoAux;

  cont_id := 0;


  for ind := 0 to ListaServico.Count - 1 do
    begin // Folhatrabalhadores   gera 1 e 7
      if copy(ListaServico.Strings[ind], 1, 1) = 'D' then
        begin
          GraveRegistrosAdoAux(ListaServico.Strings[ind],
            TREgServico(ListaServico.Objects[ind]));
          continue;
        end;
      // parei aqui 26/10/2013
      // DECIMO
      if copy(ListaServico.Strings[ind], 1, 1) = 'E' then
        begin
          GraveRegistrosAdoAux(ListaServico.Strings[ind],
            TREgServico(ListaServico.Objects[ind]));
          continue;
        end;
      // inicio decimo sobre o aviso
      if copy(ListaServico.Strings[ind], 1, 1) = 'H' then
        begin
          GraveRegistrosAdoAux(ListaServico.Strings[ind],
            TREgServico(ListaServico.Objects[ind]));
          continue;

        end;
      // fim DecimoAviso
      // Ferias Vencidas pagas na rescisao
      if copy(ListaServico.Strings[ind], 1, 1) = 'A' then
        begin
          GraveRegistrosAdoAux(ListaServico.Strings[ind],
            TREgServico(ListaServico.Objects[ind]));
          continue;

        end;
      // Ferias Proporcionais pagas na rescisao
      if copy(ListaServico.Strings[ind], 1, 1) = 'B' then
        begin
          GraveRegistrosAdoAux(ListaServico.Strings[ind],
            TREgServico(ListaServico.Objects[ind]));
          continue;

        end;

      // 1/3 ferias pagas na rescisao
      if copy(ListaServico.Strings[ind], 1, 1) = 'C' then
        begin
          GraveRegistrosAdoAux(ListaServico.Strings[ind],
            TREgServico(ListaServico.Objects[ind]));
          continue;

        end;
      // Aviso Indenizado
      if copy(ListaServico.Strings[ind], 1, 1) = 'F' then
        begin
          GraveRegistrosAdoAux(ListaServico.Strings[ind],
            TREgServico(ListaServico.Objects[ind]));
          continue;

        end;
      // Multa FGTS
      if copy(ListaServico.Strings[ind], 1, 1) = 'G' then
        begin
          GraveRegistrosAdoAux(ListaServico.Strings[ind],
            TREgServico(ListaServico.Objects[ind]));
          continue;

        end;

      if copy(ListaServico.Strings[ind], 1, 1) = 'U' then
        begin
          GraveRegistrosAdoAux(ListaServico.Strings[ind],
            TREgServico(ListaServico.Objects[ind]));
          continue;

        end;
      if copy(ListaServico.Strings[ind], 1, 1) = 'R' then
        // Aviso INDENIZADO ferias e 1/3ferias
        begin
          GraveRegistrosAdoAux(ListaServico.Strings[ind],
            TREgServico(ListaServico.Objects[ind]));
          continue;

        end;

    end;

  // TStringList(ListaTRansf).sorted := true;

  AdoAux.Sort := 'CHAVEINDEX';

  pnString.Visible := true;
  col_fixas := 1;
  // if (rbRelatorio.itemindex = 0) then
  // col_fixas := 1;

  with sgRelatorio do
    begin

      enabled := false;
      Visible := false;
      Width := 20;
      SBCabecalho.Visible := false;
      SBCabecalho.Width := 0;
      SBCabecalho.Panels.Items[0].Width := 0;

      SBCabecalho.Panels.Items[1].Width := 0;

      SBCabecalho.Left := Left;

      sbTotais.Top := (pnString.Height - sbTotais.Height - 12);
      sbTotais.Visible := false;
      ponto := GetAveCharSize(Canvas);
      for ind1 := 0 to RowCount - 1 do
        Rows[ind1].Clear;
      for ind1 := 0 to ColCount - 1 do
        Cols[ind1].Clear;
      RowCount := 2;
      FixedRows := 1;
      FixedCols := 1;

      // tam da coluna fixa
      ColWidths[0] := ponto.X + 9;
      // Montagem do cabecário de 2 linhas
      // ind2
      colunas := 1;
      linhas := 0;

      if (rbRelatorio.itemindex = 0) then
        begin
          ColCount := col_fixas + 10 + 3 + 2 + 1 + 1 + 1;

          Cells[colunas, linhas] := 'Titular ';
          // folha diaristas, folha tarefeiros , folha avulsos
          ColWidths[colunas] := 40 * ponto.X;
          // inss folha, fgts folha, ferias pagas, inss e fgts ferias pagas,
          // prov. decimo e ferias (economico)
          INC(colunas, 1);

          Cells[colunas, linhas] := 'Admissão';
          // folha diaristas, folha tarefeiros , folha avulsos
          ColWidths[colunas] := 12 * ponto.X;
          // inss folha, fgts folha, ferias pagas, inss e fgts ferias pagas,
          // prov. decimo e ferias (economico)
          INC(colunas, 1);

          Cells[colunas, linhas] := 'Demissão';
          // folha diaristas, folha tarefeiros , folha avulsos
          ColWidths[colunas] := 12 * ponto.X;
          // inss folha, fgts folha, ferias pagas, inss e fgts ferias pagas,
          // prov. decimo e ferias (economico)
          INC(colunas, 1);

          Cells[colunas, linhas] := 'Causa Afastamento';
          // folha diaristas, folha tarefeiros , folha avulsos
          ColWidths[colunas] := 30 * ponto.X;
          // inss folha, fgts folha, ferias pagas, inss e fgts ferias pagas,
          // prov. decimo e ferias (economico)
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Salario Medio',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Saldo Salario',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, '13.Salario',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Ferias Venc.',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Ferias Prop.',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, '1/3 Ferias',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'INSS Folha e Dec.',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'FGTS Folha e Dec',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Aviso Prévio',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Decimo Aviso',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          { Cells[colunas, linhas] := completestring(Canvas, 'Ferias Aviso',
            ColWidths[colunas], false);
            ColWidths[colunas] := 12 * ponto.X;
            INC(colunas, 1);
          }
          Cells[colunas, linhas] := completestring(Canvas, 'Multa FGTS',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'FGTS s/Aviso',
            ColWidths[colunas], false);
          ColWidths[colunas] := 14 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'FGTS Mes Ant.',
            ColWidths[colunas], false);
          ColWidths[colunas] := 14 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'FERIAS AVISO',
            ColWidths[colunas], false);
          ColWidths[colunas] := 14 * ponto.X;
          // INC(colunas, 1);

          // totvalor := 0;

          linhas := FixedRows;
          // ind := 0;

          for i := 1 to 13 do
            totais[i] := 0;
          // tsetor := copy(ListaTransf.Strings[ind],1,6);
          tsetor := '';
          AdoAux.First;
          // for ind := 0 to ListaTRansf.Count - 1 do
          while not AdoAux.Eof do
            begin
              // objAux := TObjAux(ListaTRansf.Objects[ind]);
              // if objAux.VALOR = 0 then
              // continue;
              if AdoAux.FieldbyName('VALOR').asFloat = 0 then
                begin
                  AdoAux.next;
                  continue;
                end;

              if copy(AdoAux.FieldbyName('CHAVEINDEX').asString, 1, 6) <> tsetor
              then
                begin
                  if tsetor <> '' then
                    INC(linhas, 1);
                  tsetor := copy(AdoAux.FieldbyName('CHAVEINDEX')
                    .asString, 1, 6);
                end;

              if (RowCount - 1) < linhas then
                RowCount := linhas + 1;

              with AdoAux do
                begin
                  if Cells[1, linhas] = '' then
                    begin
                      Cells[1, linhas] := FieldbyName('DESCRICAO').asString;

                    end;
                  if strtoint(copy(FieldbyName('CHAVE').asString, 2, 2)) = 1
                  then
                    begin
                      Cells[3, linhas] := formatdatetime('dd/mm/yyyy',
                        FieldbyName('DEMI').AsDateTime);
                      Cells[2, linhas] := formatdatetime('dd/mm/yyyy',
                        FieldbyName('ADMI').AsDateTime);
                      if FieldbyName('TIPODEMI').asString = 'H ' then
                        Cells[4, linhas] :=
                          'C/JUSTA CAUSA,INICIATIVA EMPREGADOR';
                      if FieldbyName('TIPODEMI').asString = 'I1' then
                        Cells[4, linhas] :=
                          'S/JUSTA CAUSA,INICIATIVA EMPREGADOR';
                      if FieldbyName('TIPODEMI').asString = 'B ' then
                        Cells[4, linhas] :=
                          'POR CULPA RECÍPROCA OU FORÇA MAIOR ';
                      if FieldbyName('TIPODEMI').asString = 'I3' then
                        Cells[4, linhas] :=
                          'POR TERMINO DE CONTRATO A TERMO    ';
                      if FieldbyName('TIPODEMI').asString = 'J ' then
                        Cells[4, linhas] :=
                          'POR INICIATIVA DO EMPREGADO        ';
                      if FieldbyName('TIPODEMI').asString = 'L ' then
                        Cells[4, linhas] :=
                          'OUTROS MOTIVOS                     ';
                      if trim(FieldbyName('TIPODEMI').asString) = '' then
                        Cells[4, linhas] :=
                          '                                   ';
                      Cells[5, linhas] :=
                        completestring(Canvas,
                        floattostrf(FieldbyName('SALMED').asFloat, ffnumber, 10,
                        2), ColWidths[3], false);

                    end;

                  Cells[5 + strtoint(copy(FieldbyName('CHAVE').asString, 2, 2)),
                    linhas] := completestring(Canvas,
                    floattostrf(FieldbyName('VALOR').asFloat, ffnumber, 10, 2),
                    ColWidths[3], false);
                  totais[strtoint(copy(FieldbyName('CHAVE').asString, 2, 2))] :=
                    totais[strtoint(copy(FieldbyName('CHAVE').asString, 2, 2))]
                    + FieldbyName('VALOR').asFloat;
                  next;
                end;
              { if copy(ListaTransf.Strings[ind],1,2) <> tsetor then
                begin
                INC(linhas,1);
                tsetor := copy(ListaTransf.Strings[ind],1,2);
                end; }

            end;
          // coloca totais
          INC(linhas, 1);
          if (RowCount - 1) < linhas then
            RowCount := linhas + 1;

          with oRegTotais do
            begin
              Cells[1, linhas] := 'T O T A I S';
              for i := 1 to 11 do
                begin
                  Cells[5 + i, linhas] :=
                    completestring(Canvas, floattostrf(totais[i], ffnumber, 10,
                    2), ColWidths[3], false);
                end
            end;
        end;

      Width := 20;
      Height := DefaultRowHeight * RowCount;
      for i := 0 to (ColCount - 1) do
        begin
          Width := Width + ColWidths[i] + 1;
        end;
      enabled := true;
      Visible := true;
    end;
  sbTransfere.enabled := true;

  // Guia.Free;
  // Screen.cursor := velhoCursor;

end;

procedure TFrmRescisao.sbTransfereClick(Sender: TObject);
// fazer as transferencias
begin

  if (rbRelatorio.itemindex = 0) then
    begin
      sbAdoTransfereDemi;
      exit;
    end;

end;

function TFrmRescisao.sbAdoTransfereDemi: Boolean;

var
  tret: Boolean;
  ind, ind1, ind2: integer;
  velhoCursor: TCursor;
  objAux: TObjAux;
  oServ: TREgServico;
  // tdataPadrao: TDateTime;
  z: integer;
  // oldBeforeFIN, oldBeforeCentro: TDataSetNotifyEvent;
  totadiant: double;
  ttrab: string;
  // mselecao: TGridRect;
  // pergunte: Boolean;
  str: string;
  adoMov_PgRc: TAdoDAtaSet;
  adoMovFin: TAdoDAtaSet;
  adoctacentro: TAdoDAtaSet;
  oBook: TBytes;
begin

  adoMovFin := TAdoDAtaSet.create(self);
  adoctacentro := TAdoDAtaSet.create(self);
  adoMov_PgRc := TAdoDAtaSet.create(self);

  result := false;
  velhoCursor := Screen.cursor;
  Screen.cursor := CRHourGlass;

  try
    ttrab := '';
    AdoAux.Filter :=

      '(CHAVE = ''A10'') OR (CHAVE = ''A13'') or (CHAVE = ''A08'') OR (CHAVE = ''A09'')';
    AdoAux.Filtered := true;

    // for ind := 0 to ListaTRansf.Count - 1 do
    while not AdoAux.Eof do

      begin
        if (ttrab <> '') and (ttrab = AdoAux.FieldbyName('TRAB').asString) then
          begin
            AdoAux.next;
            continue;
          end;

        ttrab := AdoAux.FieldbyName('TRAB').asString;

        str := 'SELECT * FROM MOV_PGRC WHERE ' + '(dtos(data) = ''' +
          formatdatetime('yyyymmdd', AdoAux.FieldbyName('dtaCredito')
          .AsDateTime) + ''') ' + ' AND ( (ALLTRIM(FORN) = ''' +
          trim(AdoAux.FieldbyName('Descricao').asString) + ''') ' +
          ' OR (LIKE(''*' + trim(copy(AdoAux.FieldbyName('Descricao').asString,
          1, 20)) + '*'',HIST) )) ' + ' AND (DOC_FISC LIKE ''' +
          'SIST_RESC' + ''') ';
        adoMov_PgRc := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
          adoMov_PgRc);
        with adoMov_PgRc do
          begin
            while (not Eof) and
              (not AdoAux.FieldbyName('NoAltera').AsBoolean) do
              begin
                str := 'SELECT * FROM MOV_FIN WHERE OUTRO_ID = ' +
                  FieldbyName('MOV_ID').asString;
                adoMovFin := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
                  adoMovFin);
                with adoMovFin do
                  begin
                    if ((trim(FieldbyName('CREDITO').asString) = '') or
                      (copy(FieldbyName('CREDITO').asString, 1, 2) = '00')) then
                      begin
                        DeleteRegistro(adoMovFin, dmadofinan.PATH_ESCRITOR,
                          'MOV_FIN');
                        delete;
                      end
                    else
                      begin
                        ShowMessage
                          (' Cuidado Com Duplicidade!!!!!Lançamento já Pago :' +
                          AdoAux.FieldbyName('Descricao').asString);
                        AdoAux.Edit;
                        AdoAux.FieldbyName('NoAltera').AsBoolean := true;
                        AdoAux.Post;
                        continue;
                      end;
                  end;

                str := 'SELECT * FROM CTACENTR WHERE MOV_ID = ' +
                  FieldbyName('MOV_ID').asString;

                adoctacentro := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
                  adoctacentro);
                while not adoctacentro.Eof do
                  begin
                    DeleteRegistro(adoctacentro, dmadofinan.PATH_ESCRITOR,
                      'CTACENTR');
                    adoctacentro.delete;
                  end;

                DeleteRegistro(adoMov_PgRc, dmadofinan.PATH_ESCRITOR,
                  'MOV_PGRC');
                delete;
              end;
            // end;
            if AdoAux.FieldbyName('NoAltera').AsBoolean then
              begin
                oBook := AdoAux.GetBookmark;
                AdoAux.Filter := 'TRAB = ''' + ttrab + '''';
                AdoAux.Filtered := true;
                while not AdoAux.Eof do
                  begin
                    AdoAux.Edit;
                    AdoAux.FieldbyName('NoAltera').AsBoolean := true;
                    AdoAux.Post;
                    AdoAux.next;
                  end;
                AdoAux.Filtered := false;
                AdoAux.GotoBookmark(oBook);
              end;

          end;
        AdoAux.next;
      end;

    ttrab := '';
    AdoAux.Filter := ' (CHAVE = ''A11'') OR (CHAVE = ''A07'')';
    AdoAux.Filtered := true;

    // for ind := 0 to ListaTRansf.Count - 1 do
    while not AdoAux.Eof do

      begin
        if (ttrab <> '') and (ttrab = AdoAux.FieldbyName('TRAB').asString) then
          begin
            AdoAux.next;
            continue;
          end;

        ttrab := AdoAux.FieldbyName('TRAB').asString;

        str := 'SELECT * FROM MOV_PGRC WHERE ' + '(dtos(data) = ''' +
          formatdatetime('yyyymmdd', AdoAux.FieldbyName('dtaCredito')
          .AsDateTime) + ''') ' + ' AND ( (ALLTRIM(FORN) = ''' +
          trim(AdoAux.FieldbyName('Descricao').asString) + ''') ' +
          ' OR (LIKE(''*' + trim(copy(AdoAux.FieldbyName('Descricao').asString,
          1, 20)) + '*'',HIST) )) ' + ' AND (DOC_FISC LIKE ''' +
          'SIST_RESC' + ''') ';
        adoMov_PgRc := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
          adoMov_PgRc);
        with adoMov_PgRc do
          begin
            while (not Eof) and
              (not AdoAux.FieldbyName('NoAltera').AsBoolean) do
              begin
                str := 'SELECT * FROM MOV_FIN WHERE OUTRO_ID = ' +
                  FieldbyName('MOV_ID').asString;
                adoMovFin := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
                  adoMovFin);
                with adoMovFin do
                  begin
                    if ((trim(FieldbyName('CREDITO').asString) = '') or
                      (copy(FieldbyName('CREDITO').asString, 1, 2) = '00')) then
                      begin
                        DeleteRegistro(adoMovFin, dmadofinan.PATH_ESCRITOR,
                          'MOV_FIN');
                        delete;
                      end
                    else
                      begin
                        ShowMessage
                          (' Cuidado Com Duplicidade!!!!!Lançamento já Pago :' +
                          AdoAux.FieldbyName('Descricao').asString);
                        AdoAux.Edit;
                        AdoAux.FieldbyName('NoAltera').AsBoolean := true;
                        AdoAux.Post;
                        continue;
                      end;
                  end;

                str := 'SELECT * FROM CTACENTR WHERE MOV_ID = ' +
                  FieldbyName('MOV_ID').asString;

                adoctacentro := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
                  adoctacentro);
                while not adoctacentro.Eof do
                  begin
                    DeleteRegistro(adoctacentro, dmadofinan.PATH_ESCRITOR,
                      'CTACENTR');
                    adoctacentro.delete;
                  end;

                DeleteRegistro(adoMov_PgRc, dmadofinan.PATH_ESCRITOR,
                  'MOV_PGRC');
                delete;
              end;
            // end;
            if AdoAux.FieldbyName('NoAltera').AsBoolean then
              begin
                oBook := AdoAux.GetBookmark;
                AdoAux.Filter := 'TRAB = ''' + ttrab + '''';
                AdoAux.Filtered := true;
                while not AdoAux.Eof do
                  begin
                    AdoAux.Edit;
                    AdoAux.FieldbyName('NoAltera').AsBoolean := true;
                    AdoAux.Post;
                    AdoAux.next;
                  end;
                AdoAux.Filtered := false;
                AdoAux.GotoBookmark(oBook);
              end;

          end;
        AdoAux.next;
      end;

    ttrab := '';
    AdoAux.First;
    // for ind := 0 to ListaTRansf.Count - 1 do
    while not AdoAux.Eof do
      begin
        if (ttrab <> '') and (ttrab = AdoAux.FieldbyName('TRAB').asString) then
          begin
            AdoAux.next;
            continue;
          end;

        ttrab := AdoAux.FieldbyName('TRAB').asString;

        if AdoAux.FieldbyName('NoAltera').AsBoolean = true then
          begin
            AdoAux.next;
            continue;
          end;

        // with AdoAux do
        // begin
        // tdataPadrao := Demi;

        str := 'SELECT * FROM MOV_FIN WHERE ' + '((dtos(data) >= ''' +
          formatdatetime('yyyymmdd', AdoAux.FieldbyName('dtaCredito').AsDateTime
          - 7) + ''') AND ' + ' (dtos(data) <= ''' + formatdatetime('yyyymmdd',
          (AdoAux.FieldbyName('dtaCredito').AsDateTime + 10)) + ''') ) ' +
          ' AND ( (ALLTRIM(FORN) = ''' +
          trim(AdoAux.FieldbyName('Descricao').asString) + ''') ' +
          ' OR (LIKE(''*' + trim(copy(AdoAux.FieldbyName('Descricao').asString,
          1, 20)) + '*'',HIST) )) ' + ' AND (DOC_FISC LIKE ''' +
          'SIST_RESC' + ''') ';
        adoMovFin := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adoMovFin);

        with adoMovFin do
          begin

            // pergunte := true;
            while (not Eof) and
              (not AdoAux.FieldbyName('NoAltera').AsBoolean) do
              begin

                if ((trim(FieldbyName('CREDITO').asString) = '') or
                  (copy(FieldbyName('CREDITO').asString, 1, 2) = '00')) then
                  begin
                    DeleteRegistro(adoMovFin, dmadofinan.PATH_ESCRITOR,
                      'MOV_FIN');
                    delete;
                  end
                else
                  begin
                    ShowMessage
                      (' Cuidado Com Duplicidade!!!!!Lançamento já Pago :' +
                      AdoAux.FieldbyName('Descricao').asString);
                    AdoAux.Edit;
                    AdoAux.FieldbyName('NoAltera').AsBoolean := true;
                    AdoAux.Post;

                    // if MessageDlg('Deleta assim Mesmo?', mtConfirmation,
                    // [mbYes, mbNo], 0) = mrNo then
                    break;

                  end;
              end;
          end;
        if AdoAux.FieldbyName('NoAltera').AsBoolean then
          begin
            oBook := AdoAux.GetBookmark;
            AdoAux.Filter := 'TRAB = ''' + ttrab + '''';
            AdoAux.Filtered := true;
            while not AdoAux.Eof do
              begin
                AdoAux.Edit;
                AdoAux.FieldbyName('NoAltera').AsBoolean := true;
                AdoAux.Post;
                AdoAux.next;
              end;
            AdoAux.Filtered := false;
            AdoAux.GotoBookmark(oBook);
          end;

        AdoAux.next;
        // end;

        // Rotina de Exclusão Só Para a MULTAFGTS

      end;
    // end;
  except
    ShowMessage('Erro Deletar');
    Screen.cursor := velhoCursor;
    exit;

  end;

  str := 'SELECT * FROM MOV_PGRC WHERE ' + '(dtos(data) = ''' +
    formatdatetime('yyyymmdd', inicio) + ''') ' + ' AND (ID = 0)';
  adoMov_PgRc := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adoMov_PgRc);
  str := 'SELECT * FROM MOV_FIN WHERE ' + '(dtos(data) = ''' +
    formatdatetime('yyyymmdd', inicio) + ''') ' + ' AND (ID = 0)';
  adoMovFin := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adoMovFin);
  str := 'SELECT * FROM CTACENTR WHERE ' + '(dtos(data) = ''' +
    formatdatetime('yyyymmdd', inicio) + ''') ' + ' AND (ID = 0)';
  adoctacentro := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adoctacentro);

  adoMov_PgRc.BeforePost := tblMovFinBeforePost;
  adoMovFin.BeforePost := tblMovFinBeforePost;
  adoctacentro.BeforePost := tblCtaCentroBeforePost;
  adoMov_PgRc.Name := 'MOV_PGRC';
  adoMovFin.Name := 'MOV_FIN';
  adoctacentro.Name := 'CTACENTR';

  try
    AdoAux.First;
    // for ind := 0 to ListaTRansf.Count - 1 do
    while not AdoAux.Eof do
      begin
        if AdoAux.FieldbyName('NoAltera').AsBoolean = true then
          begin
            AdoAux.next;
            continue;
          end;
        if AdoAux.FieldbyName('VALOR').asFloat = 0 then
          begin
            AdoAux.next;
            continue;
          end;

        if AdoAux.FieldbyName('CHAVE').asString = 'A01' then
          begin
            // folhas de pag. clt

            with adoMovFin do
              begin
                Insert;
                FieldbyName('DATA').Value := AdoAux.FieldbyName('DTADEBITO')
                  .AsDateTime;
                FieldbyName('DATA_EMI').Value := AdoAux.FieldbyName('DTADEBITO')
                  .AsDateTime;
                FieldbyName('VALOR').asFloat := AdoAux.FieldbyName('VALOR')
                  .asFloat; // - totadiant);

                FieldbyName('FORN').asString :=
                  AdoAux.FieldbyName('DESCRICAO').asString;
                FieldbyName('HIST').asString :=
                  AdoAux.FieldbyName('TIPOLANCAMENTO').asString;
                FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                FieldbyName('DEBITO').asString :=
                  AdoAux.FieldbyName('CREDITO').asString;

                FieldbyName('DATA_EMI').AsDateTime :=
                  AdoAux.FieldbyName('DTACREDITO').AsDateTime;

                Post;
              end;

          end;

        // PAGO DECIMO RESCISÃO
        if AdoAux.FieldbyName('CHAVE').asString = 'A02' then
          begin

            with adoMovFin do
              begin
                Insert;
                FieldbyName('DATA').Value := AdoAux.FieldbyName('DTADEBITO')
                  .AsDateTime;
                FieldbyName('DATA_EMI').Value := AdoAux.FieldbyName('DTADEBITO')
                  .AsDateTime;
                FieldbyName('VALOR').AsFloat:=
                  AdoAux.FieldbyName('VALOR').asFloat;
                FieldbyName('FORN').asString :=
                  AdoAux.FieldbyName('DESCRICAO').asString;
                FieldbyName('HIST').asString :=
                  AdoAux.FieldbyName('TIPOLANCAMENTO').asString;
                FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                FieldbyName('DEBITO').asString :=
                  AdoAux.FieldbyName('CREDITO').asString;
                // adoMov_PgRc.FieldbyName('CREDITO').asString;
                FieldbyName('DOC_FISC').asString := 'SIST_RESC';

                Post;
              end;

          end;
        // {FGTS VALORES GERAIS} (FGTS S/ SDO SALARIO e DECIMO RESCISÕES) e sobre aviso indenizado
        // para os demitidos (J e H) (iniciativa do empregado ou justa causa )
        if (copy(AdoAux.FieldbyName('CHAVEINDEX').asString, 1, 6) = '999999')
          and ((AdoAux.FieldbyName('CHAVE').asString = 'A07') or
          (AdoAux.FieldbyName('CHAVE').asString = 'A11') or
          (AdoAux.FieldbyName('CHAVE').asString = 'A12')) then
          begin //
            if (trim(AdoAux.FieldbyName('CHAVE_OUTRO').asString) = '''') then
              with adoMovFin do
                begin
                  Insert;
                  FieldbyName('DATA').Value := AdoAux.FieldbyName('DTADEBITO')
                    .AsDateTime;
                  FieldbyName('DATA_EMI').Value :=
                    AdoAux.FieldbyName('DTADEBITO').AsDateTime;
                  FieldbyName('VALOR').AsFloat :=
                    AdoAux.FieldbyName('VALOR').asFloat;
                  FieldbyName('FORN').asString := 'CAIXA ECONOMICA FEDERAL ';
                  FieldbyName('HIST').asString := 'PG FGTS ' +
                    AdoAux.FieldbyName('DESCRICAO').asString;
                  FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                  FieldbyName('DEBITO').asString :=
                    AdoAux.FieldbyName('CREDITO').asString;
                  // adoMov_PgRc.FieldbyName('CREDITO').asString;
                  FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                  Post;
                end;

          end;
        AdoAux.next;
      end;

    // totadiant := 0;
    // guardar o total dos diversos tipos de ferias p/ lancamento único
    ttrab := '';
    AdoAux.Sort := 'TRAB';
    AdoAux.Filter := '(CHAVE = ''A03'') OR ' + '(CHAVE = ''A04'') OR ' +
      '(CHAVE = ''A05'')  ';
    AdoAux.Filtered := true;
    AdoAux.First;

    while not AdoAux.Eof do
      begin
        if AdoAux.FieldbyName('NoAltera').AsBoolean = true then
          begin
            AdoAux.next;
            continue;
          end;
        ttrab := AdoAux.FieldbyName('TRAB').asString;

        while (not AdoAux.Eof) and
          (ttrab = AdoAux.FieldbyName('TRAB').asString) do
          begin
            if (AdoAux.FieldbyName('VALOR').asFloat <> 0) then

              with adoMovFin do
                begin
                  Insert;
                  FieldbyName('DATA').Value := AdoAux.FieldbyName('DTADEBITO')
                    .AsDateTime;
                  FieldbyName('DATA_EMI').Value :=
                    AdoAux.FieldbyName('DTADEBITO').AsDateTime;
                  FieldbyName('VALOR').asFloat :=
                    AdoAux.FieldbyName('VALOR').asFloat;
                  FieldbyName('FORN').asString :=
                    AdoAux.FieldbyName('DESCRICAO').asString;
                  FieldbyName('HIST').asString :=
                    AdoAux.FieldbyName('TIPOLANCAMENTO').asString;
                  FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                  FieldbyName('DEBITO').asString :=
                    AdoAux.FieldbyName('CREDITO').asString;
                  Post;
                end;
            AdoAux.next;
          end;
      end;

    // fim do aviso + dec.aviso
    // totadiant := 0; // guardar o total dos diversos tipos de FGTS

    ttrab := '';
    AdoAux.Sort := 'TRAB';
    AdoAux.Filter := '((CHAVE = ''A07'') OR ' + '(CHAVE = ''A11'') OR ' +
      ' (CHAVE = ''A12''))';

    AdoAux.Filtered := true;
    AdoAux.First;

    while not AdoAux.Eof do
      begin
        if trim(AdoAux.FieldbyName('CHAVE_OUTRO').asString) <> '' then
          begin
            AdoAux.next;
            continue;
          end;

        if AdoAux.FieldbyName('NoAltera').AsBoolean = true then
          begin
            AdoAux.next;
            continue;
          end;
        ttrab := AdoAux.FieldbyName('TRAB').asString;

        while (not AdoAux.Eof) and
          (ttrab = AdoAux.FieldbyName('TRAB').asString) do
          begin
            if (AdoAux.FieldbyName('VALOR').asFloat <> 0) then

              with adoMovFin do
                begin
                  Insert;
                  FieldbyName('DATA').Value := AdoAux.FieldbyName('DTADEBITO')
                    .AsDateTime;
                  FieldbyName('DATA_EMI').Value :=
                    AdoAux.FieldbyName('DTADEBITO').AsDateTime;
                  FieldbyName('VALOR').Value :=
                    AdoAux.FieldbyName('VALOR').asFloat;
                  FieldbyName('FORN').asString := 'CAIXA ECONOMICA FEDERAL ';
                  FieldbyName('HIST').asString := 'PG FGTS ' +
                    AdoAux.FieldbyName('DESCRICAO').asString;
                  FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                  FieldbyName('DEBITO').asString :=
                    AdoAux.FieldbyName('CREDITO').asString;

                  Post;
                end;
            AdoAux.next;
          end;

      end;

    // Rotina só para a Multa do FGTS
    // fim do aviso + dec.aviso
    // totadiant := 0; // guardar o total dos diversos tipos de FGTS

    ttrab := '';
    AdoAux.Sort := 'TRAB';
    AdoAux.Filter := '(CHAVE = ''A10'') ';

    AdoAux.Filtered := true;
    AdoAux.First;

    while not AdoAux.Eof do
      begin
        if AdoAux.FieldbyName('NoAltera').AsBoolean = true then
          begin
            AdoAux.next;
            continue;
          end;
        ttrab := AdoAux.FieldbyName('TRAB').asString;

        while (not AdoAux.Eof) and
          (ttrab = AdoAux.FieldbyName('TRAB').asString) do
          begin
            if (AdoAux.FieldbyName('VALOR').asFloat <> 0) then
              begin

                adoMov_PgRc.Insert;
                adoMov_PgRc.FieldbyName('FORN').asString :=
                  'CAIXA ECONOMICA FEDERAL ';
                adoMov_PgRc.FieldbyName('HIST').asString :=
                  AdoAux.FieldbyName('TipoLancamento').asString +
                  AdoAux.FieldbyName('DESCRICAO').asString;
                adoMov_PgRc.FieldbyName('DATA').Value :=
                  AdoAux.FieldbyName('DTACREDITO').AsDateTime;
                adoMov_PgRc.FieldbyName('DATA_EMI').Value :=
                  AdoAux.FieldbyName('DTACREDITO').AsDateTime;
                adoMov_PgRc.FieldbyName('VALOR').Value :=
                  AdoAux.FieldbyName('VALOR').Value;
                adoMov_PgRc.FieldbyName('CREDITO').asString :=
                  AdoAux.FieldbyName('CREDITO').asString;
                adoMov_PgRc.FieldbyName('HIST').asString :=
                  AdoAux.FieldbyName('TipoLancamento').asString +
                  AdoAux.FieldbyName('DESCRICAO').asString;
                adoMov_PgRc.FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                adoMov_PgRc.Post;
                totadiant := 0;

                with adoMovFin do
                  begin
                    Insert;
                    FieldbyName('DATA').Value := AdoAux.FieldbyName('DTADEBITO')
                      .AsDateTime;
                    FieldbyName('DATA_EMI').Value :=
                      AdoAux.FieldbyName('DTADEBITO').AsDateTime;
                    FieldbyName('VALOR').Value :=
                      AdoAux.FieldbyName('VALOR').asFloat;
                    FieldbyName('FORN').asString := 'CAIXA ECONOMICA FEDERAL ';
                    FieldbyName('HIST').asString :=
                      AdoAux.FieldbyName('TipoLancamento').asString +
                      AdoAux.FieldbyName('DESCRICAO').asString;
                    FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                    FieldbyName('DEBITO').asString :=
                      AdoAux.FieldbyName('CREDITO').asString;
                    FieldbyName('EMISSOR').asString :=
                      adoMov_PgRc.FieldbyName('EMISSOR').asString;
                    FieldbyName('OUTRO_ID').asInteger :=
                      adoMov_PgRc.FieldbyName('MOV_ID').asInteger;;
                    Post;
                  end;

                with adoctacentro do
                  begin
                    Insert;
                    FieldbyName('DATA').Value := AdoAux.FieldbyName('DTADEBITO')
                      .AsDateTime;
                    FieldbyName('NUM_MOD').Value :=
                      AdoAux.FieldbyName('NUMMOD').asString;
                    FieldbyName('CODSER').Value :=
                      AdoAux.FieldbyName('CODSER').asString;
                    FieldbyName('SETOR').Value :=
                      AdoAux.FieldbyName('SETOR').asString;
                    FieldbyName('GLEBA').Value :=
                      AdoAux.FieldbyName('CENTRO').asString;
                    FieldbyName('QUADRA').Value :=
                      AdoAux.FieldbyName('QUADRA').asString;
                    FieldbyName('VALOR').Value :=
                      AdoAux.FieldbyName('VALOR').asFloat;
                    FieldbyName('ICODSER').asInteger := 5;
                    FieldbyName('HISTORICO').asString :=
                      AdoAux.FieldbyName('TipoLancamento').asString +
                      AdoAux.FieldbyName('DESCRICAO').asString;
                    FieldbyName('DOC').asString := 'SIST_RESC';
                    FieldbyName('MOV_ID').asInteger :=
                      adoMov_PgRc.FieldbyName('MOV_ID').asInteger;
                    Post;
                  end;

              end;

            AdoAux.next;
          end;

      end;

    ttrab := '';
    AdoAux.Sort := 'TRAB';
    AdoAux.Filter :=
      '(CHAVE = ''A13'') OR (CHAVE = ''A08'') or (CHAVE = ''A09'') ';

    AdoAux.Filtered := true;
    AdoAux.First;

    while not AdoAux.Eof do
      begin
        if AdoAux.FieldbyName('NoAltera').AsBoolean = true then
          begin
            AdoAux.next;
            continue;
          end;
        ttrab := AdoAux.FieldbyName('TRAB').asString;

        while (not AdoAux.Eof) and
          (ttrab = AdoAux.FieldbyName('TRAB').asString) do
          begin
            if (AdoAux.FieldbyName('VALOR').asFloat <> 0) then
              begin

                adoMov_PgRc.Insert;
                adoMov_PgRc.FieldbyName('FORN').asString :=
                  AdoAux.FieldbyName('DESCRICAO').asString;
                // 'CAIXA ECONOMICA FEDERAL ';
                adoMov_PgRc.FieldbyName('HIST').asString :=
                  AdoAux.FieldbyName('TipoLancamento').asString +
                  AdoAux.FieldbyName('DESCRICAO').asString;
                adoMov_PgRc.FieldbyName('DATA').Value :=
                  AdoAux.FieldbyName('DTACREDITO').AsDateTime;
                adoMov_PgRc.FieldbyName('DATA_EMI').Value :=
                  AdoAux.FieldbyName('DTACREDITO').AsDateTime;
                adoMov_PgRc.FieldbyName('VALOR').Value :=
                  AdoAux.FieldbyName('VALOR').Value;
                adoMov_PgRc.FieldbyName('CREDITO').asString :=
                  AdoAux.FieldbyName('CREDITO').asString;
                adoMov_PgRc.FieldbyName('HIST').asString :=
                  AdoAux.FieldbyName('TipoLancamento').asString +
                  AdoAux.FieldbyName('DESCRICAO').asString;
                adoMov_PgRc.FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                adoMov_PgRc.Post;
                totadiant := 0;

                with adoMovFin do
                  begin
                    Insert;
                    FieldbyName('DATA').Value := AdoAux.FieldbyName('DTADEBITO')
                      .AsDateTime;
                    FieldbyName('DATA_EMI').Value :=
                      AdoAux.FieldbyName('DTADEBITO').AsDateTime;
                    FieldbyName('VALOR').Value :=
                      AdoAux.FieldbyName('VALOR').asFloat;
                    FieldbyName('FORN').asString :=
                      AdoAux.FieldbyName('DESCRICAO').asString;
                    // 'CAIXA ECONOMICA FEDERAL ';
                    FieldbyName('HIST').asString :=
                      AdoAux.FieldbyName('TipoLancamento').asString +
                      AdoAux.FieldbyName('DESCRICAO').asString;
                    FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                    FieldbyName('DEBITO').asString :=
                      AdoAux.FieldbyName('CREDITO').asString;
                    FieldbyName('EMISSOR').asString :=
                      adoMov_PgRc.FieldbyName('EMISSOR').asString;
                    FieldbyName('OUTRO_ID').asInteger :=
                      adoMov_PgRc.FieldbyName('MOV_ID').asInteger;;
                    Post;
                  end;

                with adoctacentro do
                  begin
                    Insert;
                    FieldbyName('DATA').Value := AdoAux.FieldbyName('DTADEBITO')
                      .AsDateTime;
                    FieldbyName('NUM_MOD').Value :=
                      AdoAux.FieldbyName('NUMMOD').asString;
                    FieldbyName('CODSER').Value :=
                      AdoAux.FieldbyName('CODSER').asString;
                    FieldbyName('SETOR').Value :=
                      AdoAux.FieldbyName('SETOR').asString;
                    FieldbyName('GLEBA').Value :=
                      AdoAux.FieldbyName('CENTRO').asString;
                    FieldbyName('QUADRA').Value :=
                      AdoAux.FieldbyName('QUADRA').asString;
                    FieldbyName('VALOR').Value :=
                      AdoAux.FieldbyName('VALOR').asFloat;
                    FieldbyName('ICODSER').asInteger := 5;
                    FieldbyName('HISTORICO').asString :=
                      AdoAux.FieldbyName('TipoLancamento').asString +
                      AdoAux.FieldbyName('DESCRICAO').asString;
                    FieldbyName('DOC').asString := 'SIST_RESC';
                    FieldbyName('MOV_ID').asInteger :=
                      adoMov_PgRc.FieldbyName('MOV_ID').asInteger;
                    Post;
                  end;

              end;

            AdoAux.next;
          end;

      end;

    ttrab := '';
    AdoAux.Sort := 'TRAB_OUTRO';
    AdoAux.Filter := '(CHAVE_OUTRO = ''A08'') or  (CHAVE_OUTRO = ''A09'') ';

    AdoAux.Filtered := true;
    AdoAux.First;

    while not AdoAux.Eof do
      begin
        if AdoAux.FieldbyName('NoAltera').AsBoolean = true then
          begin
            AdoAux.next;
            continue;
          end;
        ttrab := AdoAux.FieldbyName('TRAB').asString;

        while (not AdoAux.Eof) and
          (ttrab = AdoAux.FieldbyName('TRAB').asString) do
          begin
            if (AdoAux.FieldbyName('VALOR').asFloat <> 0) then
              begin

                adoMov_PgRc.Insert;
                adoMov_PgRc.FieldbyName('FORN').asString :=
                  'CAIXA ECONOMICA FEDERAL ';
                adoMov_PgRc.FieldbyName('HIST').asString :=
                  AdoAux.FieldbyName('TipoLancamento').asString +
                  AdoAux.FieldbyName('DESCRICAO').asString;
                adoMov_PgRc.FieldbyName('DATA').Value :=
                  AdoAux.FieldbyName('DTACREDITO').AsDateTime;
                adoMov_PgRc.FieldbyName('DATA_EMI').Value :=
                  AdoAux.FieldbyName('DTACREDITO').AsDateTime;
                adoMov_PgRc.FieldbyName('VALOR').Value :=
                  AdoAux.FieldbyName('VALOR').Value;
                adoMov_PgRc.FieldbyName('CREDITO').asString :=
                  AdoAux.FieldbyName('CREDITO').asString;
                adoMov_PgRc.FieldbyName('HIST').asString :=
                  AdoAux.FieldbyName('TipoLancamento').asString +
                  AdoAux.FieldbyName('DESCRICAO').asString;
                adoMov_PgRc.FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                adoMov_PgRc.Post;
                totadiant := 0;

                with adoMovFin do
                  begin
                    Insert;
                    FieldbyName('DATA').Value := AdoAux.FieldbyName('DTADEBITO')
                      .AsDateTime;
                    FieldbyName('DATA_EMI').Value :=
                      AdoAux.FieldbyName('DTADEBITO').AsDateTime;
                    FieldbyName('VALOR').Value :=
                      AdoAux.FieldbyName('VALOR').asFloat;
                    FieldbyName('FORN').asString := 'CAIXA ECONOMICA FEDERAL ';
                    // AdoAux.FieldbyName('DESCRICAO').asString;//'CAIXA ECONOMICA FEDERAL ';
                    FieldbyName('HIST').asString :=
                      AdoAux.FieldbyName('TipoLancamento').asString +
                      AdoAux.FieldbyName('DESCRICAO').asString;
                    FieldbyName('DOC_FISC').asString := 'SIST_RESC';
                    FieldbyName('DEBITO').asString :=
                      AdoAux.FieldbyName('CREDITO').asString;
                    FieldbyName('EMISSOR').asString :=
                      adoMov_PgRc.FieldbyName('EMISSOR').asString;
                    FieldbyName('OUTRO_ID').asInteger :=
                      adoMov_PgRc.FieldbyName('MOV_ID').asInteger;;
                    Post;
                  end;

                with adoctacentro do
                  begin
                    Insert;
                    FieldbyName('DATA').Value := AdoAux.FieldbyName('DTADEBITO')
                      .AsDateTime;
                    FieldbyName('NUM_MOD').Value :=
                      AdoAux.FieldbyName('NUMMOD').asString;
                    FieldbyName('CODSER').Value :=
                      AdoAux.FieldbyName('CODSER').asString;
                    FieldbyName('SETOR').Value :=
                      AdoAux.FieldbyName('SETOR').asString;
                    FieldbyName('GLEBA').Value :=
                      AdoAux.FieldbyName('CENTRO').asString;
                    FieldbyName('QUADRA').Value :=
                      AdoAux.FieldbyName('QUADRA').asString;
                    FieldbyName('VALOR').Value :=
                      AdoAux.FieldbyName('VALOR').asFloat;
                    FieldbyName('ICODSER').asInteger := 5;
                    FieldbyName('HISTORICO').asString :=
                      AdoAux.FieldbyName('TipoLancamento').asString +
                      AdoAux.FieldbyName('DESCRICAO').asString;
                    FieldbyName('DOC').asString := 'SIST_RESC';
                    FieldbyName('MOV_ID').asInteger :=
                      adoMov_PgRc.FieldbyName('MOV_ID').asInteger;
                    Post;
                  end;

              end;

            AdoAux.next;
          end;

      end;

  finally
    adoMov_PgRc.Destroy;
    adoMovFin.Destroy;
    adoctacentro.Destroy;
    sbTransfere.enabled := false;
    Screen.cursor := velhoCursor;
  end;

end;

procedure TFrmRescisao.spMontaClick(Sender: TObject);
begin
  sgRelatorio.Visible := false;
  sbLimpaFiltro.Click;
  oPesquisa.LimpaPaginas;
  cbTransferencia.itemindex := -1;
  if rbRelatorio.itemindex = 0 then
    begin
      oPesquisa.linhas.Add('SETOR');
      oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
        'Peq.Empresa:';
      oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit1;

      oPesquisa.linhas.Add('');
      oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
        'Tipo Lançamento:';
      oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := cbTransferencia;
      // oPesquisa.Linhas.Funcao[oPesquisa.Linhas.Count-1,0] :=  @SempreVerdade;

      oPesquisa.linhas.Add('CODCAD');
      oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
        'Trabalhador:';
      oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit3;

    end;

  oPesquisa.NovaPagina('Geral');
  oPesquisa.Pagina['Geral'].Caption := '&1) Cadastro';

  oPesquisa.ActivePageIndex := 0;
  oPesquisa.SetFocus;

end;

procedure TFrmRescisao.ImprimeRescisao;
var
  pFileName, ConfirmConversions, ReadOnly: OleVAriant;
  AddToRecentFiles, PasswordDocument, PasswordTemplate, Revert: OleVAriant;
  WritePasswordDocument, WritePasswordTemplate, Format, encoding,
    ovisible: OleVAriant;
  SaveChanges: OleVAriant;
  What, Which, Name_, type_: OleVAriant;
  RePlace: OleVAriant;
  DiretorioAtual, tdoc: string;
  i, j, col, nlinhas: integer;
  velhoCursor: TCursor;
  BMark: TBookMark;
  tliteral, tdesc: string;
  modelo2por1: Boolean;
  tdepend: integer;
  totbruto: double;
  tdescfaz, tdescnome: string;

  objResc: TObjRescisao;
  objAux: TObjAux;
  oServ: TREgServico;
  tret: Boolean;
  z, ind: integer;
  DiretorioNovo: string;
  Dedu, bruto: double;
  thomologa: Boolean;
begin
  velhoCursor := Screen.cursor;
  Screen.cursor := CRHourGlass;

  DiretorioAtual := ExtractFilePAth(ParamStr(0));

  DiretorioNovo := PegDiretorio('InfoFile.txt', 'RESCISAO');

  // if diretorioNovo = '' then
  // diretorioNovo := dmtrab.DbTrabalho.Directory;

  try
    // WordApplication1 := Word2000.
    WordApplication1.ShowMe;
    // WordApplication1 := TWordApplication.Create

    with WordApplication1 do
      begin
        connect;
        ConfirmConversions := false;
        ReadOnly := false;
        AddToRecentFiles := false;
        PasswordDocument := '';
        PasswordTemplate := '';
        Revert := false;
        WritePasswordDocument := '';
        WritePasswordTemplate := '';
        Format := wdOpenFormatAuto;
        encoding := '';
        ovisible := false;

        try

          for ind := 0 to ListaRescisao.Count - 1 do
            begin
              objResc := TObjRescisao(ListaRescisao.Objects[ind]);
              // filtro para trab e setor
              tret := true;
              thomologa := false;
              if (UmAnoaMais(objResc.Admi) <= objResc.Demi) then
                thomologa := true;
              // tdoc := DiretorioNovo+'TRCT'+trim(copy(objresc.NOME,1,25))+'_'+formatDataArquivo(dtData1.Date)+'.DOC';
              tdoc := DiretorioNovo + 'TRCT' + ' ' + trim(objResc.NOME) + ' ' +
                formatdatetime('mmmm_yyyy', dtData1.Date) + '.DOC';
              try
                if thomologa then
                  CopiaArquivos(DiretorioAtual +
                    'PADRAORESCISAO_HOMOLOGAÇÃO.DOC', tdoc)
                else
                  CopiaArquivos(DiretorioAtual +
                    'PADRAORESCISAO_QUITAÇÃO.DOC', tdoc)
              except
                Screen.cursor := velhoCursor;
                ShowMessage('Feche o Documento no Word Primeiro');
                Quit;
                disconnect;
                exit;
              end;

              // visible := false;
              pFileName := tdoc;

              Documents.OpenOld(pFileName, ConfirmConversions, ReadOnly,
                AddToRecentFiles, PasswordDocument, PasswordTemplate, Revert,
                WritePasswordDocument, WritePasswordTemplate, Format);

              { Documents.Open(pFileName,
                ConfirmConversions,ReadOnly, AddToRecentFiles,
                PasswordDocument, PasswordTemplate,
                Revert,WritePasswordDocument,
                WritePasswordTemplate, Format,encoding,ovisible);
              }
              with objResc do
                begin
                  AFAST := '';

                  if TipoDemi = 'H ' then
                    TipoDemi := 'DISPENSA COM JUSTA CAUSA';
                  if TipoDemi = 'I1' then
                    begin
                      TipoDemi := 'DISPENSA SEM JUSTA CAUSA'; // 01
                      AFAST := '01';
                    end;

                  if TipoDemi = 'B ' then
                    TipoDemi := 'POR CULPA RECÍPROCA OU FORÇA MAIOR';
                  if TipoDemi = 'I3' then
                    begin
                      TipoDemi := 'TERMINO DE CONTRATO A TERMO';
                      AFAST := '04';
                    end;
                  if TipoDemi = 'J ' then
                    TipoDemi := 'PEDIDO DE DEMISSÃO';
                  if TipoDemi = 'L ' then
                    TipoDemi := 'OUTROS MOTIVOS  ';
                  if trim(TipoDemi) = '' then
                    TipoDemi := '         ';
                end;

              try

                RePlace := wdReplaceAll;
                WordApplication1.Selection.Find.ClearFormatting;
                with Selection.Find do
                  begin

                    ClearFormatting;
                    Replacement.ClearFormatting;
                  end;

              except
                ShowMessage('Erro em Preparar para Alteração');
                disconnect;
                exit;
              end;

              // Dedu := 0;
              // bruto := 0;
              With Selection.Find do
                begin
                  Text := '[PIS]';
                  Replacement.Text := objResc.PIS;
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);
                end;

              With Selection.Find do
                begin
                  Text := '[NOME]';
                  Replacement.Text := objResc.NOME;
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);
                end;
              With Selection.Find do
                begin
                  Text := '[CTPS/SERIE]';
                  Replacement.Text := trim(objResc.CTPS) + ' / ' +
                    trim(objResc.SERIE);
                  Forward := true;
                  Wrap := wdFindContinue;
                  // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);
                end;
              With Selection.Find do
                begin
                  Text := '[CPF]';
                  Replacement.Text := objResc.CPF;
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);
                end;
              With Selection.Find do
                begin
                  Text := '[NASC]';
                  Replacement.Text := formatdatetime('dd/mm/yyyy',
                    objResc.NASC);
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[MAE]';
                  Replacement.Text := objResc.MAE;
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);
                end;
              With Selection.Find do
                begin
                  Text := '[SAL_MED]';
                  Replacement.Text := trim(checkfloattostr(objResc.SALMED));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[ADMI]';
                  Replacement.Text := formatdatetime('dd/mm/yyyy',
                    objResc.Admi);
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[AVISO]';
                  if objResc.TipoDemi = 'I3' then
                    Replacement.Text := 'DISPENSA'
                  else
                    Replacement.Text := formatdatetime('dd/mm/yyyy',
                      objResc.Aviso);
                  Forward := true;
                  Wrap := wdFindContinue;
                  // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[DEMI]';
                  Replacement.Text := formatdatetime('dd/mm/yyyy',
                    objResc.Demi);
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[TP_DEMI]';
                  Replacement.Text := objResc.TipoDemi;
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);
                end;
              With Selection.Find do
                begin
                  Text := '[AFAST]';
                  Replacement.Text := objResc.AFAST;
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);
                end;
              With Selection.Find do
                begin
                  Text := '[AVISOINDZ]';
                  Replacement.Text := trim(checkfloattostr(objResc.AVISOINDZ));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[INSS]';
                  Replacement.Text := trim(checkfloattostr(objResc.INSS));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;

              With Selection.Find do
                begin
                  Text := '[DIAS]';
                  Replacement.Text := trim(inttostr(trunc(objResc.DIAS / 8)));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              {
                DataExtendida
              }

              With Selection.Find do
                begin
                  Text := '[SALARIO]';
                  Replacement.Text := trim(checkfloattostr(objResc.SALARIO));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  // Execute := wdReplaceAll;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
               With Selection.Find do
                begin
                  Text := '[SAL_ANT]';
                  Replacement.Text := trim(checkfloattostr(objResc.SALMESANT));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
               With Selection.Find do
                begin
                  Text := '[VL_FEAV]';
                  Replacement.Text := trim(checkfloattostr(objResc.AVISOINDZFERIAS));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
               With Selection.Find do
                begin
                  Text := '[INI_AQUIS]';
                  if objResc.AQUIS_INI <> 0 then
                     Replacement.Text := formatdatetime('dd/mm/yyyy',
                         objResc.AQUIS_INI)
                  else
                    Replacement.Text := ' ';
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
               With Selection.Find do
                begin
                  Text := '[FIM_AQUIS]';
                  if objResc.AQUIS_FIM <> 0 then
                     Replacement.Text := formatdatetime('dd/mm/yyyy',
                         objResc.AQUIS_FIM)
                  else
                    Replacement.Text := ' ';
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
               With Selection.Find do
                begin
                  Text := '[LOCAL_DATA]';
                  Replacement.Text := 'GANDU,'+DataExtendida(objresc.Demi);
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;

              With Selection.Find do
                begin
                  Text := '[INSS_DEC]';
                  Replacement.Text := trim(checkfloattostr(objResc.INSS_DEC));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[QDEC]';
                  // periodos do décimo normal
                  Replacement.Text := trim(inttostr(trunc(objResc.NPERDEC)));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[VL_DEC]';
                  Replacement.Text :=
                    trim(checkfloattostr(objResc.DECIMO + objResc.ADIANTDEC));
                  Forward := true;
                  Wrap := wdFindContinue;
                  // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[HORAS]';
                  Replacement.Text := trim(inttostr(trunc(objResc.HORAS)));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[VL_HORAS]';
                  Replacement.Text := trim(checkfloattostr(objResc.VLRHORAS));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[GRATIF]';
                  Replacement.Text := trim(checkfloattostr(objResc.GRATIF));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[ADIANT]';
                  Replacement.Text := trim(checkfloattostr(objResc.ADIANT));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[QDECI]';
                  if objResc.AVISODEC > 0 then
                    Replacement.Text := trim(inttostr(1))
                  else
                    Replacement.Text := trim(inttostr(0));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;

              With Selection.Find do
                begin
                  Text := '[VL_DECI]';
                  Replacement.Text := trim(checkfloattostr(objResc.AVISODEC));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[IRFONTE]';
                  Replacement.Text := trim(checkfloattostr(objResc.IRFONTE));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[FE_VENC]';
                  Replacement.Text := trim(checkfloattostr(objResc.FERIAS));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[QDOM]';
                  Replacement.Text :=
                    trim(inttostr(trunc(objResc.DOMINGOS / 8)));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[VL_DOMINGO]';
                  Replacement.Text :=
                    trim(checkfloattostr(objResc.VLRDOMINGOS));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[ADNTDEC]';
                  Replacement.Text := trim(checkfloattostr(objResc.ADIANTDEC));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;


              With Selection.Find do
                begin
                  Text := '[FEPR]';
                  Replacement.Text := trim(inttostr(objResc.MMFERIASPROP -objResc.AVISO_MESES));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[VL_FEPR]';
                  Replacement.Text := trim(checkfloattostr(objResc.FERIASPROP));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[VL_FE13]';
                  Replacement.Text := trim(checkfloattostr(objResc.FERIASTERC));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[ANOSINDZ]';
                  Replacement.Text := trim(inttostr(objResc.ANOSINDZ));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[VL_INDEN]';
                  Replacement.Text := trim(checkfloattostr(objResc.VL_INDEN));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;

              objResc.ISIND := 0;
              if cbImposto.Checked then
                objResc.ISIND := ptRound(objResc.SALBASE / 30, 2);

              With Selection.Find do
                begin
                  Text := '[IMPSIND]';
                  Replacement.Text := trim(checkfloattostr(objResc.ISIND));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[FILxDIA]';
                  Replacement.Text := trim(inttostr(objResc.NFILHOS)) + 'x' +
                    trim(inttostr(trunc(objResc.DIASDEMI)));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[SALFAM]';
                  Replacement.Text := trim(checkfloattostr(objResc.SALFAM));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;

              With Selection.Find do
                begin
                  Text := '[VL_112INDEN]';
                  Replacement.Text :=
                    trim(checkfloattostr(ptRound(objResc.VL_INDEN / 12, 2)));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              with objResc do
                begin
                  bruto := AVISOINDZ + SALARIO + SALFAM + VLRHORAS + GRATIF +
                    VLRDOMINGOS + FERIAS + FERIASPROP + FERIASTERC +
                    (DECIMO + ADIANTDEC) + AVISODEC + VL_INDEN + AVISOINDZFERIAS+
                    ptRound(VL_INDEN / 12, 2)
                end;
              with objResc do
                begin
                  Dedu := INSS + INSS_DEC + ADIANT + IRFONTE +
                    ADIANTDEC + ISIND;
                end;
              With Selection.Find do
                begin
                  Text := '[BRUTO]';
                  Replacement.Text := trim(checkfloattostr(bruto));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[DEDU]';
                  Replacement.Text := trim(checkfloattostr(Dedu));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;
              With Selection.Find do
                begin
                  Text := '[LIQUIDO]';
                  Replacement.Text := trim(checkfloattostr(bruto - Dedu));
                  Forward := true;
                  Wrap := wdFindContinue; // Continue;
                  Format := false;
                  MatchCase := false;
                  MatchWholeWord := false;
                  MatchWildcards := false;
                  MatchSoundsLike := false;
                  MatchAllWordForms := false;
                  ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
                    emptyParam, RePlace);

                end;

              SaveChanges := true;
              ActiveDocument.Close(SaveChanges, emptyParam, emptyParam);

            end;

          Quit;

        finally;
          disconnect;
          Screen.cursor := velhoCursor;

        end;

      end;

  except
    Screen.cursor := velhoCursor;
    WordApplication1.Quit;
    WordApplication1.disconnect;
    ShowMessage('Erro na execução');
  end;

end;

procedure TFrmRescisao.tblMovFinBeforePost(DataSet: TDataSet);

begin
  if not Trig_INC_PgRC(DataSet) then
    abort;
  if (DataSet as TDataSet).Name = 'MOV_PGRC' then
    if not Pre_Inc_Mestre(DataSet) then
      abort;
  if (DataSet as TDataSet).Name = 'MOV_FIN' then
    if not Pre_Inc_Det1(DataSet) then
      abort;

  GraveRegistro(DataSet, dmadofinan.PATH_ESCRITOR, (DataSet as TDataSet).Name);
  // nao cria
end;

function TFrmRescisao.Trig_INC_PgRC(DataSet: TDataSet): Boolean;
var
  TMOV_ID: integer;
  ClassTeste: TServerMethods1Client;
  arrayjson: TJSONArray;
  str: string;
  nometabela: string;
begin
  result := true;
  if DataSet.State in [dsInsert] then
    begin
      try
        nometabela := copy(uppercase(DataSet.Name), 1);
        if uppercase(DataSet.Name) = 'MOV_PGRC' then
          nometabela := 'MOV_PGRC.DBF'
        else if uppercase(DataSet.Name) = 'MOV_FIN' then
          nometabela := 'MOV_FIN.DBF'
        else
          begin
            result := false;
            exit;
          end;
        // tid := 1;
        TMOV_ID := 1;
        if (not dmadofinan.SqlConnection1.Connected) then
          dmadofinan.SqlConnection1.Connected := true;
        ClassTeste := TServerMethods1Client.create
          (dmadofinan.SqlConnection1.DBXConnection);
        str := 'Select MAX(MOV_ID)  from ' + nometabela;
        arrayjson := ClassTeste.PesquisaNomes(dmadofinan.UD_SERVER +
          dmadofinan.PATH_ESCRITOR, str, '');
        if (arrayjson.Size > 0) then
          begin
            TMOV_ID := strtoint(arrayjson.Get(0).Value) + 1;
          end;
        if TMOV_ID <> 0 then
          with DataSet do
            FieldbyName('MOV_ID').asInteger := TMOV_ID;

      except
        result := false;
      end;
    end;

end;

function TFrmRescisao.Pre_Inc_Mestre(DataSet: TDataSet): Boolean;
var
  temissor: string;
begin
  result := true;
  if not DataSet.Modified then
    exit;
  if not(DataSet.State in [dsEdit, dsInsert]) then
    exit;
  temissor := Ache_Emissor(DataSet.FieldbyName('CREDITO').asString);
  DataSet.FieldbyName('EMISSOR').asString := temissor;
  if (DataSet.State in [dsInsert]) then
    begin
      DataSet.FieldbyName('TIPO').asString := 'P'
    end;

end;

function TFrmRescisao.Pre_Inc_Det1(DataSet: TDataSet): Boolean;
begin
  result := true;
  // irá funcionar como no pós
  with DataSet do
    begin
      FieldbyName('TP_FIN').AsBoolean := true;
      FieldbyName('TIPO').asString := 'P';
      if FieldbyName('HIST').asString = '' then
        FieldbyName('HIST').asString := 'PAGAMENTO';
      FieldbyName('VENC').AsDateTime := FieldbyName('DATA').AsDateTime;

    end;

end;

procedure TFrmRescisao.tblCtaCentroBeforePost(DataSet: TDataSet);
begin
  if DataSet.State in [dsInsert] then
    with DataSet do
      begin
        FieldbyName('DBCR').asString := 'D';
        GraveRegistro(DataSet, dmadofinan.PATH_ESCRITOR, 'CTACENTR');
      end;
end;

{ TObjRescisao }

constructor TObjRescisao.create;
begin
  // zere todos numericos
  SALBASE := 0;
  SALMED := 0;
  SALARIO := 0;
  GRATIF := 0;
  DIAS := 0;
  ADIANT := 0;
  SALFAM := 0;
  HORAS := 0;
  VLRHORAS := 0;
  DOMINGOS := 0;
  VLRDOMINGOS := 0;

  FGTS := 0; // entra
  MULTAFGTS := 0;

  FGTSMESANTERIOR := 0;

  AVISO_MESES := 0;

  FERIAS := 0;
  FERIASPROP := 0;
  FERIASTERC := 0;
  MMFERIASPROP := 0;

  AVISOINDZFERIAS := 0;
  AVISOINDZFERIASTERC := 0;

  DECIMO := 0;
  NPERDEC := 0;
  ADIANTDEC := 0;
  AVISODEC := 0;
  INSS_DEC := 0;

  IRFONTE := 0;

  NFILHOS := 0;
  DIASDEMI := 0;

  INSS := 0;

  AVISOINDZ := 0;
  SALCONTRIB := 0;
  ISIND := 0;

  ANOSINDZ := 0;
  VL_INDEN := 0;
  SALMESANT := 0;

  SDOSALARIORESC := 0;

end;

{ TREgServico }

constructor TREgServico.create;
begin
  SALARIO := 0;
  GRATIF := 0;
  FGTS := 0;
  FERIAS := 0;
  DECIMO := 0;
  EDUC := 0;
  TERC := 0;
  ADIANT := 0;
  SALFAM := 0;
  INSS := 0;
  CUSTOTOT := 0;
  SALCONTRIB := 0;
  QUANT := 0;
  SALMEDIO := 0;

end;

{ TObjAux }

constructor TObjAux.create;
begin
  VALOR := 0;
  SALMED := 0;
  ADIANT := 0;
  FERIAS_PGRC := 0;
  DECIMO_PGRC := 0;

end;

end.


