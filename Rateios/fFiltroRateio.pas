unit fFiltroRateio;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ActnList, StdCtrls, Mask, ComCtrls, Buttons, ExtCtrls,
  Db, DBctrls, DBGrids, funcoes_obj, // funcoesfiltro,
  funcoes_check, NumEdit, ufuncoes, funcoes_hist, //funcoes,
  funcoes_prev, funcoes_estoque,funcoes_conversao, funcoes_server, Data.Win.ADODB, System.Actions;

type
  TfrmFiltroRateio = class(TForm)
    Panel1: TPanel;
    Label1: TLabel;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    ActionList1: TActionList;
    actionbotaook: TAction;
    CBObjetos: TComboBox;
    QrObjetos: TADODataSet;
    QrInsumos: TADODataSet;
    SpeedButton2: TSpeedButton;
    SpeedButton1: TSpeedButton;
    procedure sbSaidaClick(Sender: TObject);
    // procedure spConsultaClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    // procedure okBotaoClick(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure sbConsultaClick(Sender: TObject);
    procedure spConsultaClick(Sender: TObject);
    procedure tblServicoTpMovSetText(Sender: TField; const Text: String);
    procedure tblServicoTpMovGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblServicoCodSerGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblModeloCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure dtData1Change(Sender: TObject);
    procedure SpeedButton2Click(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);

    private
      { Private declarations }

      oPesquisa: TPesquisa;

      function LancInsumos: Boolean;

    public
      TipoRateio, TpRatParceiros: string;

      adoCusParc: TADODataSet;

      // OrdemCampos : TStringLinhas;

      { Public declarations }
  end;

  TObjDOc = class(TObject)
    tDoc, tnum: string;
  end;

  // funcoes do filtro

function ExisteForm(lClass: TFormClass; var fm_Var): Boolean;

var
  frmFiltroRateio: TfrmFiltroRateio;

implementation

uses u_dmadofinan, FRatAprop, FRatLanc, fRatParceiros;//, FLancDireto; //

{$R *.DFM}

procedure TfrmFiltroRateio.FormCreate(Sender: TObject);
var
  Ano, Mes, Dia: word;

  OBJguarde: TObjDOc;
  tcod: string;

begin

  TipoRateio := '';
  TpRatParceiros := '';
  oPesquisa := TPesquisa.Create(self);

  QrObjetos := DevolveQuery
    ('SELECT DOC, ModAPROP.DESCRI as Descricao, MOD_ID,PROD, TPRATEIO FROM MODAPROP WHERE '
    + ' ( DOC <> '''' )  order by DOC', dmadofinan.PATH_TRABALHO, '',
    QrObjetos);

  with QrObjetos do
    begin
      First;
      CBObjetos.Items.Clear;
      while not eof do
        begin
          OBJguarde := TObjDOc.Create;
          OBJguarde.tDoc := fieldbyName('TPRATEIO').asString;
          OBJguarde.tnum := fieldbyName('PROD').asString;
          CBObjetos.Items.AddObject(fieldbyName('DOC').asString + ' ' +
            fieldbyName('Descricao').asString, OBJguarde);
          next;
        end;
      First;
    end;

  DecodeDate(Date, Ano, Mes, Dia);
  dtData1.Date := EncodeDAte(Ano, Mes, 01);
  dtData2.Date := UltimoDiaMes(Date);
  oPesquisa := TPesquisa.Create(self);
  oPesquisa.Parent := self;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;
  oPesquisa.Top := Panel1.Top + Panel1.Height + 1;
  oPesquisa.width := self.width - 2;
  oPesquisa.Height := self.Height - oPesquisa.Top - 2;

  adoCusParc := TADODataSet.Create(self);

end;

procedure TfrmFiltroRateio.FormDestroy(Sender: TObject);
begin
  oPesquisa.Destroy;
  adoCusParc.Destroy;
end;

procedure TfrmFiltroRateio.sbLimpaFiltroClick(Sender: TObject);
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
              TWinControl(oEdite[i, j]).visible := false;
            end;
    end;

  oPesquisa.LimpaPaginas;

end;

procedure TfrmFiltroRateio.sbSaidaClick(Sender: TObject);
begin
  Close;
end;

procedure TfrmFiltroRateio.FormClose(Sender: TObject; var Action: TCloseAction);

begin
  If ExisteForm(TFrmRatAprop, FrmRatAprop) then
    begin
      FrmRatAprop.show;
      abort;
    end
  else If ExisteForm(TFrmRatLanc, FrmRatLanc) then
    begin
      FrmRatLanc.show;
      abort;
    end
  else

    begin
      Action := caFree;
    end;

  Action := caFree;
end;

function ExisteForm(lClass: TFormClass; var fm_Var): Boolean;
var
  i: integer;
begin
  result := false;
  for i := 0 to Application.MainForm.MdiChildCount - 1 do
    if (Application.MainForm.MdiChildren[i].ClassType = lClass) and
      (Assigned(TForm(fm_Var))) and
      (TForm(fm_Var).Name = Application.MainForm.MdiChildren[i].Name) Then
      result := true;

end;

procedure TfrmFiltroRateio.sbConsultaClick(Sender: TObject);
var
  velhoCursor: TCursor;
begin

  TipoRateio := '';
  if (CBObjetos.ItemIndex > -1) then
    TipoRateio := TObjDOc(CBObjetos.Items.Objects[CBObjetos.ItemIndex]).tDoc;

  if TipoRateio = '2' then
    begin
      _OpenWindow(TFrmRatLanc, FrmRatLanc);
    end;
  if TipoRateio = '4' then
    begin
    //  _OpenWindow(TFrmLancDireto, FrmLancDireto);
    end;

  if (TipoRateio = '1') then
    begin
      _OpenWindow(TFrmRatAprop, FrmRatAprop);

    end;

  if TipoRateio = '3' then
    begin
      velhoCursor := Screen.Cursor;
      Screen.Cursor := crHourGlass;
      LancInsumos;
      _OpenWindow(TFrmRatParceiros, FrmRatParceiros);
      Screen.Cursor := velhoCursor;
    end;

end;

procedure TfrmFiltroRateio.spConsultaClick(Sender: TObject);

var
  linhas, numcol, i: integer;
  ind, indcontrol, ind2: integer;

begin

end;

procedure TfrmFiltroRateio.tblServicoTpMovSetText(Sender: TField;
  const Text: String);
begin
  (Sender as TFloatField).asInteger := TipoMovTpMov(Text);

end;

procedure TfrmFiltroRateio.tblServicoTpMovGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
begin
  Text := Uppercase(TipoMovDesc((Sender as TFloatField).asInteger));

end;

procedure TfrmFiltroRateio.tblServicoCodSerGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
var
  i: integer;
begin

  Text := ServicoDesc((Sender as TStringField).value)
end;

procedure TfrmFiltroRateio.tblModeloCodGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
var
  i: integer;
begin

  Text := ModeloDesc((Sender as TStringField).value)
end;

function TfrmFiltroRateio.LancInsumos: Boolean;
var
  tDoc: string;
  bMark: TBytes;
  objAtualiza: TAtualizaEstoque;
begin

  if dtData2.Date < strtodate('01/07/2003') then
    begin
      showmessage
        ('M.Libanio não Pode Rever os Insumos Lançados Antes de 01/07/2003');
      exit;
    end;


  // dmTrab.tblCusPArc.Active := false;

  tDoc := 'OBJ3';

  tDoc := copy(frmFiltroRateio.CBObjetos.Items
    [frmFiltroRateio.CBObjetos.ItemIndex], 1, 4); // 'OBJ3';
  if tDoc <> 'OBJ3' then
    begin
      showmessage(tDoc + '??????');
      exit;
    end;

  adoCusParc := DevolveQuery('SELECT * FROM CUSPARC WHERE (DOC = ''' + tDoc +
    ''') ' + ' AND (DATA BETWEEN  CTOD(''' + FormatDateTime('mm/dd/yyyy',
    dtData1.DateTime) + ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
    dtData2.DateTime) + ''') )ORDER BY DOC,DATA', dmadofinan.PATH_TRABALHO, '',
    adoCusParc);

  with adoCusParc do // dmTrab.tblCusPArc do
    begin
      while (not eof) and (fieldbyName('DOC').asString = tDoc) and
        (fieldbyName('DATA').asDateTime <= dtData2.DateTime) and
        (fieldbyName('DATA').asDateTime >= dtData1.DateTime) do
        begin
          DeleteRegistro(adoCusParc, dmadofinan.PATH_TRABALHO, 'CUSPARC');
          delete;
        end;
    end;

  try
    objAtualiza := TAtualizaEstoque.Create(self);
  except
    begin
      showmessage('Não é possível Abrir com exclusividade as Tabelas Estoque');
      exit;
    end;
  end;

  objAtualiza.AtualizePeriodo(trunc(dtData1.DateTime), trunc(dtData2.DateTime));
  objAtualiza.Destroy;

  QrInsumos := DevolveQuery
    ('Select SETOR, GLEBA, COD , PROD, SUM(QUANT_FR) as TOTQFr,' +
    'SUM(QUANT_PA) as TOTQPa, SUM(VLR_FR) as TotVLR_FR' +
    ',SUM(VLR_PA) as TotVLR_PA FROM MOVEST ' + ' where ' +
    ' (QUANT_PA <> 0 ) and ' + ' (TIPO =  ''S'' ) and ' +
    ' (DATA BETWEEN  CTOD(''' + FormatDateTime('mm/dd/yyyy', dtData1.DateTime) +
    ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy', dtData2.DateTime) +
    ''') ) ' + ' group by Setor,Gleba,PROD,Cod' +
    ' order by Setor,Gleba,PROD,Cod', dmadofinan.PATH_TRABALHO, '', QrInsumos);

  with QrInsumos do
    begin
      if RecordCount = 0 then
        exit;

      First;
      while not eof do
        begin
          if fieldbyName('TOTQFr').asFloat <> 0 then
            begin
              adoCusParc.Append;
              adoCusParc.fieldbyName('DATA').asDateTime := dtData2.DateTime;
              adoCusParc.fieldbyName('DOC').asString := tDoc;
              adoCusParc.fieldbyName('CENTRO').asString :=
                fieldbyName('GLEBA').asString;
              adoCusParc.fieldbyName('SETOR').asString :=
                fieldbyName('SETOR').asString;
              adoCusParc.fieldbyName('PARC').asString := 'N';
              adoCusParc.fieldbyName('PROD').asString :=
                fieldbyName('PROD').asString;
              adoCusParc.fieldbyName('HIST').asString :=
                trim(floattoStrf(fieldbyName('TOTQFr').asFloat, ffNumber, 12, 2)
                ) + ' ' + trim(EstoqueUnid(fieldbyName('COD').asString)) + ' ' +
                trim(EstoqueDesc(fieldbyName('COD').asString));
              adoCusParc.fieldbyName('SETOR_CRE').asString :=
                fieldbyName('SETOR').asString;;
              adoCusParc.fieldbyName('QUANT').asFloat :=
                fieldbyName('TOTQFR').asFloat;
              adoCusParc.fieldbyName('VALOR').asFloat :=
                fieldbyName('TOTVLR_FR').asFloat;
              GraveRegistro(adoCusParc, dmadofinan.PATH_TRABALHO, 'CUSPARC');
              adoCusParc.Post;
            end;
          if fieldbyName('TOTQPA').asFloat <> 0 then
            begin
              adoCusParc.Append;
              adoCusParc.fieldbyName('DATA').asDateTime := dtData2.DateTime;
              adoCusParc.fieldbyName('DOC').asString := tDoc;
              adoCusParc.fieldbyName('CENTRO').asString :=
                fieldbyName('GLEBA').asString;
              adoCusParc.fieldbyName('SETOR').asString :=
                fieldbyName('SETOR').asString;
              adoCusParc.fieldbyName('PARC').asString := 'P';
              adoCusParc.fieldbyName('PROD').asString :=
                fieldbyName('PROD').asString;
              adoCusParc.fieldbyName('HIST').asString :=
                trim(floattoStrf(fieldbyName('TOTQPA').asFloat, ffNumber, 12, 2)
                ) + ' ' + trim(EstoqueUnid(fieldbyName('COD').asString)) + ' ' +
                trim(EstoqueDesc(fieldbyName('COD').asString));
              adoCusParc.fieldbyName('SETOR_CRE').asString :=
                fieldbyName('SETOR').asString;
              adoCusParc.fieldbyName('QUANT').asFloat :=
                fieldbyName('TOTQPA').asFloat;
              adoCusParc.fieldbyName('VALOR').asFloat :=
                fieldbyName('TOTVLR_PA').asFloat;
              GraveRegistro(adoCusParc, dmadofinan.PATH_TRABALHO, 'CUSPARC');
              adoCusParc.Post;
            end;
          next;
        end;
      //Close;
    end;
end;

procedure TfrmFiltroRateio.dtData1Change(Sender: TObject);
begin
  dtData2.Date := UltimoDiaMes(dtData1.Date);
end;

procedure TfrmFiltroRateio.SpeedButton2Click(Sender: TObject);
begin
  TpRatParceiros := '2';
  _OpenWindow(TFrmRatParceiros, FrmRatParceiros);
end;

procedure TfrmFiltroRateio.SpeedButton1Click(Sender: TObject);
begin
  TpRatParceiros := '1';
  _OpenWindow(TFrmRatParceiros, FrmRatParceiros);
end;

end.
