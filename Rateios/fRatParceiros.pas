unit fRatParceiros;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, Mask, ExtCtrls, Buttons, DB, DBCtrls, funcoesFiltro,
  ComCtrls, funcoes_estoque, funcoes_conversao, ufuncoes, NumEdit,
  funcoes_server,
  Data.Win.ADODB;

type

  TListFin = record
    List: TList;
    sdo: double;
    deb: double;
    cre: double;
  end;

  TfrmRatParceiros = class(TForm)
    Panel1: TPanel;
    Label1: TLabel;
    sbExecRateio: TSpeedButton;
    sbMostraRateio: TSpeedButton;
    Label5: TLabel;
    cbSetores: TComboBox;
    Label7: TLabel;
    SBLancamento: TSpeedButton;
    dtData2: TDateTimePicker;
    dtData1: TDateTimePicker;
    Label8: TLabel;
    QrFecha: TADODataSet;
    Label9: TLabel;
    cbProduto: TComboBox;
    edPreco: TEditNum;
    procedure sbExecRateioClick(Sender: TObject);
    procedure sbMostraRateioClick(Sender: TObject);
    procedure cbSetoresEnter(Sender: TObject);
    procedure cbCentroEnter(Sender: TObject);
    procedure SBLancamentoClick(Sender: TObject);
    procedure dtData1Change(Sender: TObject);
    procedure dtData2Change(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    // procedure sbTransfClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    function ListaParc(tipomov: string; Data1, Data2: TDateTime;
      Lista: Tstrings): TListFin;

    private
      valor: TFloatField;
      { Private declarations }
      function PegNomedoProduto(tcod: string): String;
    public
      { Public declarations }
  end;

  TObjGleba = class(TObject)
    // tcod : string;
    Quant_FR: double;
    Quant_PA: double;
    Quant_RI: double;
    setor: string;
  end;

  TObjDoc = class(TObject)
    tDoc: string;
    tnum: string;
    // tunid : string;

  end;

  TObjBmark = class(TObject)
    bmark: TBytes;
  end;

var
  frmRatParceiros: TfrmRatParceiros;

implementation

uses u_dmadofinan, fshowrateio, fCustoParc, ffiltroRateio; // PegLista

{$R *.DFM}

procedure TfrmRatParceiros.sbExecRateioClick(Sender: TObject);
var
  // data1,data2 : TDateTime;
  tvalor, totProd, resto, maiorvalor, resto100: double;

  tDoc: string;
  // dia,mes,ano:word;
  objGleba: TObjGleba;
  tGlebas: Tstrings;
  tamgle, i, ind: integer;
  bmark: TBytes;
  tsetor, tcentro, thist, tproduto, tdescprod, tunidprod: string;
  adoCusparc, adoproduto: TADODataSet;

  str: string;

begin

  try
    tvalor := edPreco.NumVal;
  except
    ShowMessage('Redigite Preço Produto ');
    exit;
  end;
  tDoc := 'OBJRI';
  if tvalor = 0 then
    exit;

  tsetor := '';
  if (cbSetores.ItemIndex > -1) then
    tsetor := TObjDoc(cbSetores.Items.Objects[cbSetores.ItemIndex]).tDoc;

  tproduto := '';
  tdescprod := '';
  tunidprod := '';
  if (cbProduto.ItemIndex > -1) then
    begin
      tproduto := TObjDoc(cbProduto.Items.Objects[cbProduto.ItemIndex]).tDoc;
      tdescprod := cbProduto.Items.Strings[cbProduto.ItemIndex];
      tunidprod := TObjDoc(cbProduto.Items.Objects[cbProduto.ItemIndex]).tnum;
    end
  else
    begin
      ShowMessage('Produto Não Selecionao');
      exit;
    end;

  adoCusparc := TADODataSet.Create(self);
  adoCusparc := DevolveQuery('SELECT * FROM CUSPARC WHERE (DOC = ''' + tDoc +
    ''') ' + ' AND (DATA BETWEEN  CTOD(''' + FormatDateTime('mm/dd/yyyy',
    dtData1.DateTime) + ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
    dtData2.DateTime) + ''') )ORDER BY DOC,DATA', dmadofinan.PATH_TRABALHO, '',
    adoCusparc);

  with adoCusparc do
    begin
      while (not eof) do
        begin
          if (tproduto <> '') and (tproduto <> FieldbyName('PROD').asString)
          then
            begin
              next;
              continue;
            end;

          if tsetor = '' then
            begin
              DeleteRegistro(adoCusparc, dmadofinan.PATH_TRABALHO, 'CUSPARC');
              delete;
            end
          else if (tsetor = FieldbyName('SETOR').asString) then
            begin
              DeleteRegistro(adoCusparc, dmadofinan.PATH_TRABALHO, 'CUSPARC');
              delete;
            end
          else
            next;
        end;
    end;

  if tvalor = 0 then
    exit;

  tGlebas := TStringList.Create;
  totProd := 0;
  tGlebas.Clear;
  adoproduto := TADODataSet.Create(self);
  adoproduto := DevolveQuery('SELECT * FROM PRODUTO WHERE  ' +
    ' (DATAP BETWEEN  CTOD(''' + FormatDateTime('mm/dd/yyyy',
    frmFiltroRAteio.dtData1.DateTime) + ''') AND ' + ' CTOD(''' +
    FormatDateTime('mm/dd/yyyy', frmFiltroRAteio.dtData2.DateTime) +
    ''') )ORDER BY DATAP ', dmadofinan.PATH_TRABALHO, '', adoproduto);

  with adoproduto do
    begin
      while (not eof) do
        begin
          if (tsetor <> '') and (tsetor <> FieldbyName('SETOR').asString) then
            begin
              next;
              continue;
            end;
          if (tproduto <> '') and (tproduto <> FieldbyName('PROD').asString)
          then
            begin
              next;
              continue;
            end;
          totProd := totProd + (FieldbyName('QUANT_FR').asFloat +
            FieldbyName('QUANT_PA').asFloat + FieldbyName('QUANT_RI').asFloat);
          i := tGlebas.IndexOf(FieldbyName('GLEBA').asString);
          if i = -1 then
            begin
              objGleba := TObjGleba.Create;
              objGleba.setor := '';
              objGleba.Quant_FR := 0;
              objGleba.Quant_PA := 0;
              tGlebas.AddObject(FieldbyName('GLEBA').asString, objGleba);
              i := (tGlebas.Count - 1);
            end
          else
            objGleba := TObjGleba(tGlebas.Objects[i]);

          objGleba.setor := FieldbyName('SETOR').asString;
          objGleba.Quant_FR := objGleba.Quant_FR +
            FieldbyName('QUANT_FR').asFloat;
          objGleba.Quant_PA := objGleba.Quant_PA + FieldbyName('QUANT_PA')
            .asFloat + FieldbyName('QUANT_RI').asFloat;
          objGleba.Quant_RI := objGleba.Quant_RI +
            FieldbyName('QUANT_RI').asFloat;

          tGlebas.Objects[i] := objGleba;
          next;

        end;
    end;
  adoproduto.Destroy;

  for i := 0 to (tGlebas.Count - 1) do
    begin
      objGleba := TObjGleba(tGlebas.Objects[i]);
      if (objGleba.Quant_RI <> 0) then
        begin
          adoCusparc.Append;
          adoCusparc.FieldbyName('DATA').AsDateTime := dtData2.DateTime;
          adoCusparc.FieldbyName('DOC').asString := tDoc;
          adoCusparc.FieldbyName('CENTRO').asString := tGlebas.Strings[i];
          adoCusparc.FieldbyName('SETOR').asString := objGleba.setor;
          adoCusparc.FieldbyName('PARC').asString := 'P';
          adoCusparc.FieldbyName('PROD').asString := tproduto;
          adoCusparc.FieldbyName('HIST').asString := 'Remun. Invest. ' +
            floattostr(objGleba.Quant_RI) + ' ' + tunidprod + ' de ' +
            tdescprod;
          adoCusparc.FieldbyName('VALOR').asFloat :=
            (objGleba.Quant_RI * (tvalor / 15));
          GraveRegistro(adoCusparc, dmadofinan.PATH_TRABALHO, 'CUSPARC');
          adoCusparc.Post;
        end;
    end;

  tGlebas.Free;

  str := 'Select doc,data,setor,prod,sum(valor) as totvalor,sum(baserat) as totquant from CUSPARC '
    + ' WHERE (DATA BETWEEN  CTOD(''' + FormatDateTime('mm/dd/yyyy',
    dtData1.DateTime) + ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
    dtData2.DateTime) + ''') ) ' + ' and (DOC = ''' + tDoc + ''') ';
  if (tsetor <> '') then
    str := str + 'AND (SETOR = ''' + tsetor + ''') ';
  if (tproduto <> '') then
    str := str + 'AND (PROD = ''' + tproduto + ''') ';
  str := str + ' Group by doc,data,setor,prod';

  FrmVerRateio.QrTotRateio := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    FrmVerRateio.QrTotRateio);

  str := 'Select doc,data,setor,centro,parc,valor, baserat  from CUSPARC ' +
    ' WHERE (DATA BETWEEN  CTOD(''' + FormatDateTime('mm/dd/yyyy',
    dtData1.DateTime) + ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
    dtData2.DateTime) + ''') ) ' + ' and (DOC = ''' + tDoc + ''') ';
  if (tsetor <> '') then
    str := str + 'AND (SETOR = ''' + tsetor + ''') ';
  if (tproduto <> '') then
    str := str + 'AND (PROD = ''' + tproduto + ''') ';


  FrmVerRateio.QrRateio := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    FrmVerRateio.QrRateio);

  FrmVerRateio.show;

end;

procedure TfrmRatParceiros.sbMostraRateioClick(Sender: TObject);
var
  tvalor, totProd, resto, maiorvalor: double;

  tDoc, tsetor, tcentro, tproduto: string;
  str: string;
begin

  tDoc := copy(frmFiltroRAteio.cbObjetos.Items
    [frmFiltroRAteio.cbObjetos.ItemIndex], 1, 4);
  tproduto := TObjDoc(frmFiltroRAteio.cbObjetos.Items.Objects
    [frmFiltroRAteio.cbObjetos.ItemIndex]).tnum;

  tsetor := '';
  if (cbSetores.ItemIndex > -1) then
    tsetor := TObjDoc(cbSetores.Items.Objects[cbSetores.ItemIndex]).tDoc;

  str := 'Select doc,data,setor,prod,sum(valor) as totvalor,sum(baserat) as totquant from CUSPARC '
    + ' WHERE (DATA BETWEEN  CTOD(''' + FormatDateTime('mm/dd/yyyy',
    dtData1.DateTime) + ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
    dtData2.DateTime) + ''') ) ' + ' and (DOC = ''' + tDoc + ''') ';
  if (tsetor <> '') then
    str := str + 'AND (SETOR = ''' + tsetor + ''') ';
  if (tproduto <> '') then
    str := str + 'AND (PROD = ''' + tproduto + ''') ';
  str := str + ' Group by doc,data,setor,prod';

  try
    FrmVerRateio.QrTotRateio := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      FrmVerRateio.QrTotRateio);
  except
    ShowMessage('Não Tem Registro???');
  end;
  str := 'Select doc,data,setor,centro,parc,valor, baserat  from CUSPARC ' +
    ' WHERE (DATA BETWEEN  CTOD(''' + FormatDateTime('mm/dd/yyyy',
    dtData1.DateTime) + ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
    dtData2.DateTime) + ''') ) ' + ' and (DOC = ''' + tDoc + ''') ';
  if (tsetor <> '') then
    str := str + 'AND (SETOR = ''' + tsetor + ''') ';
  if (tproduto <> '') then
    str := str + 'AND (PROD = ''' + tproduto + ''') ';


  FrmVerRateio.QrRateio := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    FrmVerRateio.QrRateio);

  with FrmVerRateio do
    begin

      show;
    end;

end;

procedure TfrmRatParceiros.cbSetoresEnter(Sender: TObject);
var
  guarde: TObjDoc;
begin
  with Sender as TComboBox do
    begin
      if (Items.Count > 0) then
        exit;
      dmadofinan.AtualQuery('SETORES');

      with dmadofinan.QrSetores do
        begin
          First;
          while not eof do
            begin
              { if not(FieldbyName('FIM').isnull) then
                begin
                next;
                continue;
                end;
                if (FieldbyNamESC').isnull) then
                begin
                next;
                continue;
                end; }
              guarde := TObjDoc.Create;
              guarde.tDoc := FieldbyName('COD').asString;
              Items.AddObject(FieldbyName('COD').asString + ' ' +
                FieldbyName('DESCRI').asString, guarde);
              next;
            end;
          First;
        end;
    end;

end;

procedure TfrmRatParceiros.cbCentroEnter(Sender: TObject);
var
  guarde: TObjDoc;
  tsetor: string;
begin
  if cbSetores.ItemIndex = -1 then
    begin
      exit;
    end;

  with Sender as TComboBox do
    begin
      if (Items.Count > 0) then
        exit;
      guarde := TObjDoc(cbSetores.Items.Objects[cbSetores.ItemIndex]);
      tsetor := guarde.tDoc;
      dmadofinan.AtualQuery('GLEBAS');
      with dmadofinan.QrGlebas do
        begin
          while (not eof) and (FieldbyName('SETOR').asString = tsetor) do
            begin
              if (fieldbyName('FIM').asDateTime > strtodate('01/01/1900')) then
                begin
                  next;
                  continue;
                end;
              guarde := TObjDoc.Create;
              guarde.tDoc := FieldbyName('COD').asString;
              Items.AddObject(FieldbyName('COD').asString + ' ' +
                FieldbyName('DESCRI').asString, guarde);
              next;
            end;
        end;
    end;

end;

procedure TfrmRatParceiros.SBLancamentoClick(Sender: TObject);
var
  tsetor, tcentro: string;
  campos: Tstrings;
  Lista: TListFin;
  str : string;
  data1,data2 : TDate;
begin

  tsetor := '';
  if (cbSetores.ItemIndex > -1) then
    tsetor := TObjDoc(cbSetores.Items.Objects[cbSetores.ItemIndex]).tDoc;

  tcentro := '';
  // if (cbCentro.ItemIndex > - 1)  then
  // tcentro := TobjDoc(cbCentro.Items.Objects[cbCentro.ItemIndex]).tdoc;


  Data2 := dtData2.DateTime;
  if dtData2.DateTime = 0 then
     Data2 := dtData1.DateTime;
  if dtData1.DateTime = 0 then
    exit;
  Data1 := dtData1.DateTime;


//frmCustoParc.oFiltro
 str :=  'SELECT * FROM RECPARC WHERE ' +
        ' (DATA BETWEEN  CTOD(''' + FormatDateTime('mm/dd/yyyy', Data1) +
        ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy', Data2) + ''')) AND (PARC=''P'') ';
   if tsetor <> '' then
      str := str + ' AND (SETOR = '''+tsetor+''') ';
   if tcentro <> '' then
      str := str + ' AND (CENTRO = '''+tcentro+''') ';


  frmCustoParc.oFiltro.oTable := DevolveQuery(str,
        dmadofinan.PATH_TRABALHO, '', frmCustoParc.oFiltro.oTable);
  frmCustoParc.TotEnt := 0;
  with frmCustoParc.oFiltro.oTable do
  begin
      while not eof do
      begin
         frmCustoParc.TotEnt := frmCustoParc.TotEnt + FieldByName('VALOR').AsFloat;
         Next;
      end;
      First;
  end;


  str :=  'SELECT * FROM CUSPARC WHERE ' +
        ' (DATA BETWEEN  CTOD(''' + FormatDateTime('mm/dd/yyyy', Data1) +
        ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy', Data2) + ''')) AND (PARC=''P'') ';
   if tsetor <> '' then
      str := str + ' AND (SETOR = '''+tsetor+''') ';
   if tcentro <> '' then
      str := str + ' AND (CENTRO = '''+tcentro+''') ';


  frmCustoParc.oFiltro2.oTable := DevolveQuery(str,
        dmadofinan.PATH_TRABALHO, '', frmCustoParc.oFiltro2.oTable);

  frmCustoParc.TotSai := 0;
  with frmCustoParc.oFiltro2.oTable do
  begin
      while not eof do
      begin
         frmCustoParc.TotSai := frmCustoParc.TotSai + FieldByName('VALOR').AsFloat;
         Next;
      end;
      First;
  end;





{  campos := TStringList.Create;
  if tsetor <> '' then
    campos.Add('SETOR=' + tsetor);
  if tcentro <> '' then
    campos.Add('CENTRO=' + tcentro);

  campos.Add('PARC=P');

   tset := PegLista(Lista, 'SETOR');
  tcentro := PegLista(Lista, 'CENTRO');
  thist := PegLista(Lista, 'HIST');
  tparc := PegLista(Lista, 'PARC');
  adoCusparc := TADODataSet.Create(self);
  if tipomov = 'D' then
    // with dmTrab.tblCusParc do
    begin

      adoCusparc := DevolveQuery('SELECT * FROM CUSPARC WHERE ' +
        ' (DATA BETWEEN  CTOD(''' + FormatDateTime('mm/dd/yyyy', Data1) +
        ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy', Data2) + ''') ',
        dmadofinan.PATH_TRABALHO, '', adoCusparc);
      with adoCusparc do
        begin
          while not(eof = true) do
            begin
              if (tparc <> '') and
                (not CondicaoValida(tparc, FieldbyName('PARC').asString)) then
                begin
                  next;
                  continue;
                end;
              if (thist <> '') and
                (not CondicaoValida(thist, FieldbyName('HIST').asString)) then
                begin
                  next;
                  continue;
                end;
              if (tset <> '') and
                (not CondicaoValida(tset, FieldbyName('SETOR').asString)) then
                begin
                  next;
                  continue;
                end;
              if (tcentro <> '') and
                (not CondicaoValida(tcentro, FieldbyName('CENTRO').asString))
              then
                begin
                  next;
                  continue;
                end;
              objMark := TObjBmark.Create;
              objMark.bmark := GetBookMark;
              result.List.Add(objMark);
              result.sdo := result.sdo + FieldbyName('VALOR').asFloat;
              next;
            end;
        end;
    end
  else
    begin
      // with dmTrab.tblRecParc do



  Lista := ListaParc('C', dtData1.DateTime, dtData2.DateTime, campos);
 // frmCustoParc.oFiltro;
  frmCustoParc.TotEnt := Lista.sdo;
  Lista := ListaParc('D', dtData1.DateTime, dtData2.DateTime, campos);
 // frmCustoParc.oFiltro2;//ListRecord := Lista.List;
  frmCustoParc.TotSai := Lista.sdo;
  campos.Free;   }
  frmCustoParc.ShowModal;

end;

procedure TfrmRatParceiros.dtData1Change(Sender: TObject);
begin
  dtData2.Date := UltimoDiaMes(dtData1.Date);
end;

procedure TfrmRatParceiros.dtData2Change(Sender: TObject);
begin
  // dtData1.MaxDate := TdateTimePicker(Sender).DateTime;
end;

procedure TfrmRatParceiros.FormActivate(Sender: TObject);
begin
end;

{ procedure TfrmVelhoRateio.sbTransfClick(Sender: TObject);
  var

  tdoc : string;
  begin

  tdoc := 'OBJTRANSF';

  with dmTrab.tblRecPArc do
  begin
  if active = false then active := true;
  IndexDefs.Update;
  IndexName := 'RPR2';
  SetKey;
  FieldbyName('DOC').AsString := tdoc;
  FieldbyName('DATA').AsDateTime := dtData1.DateTime;
  GotoNearest;
  while (not eof) and (FieldbyName('DOC').AsString = tdoc)
  and (FieldbyName('DATA').asDateTime <= dtData2.DateTime)
  and (FieldbyName('DATA').asDateTime >= dtData1.DateTime)
  do
  begin
  delete;
  end;
  end;

  with qrFecha do
  begin
  Close;
  Params.Clear;
  Params.CreateParam(ftDate,'PDATA1',ptunKnown);
  Params.CreateParam(ftDate,'PDATA2',ptunKnown);
  With SQL do
  begin
  Clear;
  Add('Select * from PFECHA');
  Add(' where (DATA >= :PDATA1)');
  Add(' and (DATA <= :PDATA2)');
  Add(' and trim(FIRMA) = ''01''');
  end;
  ParambyName('PDATA1').AsDateTime := dtData1.DateTime;
  ParambyName('PDATA2').AsDAteTime := dtData2.DateTime;
  Open;
  first;
  while not eof = true do
  begin
  dmtrab.tblrecParc.Append;
  dmTrab.tblRecPArc.FieldByName('DATA').asDateTime := FieldByName('DATA').asDateTime;
  dmTrab.tblRecPArc.FieldByName('DOC').asString := tdoc;
  dmTrab.tblRecPArc.FieldByName('PARC').asString := 'P';
  dmTrab.tblRecPArc.FieldByName('CENTRO').asString := FieldByName('GLEBA').asString;
  dmTrab.tblRecPArc.FieldByName('SETOR').asString  := FieldByName('SETOR').asString;
  dmTrab.tblRecPArc.FieldByName('HIST').asString  := 'S/Credito Fecha de '+PegNomedoProduto(FieldByName('PROD').asString);
  dmTrab.tblRecPArc.FieldByName('QUANT').asFloat  := FieldByName('QUANT').asFloat;
  dmTrab.tblRecPArc.FieldByName('VALOR').asFloat := FieldByName('VALOR').asFloat;
  dmtrab.tblrecParc.Post;
  Next;
  end;
  Close;
  end;





  end; }

function TfrmRatParceiros.PegNomedoProduto(tcod: string): String;
var
  i: integer;
begin
  result := '';
  for i := 0 to (cbProduto.Items.Count - 1) do
    begin
      if TObjDoc(cbProduto.Items.Objects[i]).tDoc = tcod then
        begin
          result := cbProduto.Items.Strings[i];
          break;
        end;
    end;

end;

procedure TfrmRatParceiros.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := CAFree;
end;

procedure TfrmRatParceiros.FormCreate(Sender: TObject);
var
  ano, mes, dia: word;
  guarde: TObjDoc;

begin
  if frmFiltroRAteio.TpRatParceiros <> '1' then
    begin
      edPreco.visible := false;
      cbProduto.visible := false;
      Label7.visible := false;
      Label9.visible := false;
      sbExecRateio.visible := false;
      if frmFiltroRAteio.cbObjetos.ItemIndex < 0 then
        sbMostraRateio.enabled := false;
    end
  else
    begin

      sbMostraRateio.visible := false;
      SBLancamento.visible := false;
    end;

  Application.CreateForm(TfrmVerRateio, FrmVerRateio);
  // Application.CreateForm(TfrmModAprop,frmModAprop);
  Application.CreateForm(TfrmCustoParc, frmCustoParc);

  { DecodeDate(Date,Ano,Mes,Dia);
    // inicio safra
    Dia := 1;
    dtData1.DateTime := EncodeDate(Ano,Mes,Dia);
    inc(Mes,1);
    if mes > 12 then
    begin
    INC(Ano,1);
    mes := 1;
    end;
    dtData2.DateTime := EncodeDate(Ano,Mes,Dia) - 1; }
  dtData1.DateTime := frmFiltroRAteio.dtData1.DateTime;
  dtData2.DateTime := frmFiltroRAteio.dtData2.DateTime;

  cbProduto.Items.Clear;
  dmadofinan.AtualQuery('CATPROD');
  with dmadofinan.QrCatProd do
    begin
      First;
      while not eof do
        begin
          guarde := TObjDoc.Create;
          guarde.tDoc := FieldbyName('COD').asString;
          guarde.tnum := FieldbyName('UNID_BENE').asString;
          cbProduto.Items.AddObject(FieldbyName('DESCRI').asString, guarde);
          next;
        end;
      First;
    end;
  if cbProduto.Items.Count > 0 then
    cbProduto.ItemIndex := 0;

end;

procedure TfrmRatParceiros.FormDestroy(Sender: TObject);
begin
  FrmVerRateio.Destroy;

  frmCustoParc.Destroy;
end;


// diretamente do funcoespesq em nov/2013

function TfrmRatParceiros.ListaParc(tipomov: string; Data1, Data2: TDateTime;
  Lista: Tstrings): TListFin;
var
  ano, mes, dia: word;
  tset, tcentro, thist, tparc: string;
  // VetSetores : array of TSetor;
  adoCusparc: TADODataSet;
  objMark: TObjBmark;
begin
  result.List := TList.Create;
  result.List.Clear;
  result.sdo := 0;
  if Data2 = 0 then
    Data2 := Data1;
  if Data1 = 0 then
    exit;

  { DecodeDate(Data2,Ano,Mes,Dia);
    Dia   := 1;
    Data1 := EncodeDate(Ano,Mes,Dia); }

  tset := PegLista(Lista, 'SETOR');
  tcentro := PegLista(Lista, 'CENTRO');
  thist := PegLista(Lista, 'HIST');
  tparc := PegLista(Lista, 'PARC');
  adoCusparc := TADODataSet.Create(self);
  if tipomov = 'D' then
    // with dmTrab.tblCusParc do
    begin

      adoCusparc := DevolveQuery('SELECT * FROM CUSPARC WHERE ' +
        ' (DATA BETWEEN  CTOD(''' + FormatDateTime('mm/dd/yyyy', Data1) +
        ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy', Data2) + ''') ',
        dmadofinan.PATH_TRABALHO, '', adoCusparc);
      with adoCusparc do
        begin
          while not(eof = true) do
            begin
              if (tparc <> '') and
                (not CondicaoValida(tparc, FieldbyName('PARC').asString)) then
                begin
                  next;
                  continue;
                end;
              if (thist <> '') and
                (not CondicaoValida(thist, FieldbyName('HIST').asString)) then
                begin
                  next;
                  continue;
                end;
              if (tset <> '') and
                (not CondicaoValida(tset, FieldbyName('SETOR').asString)) then
                begin
                  next;
                  continue;
                end;
              if (tcentro <> '') and
                (not CondicaoValida(tcentro, FieldbyName('CENTRO').asString))
              then
                begin
                  next;
                  continue;
                end;
              objMark := TObjBmark.Create;
              objMark.bmark := GetBookMark;
              result.List.Add(objMark);
              result.sdo := result.sdo + FieldbyName('VALOR').asFloat;
              next;
            end;
        end;
    end
  else
    begin
      // with dmTrab.tblRecParc do

      adoCusparc := DevolveQuery('SELECT * FROM RECPARC WHERE ' +
        ' (DATA BETWEEN  CTOD(''' + FormatDateTime('mm/dd/yyyy', Data1) +
        ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy', Data2) + ''') ',
        dmadofinan.PATH_TRABALHO, '', adoCusparc);
      with adoCusparc do
        begin
          while not(eof = true) do
            begin
              if (tparc <> '') and
                (not CondicaoValida(tparc, FieldbyName('PARC').asString)) then
                begin
                  next;
                  continue;
                end;
              if (thist <> '') and
                (not CondicaoValida(thist, FieldbyName('HIST').asString)) then
                begin
                  next;
                  continue;
                end;
              if (tset <> '') and
                (not CondicaoValida(tset, FieldbyName('SETOR').asString)) then
                begin
                  next;
                  continue;
                end;
              if (tcentro <> '') and
                (not CondicaoValida(tcentro, FieldbyName('CENTRO').asString))
              then
                begin
                  next;
                  continue;
                end;
              objMark := TObjBmark.Create;
              objMark.bmark := GetBookMark;
              result.List.Add(objMark);
              result.sdo := result.sdo + FieldbyName('VALOR').asFloat;
              next;
            end;
        end;

    end;
end;

end.
