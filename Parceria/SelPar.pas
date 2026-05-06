unit SelPar;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  SELREL, DB, StdCtrls, Buttons, ExtCtrls, Mask, //
  ufuncoes, //dbfuncoes,
  ntableAdo,
  ADODB, funcoes_server, DBXJSON, funcoes_uti, funcoes_conversao,
  funcoes_Parceria;

type

  TfrmSelPar = class(TfrmSelRel)
    Label1: TLabel;
    medDataDe: TMaskEdit;
    Label2: TLabel;
    medDataAte: TMaskEdit;
    RadioGroup1: TRadioGroup;
    Label3: TLabel;
    medVencDe: TMaskEdit;
    Label4: TLabel;
    medVencAte: TMaskEdit;
    Label5: TLabel;
    medCtoDE: TMaskEdit;
    Label6: TLabel;
    medCtoAte: TMaskEdit;
    dsCto: TDataSource;
    dsFamilia: TDataSource;
    dsParc: TDataSource;
    dsProducao: TDataSource;
    PARCEIRO: TADODataSet;
    PARCEIROid: TIntegerField;
    PARCEIROcod: TStringField;
    PARCEIROnome: TStringField;
    PARCEIROdata: TDateField;
    PARCEIROcident: TStringField;
    PARCEIROcpf: TStringField;
    PARCEIROnasc: TDateField;
    PARCEIRObaixa: TDateField;
    PARCEIROgleba: TStringField;
    PARCEIROfamilia: TBCDField;
    PARCEIROagreg: TBCDField;
    PARCEIROmobativa: TBCDField;
    PARCEIROcarttrab: TStringField;
    PARCEIROresid: TStringField;
    PARCEIROecivil: TStringField;
    CONTRATO: TADODataSet;
    CONTRATOid: TIntegerField;
    CONTRATOdata: TDateField;
    CONTRATOncontra: TStringField;
    CONTRATOcod: TStringField;
    CONTRATOgleba: TStringField;
    CONTRATOinicio: TDateField;
    CONTRATOfim: TDateField;
    CONTRATOtipo: TStringField;
    CONTRATOarea: TBCDField;
    PRGAREA: TADODataSet;
    FAMILIA: TADODataSet;
    procedure btnTelaClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure FormKeyPress(Sender: TObject; var Key: Char);
    procedure medDataAteExit(Sender: TObject);
    procedure medDataDeExit(Sender: TObject);
    procedure medDataAteEnter(Sender: TObject);
    procedure medVencAteExit(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    // procedure PesqMasterChanged(Sender: TObject);

    procedure tblFamiliaBeforePost(DataSet: TDataSet);
    procedure tblFamiliaBeforeDelete(DataSet: TDataSet);

    procedure tblFamiliaCalcFields(DataSet: TDataSet);
    procedure tblParceiroBeforePost(DataSet: TDataSet);
    procedure tblParceiroBeforeDelete(DataSet: TDataSet);
    procedure tblContratoBeforeDelete(DataSet: TDataSet);
    procedure tblContratoBeforePost(DataSet: TDataSet);
    procedure prgareabeforePost(DataSet: TDataSet);
    procedure prgareabeforeDelete(DataSet: TDataSet);

    function CheckMudancaOk(tcod: string): Boolean;
    function Filtro4CheckMudancaOk(tcod: string): Boolean;
    procedure MudePrgAreaTambem(DataSet: TDataSet);

    procedure PrgAreaPRODSetText(Sender: TField; const Text: String);

    private
      procedure Filtro2Mude(DataSet: TDataSet);

      procedure Filtro2NovoReg(Sender: TDataSet);

      procedure Filtro3Mude(DataSet: TDataSet);
      procedure Filtro4Mude(DataSet: TDataSet);

      procedure Filtro4NovoReg(Sender: TDataSet);

      procedure Filtro3NovoReg(Sender: TDataSet);

      procedure FiltroGeral(DataSet: TDataSet);

      { Private declarations }

      procedure LimitaConsulta;
    public
      oFiltro: TAdoFiltroEspecial;
      oFiltro2: TAdoFiltroEspecial;
      oFIltro3: TAdoFiltroEspecial;
      oFIltro4: TAdoFiltroEspecial;

      { Public declarations }
  end;

var
  frmSelPar: TfrmSelPar;

implementation

uses u_dmadofinan, Parc2_Cto; // DM, DmTrabalho;

{$R *.DFM}

procedure TfrmSelPar.FormCreate(Sender: TObject);
begin
  inherited;
  oFiltro := TAdoFiltroEspecial.Create(self);

  with oFiltro do
    begin

      oTable := PARCEIRO; // .Name := 'tbl1Envenenada';
      oTable.BeforePost := tblParceiroBeforePost;
      oTable.BeforeDelete := tblParceiroBeforeDelete;
      dsParc.DataSet := oTable;
    end;

  oFiltro2 := TAdoFiltroEspecial.Create(self);
  with oFiltro2 do
    begin
      oTable := CONTRATO; // .Name := 'tbl2Envenenada';
      oTable.BeforeDelete := tblContratoBeforeDelete;
      oTable.BeforePost := tblContratoBeforePost;
      oTable.OnNewRecord := Filtro2NovoReg;
      dsCto.DataSet := oTable;
    end;

  oFIltro3 := TAdoFiltroEspecial.Create(self);
  with oFIltro3 do
    begin
      oTable := PRGAREA; // .Name := 'tbl3Envenenada';
      oTable.OnNewRecord := Filtro3NovoReg;
      dsProducao.DataSet := oTable;
      oTable.BeforePost := prgareabeforePost;
      oTable.BeforeDelete := prgareabeforeDelete;

    end;
  oFIltro4 := TAdoFiltroEspecial.Create(self);
  with oFIltro4 do
    begin
      oTable := FAMILIA; // .Name := 'tbl4Envenenada';
      oTable.BeforePost := tblFamiliaBeforePost;
      oTable.BeforeDelete := tblFamiliaBeforeDelete;
      // oTable.OnCalcFields := tblFamiliaCalcFields;
      oTable.OnNewRecord := Filtro4NovoReg;
      dsFamilia.DataSet := oTable;
    end;

end;

procedure TfrmSelPar.FormDestroy(Sender: TObject);
begin
  inherited;
  oFiltro.Destroy;
  oFiltro2.Destroy;
  oFIltro3.Destroy;
  oFIltro4.Destroy;
end;

procedure TfrmSelPar.LimitaConsulta;
var
  datacad1, datacad2, DataVenc1, DataVenc2: TdateTime;
  tdatacontrato1, tdatacontrato2: TdateTime;
  tcod: string;
  ret: Boolean;
  BMark: TBookMark;
  str, condicao_data, torder: string;
begin

  if RadioGroup1.ItemIndex = 0 then
    torder := 'ORDER BY COD'
  else
    torder := 'ORDER BY NOME';
  datacad1 := 0;
  datacad2 := 0;
  DataVenc1 := 0;
  DataVenc2 := 0;
  if medDataDe.Text <> '  /  /  ' then
    datacad1 := StrToDate(medDataDe.Text);
  if medDataAte.Text <> '  /  /  ' then
    datacad2 := StrToDate(medDataAte.Text);
  if medVencDe.Text <> '  /  /  ' then
    DataVenc1 := StrToDate(medVencDe.Text);
  if medVencAte.Text <> '  /  /  ' then
    DataVenc2 := StrToDate(medVencAte.Text);

  condicao_data := '';
  if (datacad1 <> 0) and (datacad2 <> 0) then
    begin
      condicao_data := 'AND (DATA BETWEEN ' + ' CTOD(''' +
        Formatdatetime('mm/dd/yyyy', datacad1) + ''') AND  ' + 'CTOD(''' +
        Formatdatetime('mm/dd/yyyy', datacad2) + ''') ) ';
    end
  else if (datacad1 <> 0) then
    condicao_data := 'AND (DATA = ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy',
      datacad1) + ''') ) ';
  if not((DataVenc2 = 0) and (DataVenc1 = 0)) then
    begin
      if (DataVenc2 = 0) then // só tenho o inicio do contrato
        begin
          // '( Exists(select mov_id from ctacentr where (mov_fin.outro_id = ctacentr.mov_id) ) ' +
          // ' OR Exists(select mov_id from movest where (mov_fin.outro_id = movest.mov_id) )) )
          condicao_data := ' AND EXISTS(SELECT CONTRATO.FIM CONTRATO WHERE ' +
            ' CONTRATO.FIM >=  CTOD(''' + Formatdatetime('mm/dd/yyyy',
            DataVenc1) + ''') ) ';
        end
      else
        begin
          condicao_data := ' AND EXISTS(SELECT CONTRATO.FIM CONTRATO WHERE ' +
            ' CONTRATO.FIM  BETWEEN CTOD(''' + Formatdatetime('mm/dd/yyyy',
            DataVenc1) + ''') AND ' + 'CTOD(''' + Formatdatetime('mm/dd/yyyy',
            DataVenc2) + ''') ) ';

        end;
    end;

  str := 'SELECT * FROM PARCEIRO ' + ' WHERE (ALLTRIM(COD) > '''') ' +
    condicao_data;

  oFiltro.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    oFiltro.oTable);

end;

procedure TfrmSelPar.FiltroGeral(DataSet: TDataSet);
begin
  Filtro2Mude(DataSet);
  Filtro4Mude(DataSet);
end;

procedure TfrmSelPar.Filtro2Mude(DataSet: TDataSet);
var
  str: string;
begin

  with oFiltro2 do
    oTable.DisableControls;

  oFiltro2.oTable.AfterScroll := nil;
  str := 'SELECT * FROM CONTRATO WHERE (COD = ''' + DataSet.FieldByName('COD')
    .asString + ''')';

  oFiltro2.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    oFiltro2.oTable);
  with oFiltro2 do
    oTable.EnableControls;
  oFiltro2.oTable.AfterScroll := Filtro3Mude;
  oFiltro2.oTable.First;
end;

procedure TfrmSelPar.Filtro3Mude(DataSet: TDataSet);
var
  str: string;
begin
  with oFIltro3 do
    oTable.DisableControls;

  str := 'SELECT PRGAREA.*, catprod.UNID_BENE as UnidProd, catprod.`DESC` as NomeProd FROM PRGAREA,CATPROD '
    + 'WHERE  Prgarea.Prod = catprod.COD AND ' + ' (PRGAREA.COD = ''' +
    DataSet.FieldByName('COD').asString + ''') AND ' + ' (NCONTRA = ''' +
    DataSet.FieldByName('NCONTRA').asString + ''') AND ' + ' (GLEBA = ''' +
    DataSet.FieldByName('GLEBA').asString + ''')';

  oFIltro3.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    oFIltro3.oTable);

  oFIltro3.oTable.FieldByName('NomeProd').OnSetText := PrgAreaPRODSetText;

  with oFIltro3 do
    oTable.EnableControls;

end;

procedure TfrmSelPar.PrgAreaPRODSetText(Sender: TField; const Text: String);
var
  tcod: string;
begin
  tcod := '';
  (Sender As TStringField).Value := Text;
  oFIltro3.oTable.FieldByName('PROD').asString := ProdutoDesc_Cod(Text);
  inherited;
end;

procedure TfrmSelPar.Filtro4Mude(DataSet: TDataSet);

var
  str: string;
begin
  with oFIltro4 do
    oTable.DisableControls;

  str := 'SELECT * FROM FAMILIA WHERE ' + ' (COD = ''' +
    DataSet.FieldByName('COD').AsString + ''') ';
  oFIltro4.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    oFIltro4.oTable);
  with oFIltro4 do
    oTable.EnableControls;

end;

procedure TfrmSelPar.Filtro2NovoReg(Sender: TDataSet);
var
  tcod: string;
begin
  // rever
  if (oFiltro.oTable.State in [dsBrowse]) and
    (not oFiltro.oTable.FieldByName('COD').isNull) then
    begin
      tcod := oFiltro.oTable.FieldByName('COD').Value;
      with oFiltro2 do
        begin
          if (oTable.State in [dsInsert]) then
            begin
              oTable.FieldByName('COD').asString := tcod;
              oTable.FieldByName('NCONTRA').asString :=
                ProximoContrato(oTable, 4);
            end;
        end;
    end;
end;

procedure TfrmSelPar.Filtro3NovoReg(Sender: TDataSet);
begin
  if (oFiltro2.oTable.State in [dsBrowse]) and
    (not oFiltro2.oTable.FieldByName('COD').isNull) and
    (not oFiltro2.oTable.FieldByName('NCONTRA').isNull) and
    (not oFiltro2.oTable.FieldByName('GLEBA').isNull) then
    begin
      with oFIltro3 do
        begin
          if (oTable.State in [dsInsert]) then
            begin
              oTable.FieldByName('COD').asString :=
                oFiltro2.oTable.FieldByName('COD').Value;
              oTable.FieldByName('NCONTRA').asString :=
                oFiltro2.oTable.FieldByName('NCONTRA').Value;
              oTable.FieldByName('GLEBA').asString :=
                oFiltro2.oTable.FieldByName('GLEBA').Value;
              oTable.FieldByName('INICIO').AsDateTime :=
                oFiltro2.oTable.FieldByName('INICIO').Value;
              oTable.FieldByName('FIM').AsDateTime :=
                oFiltro2.oTable.FieldByName('FIM').Value;

            end;
        end;
    end;
end;

procedure TfrmSelPar.Filtro4NovoReg(Sender: TDataSet);
var
  tcod: string;
begin // rever
  if (oFiltro.oTable.State in [dsBrowse]) and
    (not oFiltro.oTable.FieldByName('COD').isNull) then
    begin
      tcod := oFiltro.oTable.FieldByName('COD').Value;
      with oFIltro4 do
        begin
          if (oTable.State in [dsInsert]) then
            begin
              oTable.FieldByName('COD').asString := tcod;
              oTable.FieldByName('SUBCOD').asString := ProximoSubCod(oTable, 2);
            end;
        end;
    end;
end;

procedure TfrmSelPar.btnTelaClick(Sender: TObject);
begin
  inherited;
  // Screen.Cursor := crHourGlass;

  oFiltro.oTable.AfterScroll := nil;
  LimitaConsulta;

  oFiltro.oTable.AfterScroll := FiltroGeral;
  oFiltro.oTable.First;
  // rever 06/07/2013
  _OPenWindow(Tfrm2Parc_Cto, frm2Parc_Cto);

  // Screen.cursor := crdefault;
end;

procedure TfrmSelPar.FormKeyPress(Sender: TObject; var Key: Char);
begin
  // inherited;
  if Key = #13 then
    begin
      Key := #0;
      Perform(WM_NextDlgCtl, 0, 0);
    end
  else
    inherited;

end;

procedure TfrmSelPar.medDataAteExit(Sender: TObject);
begin
  if medDataAte.Text <> '  /  /  ' then
    begin
      try
        if StrToDate(medDataAte.Text) < StrToDate(medDataDe.Text) then
          begin
            ShowMessage(' Data Final < Data Inicial');
            medDataAte.Clear;
            medDataDe.SetFocus;
          end
      except
        on EConvertError do
          begin
            ShowMessage('Data Invalida');
            medDataAte.Clear;
            medDataDe.SetFocus;
          end
      end;
    end;
end;

procedure TfrmSelPar.medDataDeExit(Sender: TObject);
begin
  inherited;
  if medDataDe.Text <> '  /  /  ' then
    begin
      try
        StrToDate(medDataDe.Text);
      except
        on EConvertError do
          begin
            ShowMessage('Data Invalida');
            medDataDe.Clear;
            medDataDe.SetFocus;
          end
      end;
    end;
end;

procedure TfrmSelPar.medDataAteEnter(Sender: TObject);
begin
  inherited;
  if medDataDe.Text = '  /  /  ' then
    Perform(WM_NextDlgCtl, 0, 0);
end;

procedure TfrmSelPar.medVencAteExit(Sender: TObject);
begin
  inherited;
  if medVencAte.Text <> '  /  /  ' then
    begin
      try
        if (StrToDate(medVencAte.Text) < StrToDate(medVencDe.Text)) or
          (StrToDate(medVencDe.Text) = 0) then
          begin
            ShowMessage(' Data Final < Data Inicial');
            medVencAte.Clear;
            medVencDe.SetFocus;
          end
      except
        on EConvertError do
          begin
            ShowMessage('Data Invalida');
            medVencAte.Clear;
            medVencDe.SetFocus;
          end
      end;
    end;

end;

procedure TfrmSelPar.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  inherited;
  Action := CAFree;
end;

procedure TfrmSelPar.tblFamiliaBeforeDelete(DataSet: TDataSet);
begin
  if MessageDlg('Confirma Exclusao?', mtConfirmation, [mbYes, mbNo], 0) = mrNo
  then
    Abort;
  DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'FAMILIA');
end;

procedure TfrmSelPar.tblFamiliaBeforePost(DataSet: TDataSet);
begin
  if DataSet.FieldByName('NASC').isNull or DataSet.FieldByName('NOME').isNull or
    DataSet.FieldByName('SEXO').isNull or DataSet.FieldByName('GRAUFAM').isNull
  then
    begin
      ShowMessage('Complete Informações');
      Abort;
    end;
  if MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0) = mrNo
  then
    Abort;
  GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'FAMILIA');
end;

procedure TfrmSelPar.tblFamiliaCalcFields(DataSet: TDataSet);
var
  tidade: double;
begin
  { with DataSet do
    begin
    if FieldByName('NASC').isNull then
    exit;
    tidade := Idade(FieldByName('NASC').Value, Date);
    try
    FieldByName('FORCATRAB').Value := 0;
    if (tidade >= 10) and (tidade < 14) then
    FieldByName('FORCATRAB').Value := 0.25
    else
    begin
    if (tidade >= 14) and (tidade < 16) then
    FieldByName('FORCATRAB').Value := 0.50
    else if (tidade >= 16) then
    begin
    FieldByName('FORCATRAB').Value := 1;
    if (FieldByName('SEXO').Value = 'F') then
    FieldByName('FORCATRAB').Value := 0.75;
    end;

    end;
    except
    raise
    end;
    end; }
end;

procedure TfrmSelPar.tblParceiroBeforePost(DataSet: TDataSet);
begin
  if (DataSet.FieldByName('DATA').isNull) then
    begin
      ShowMessage('Data de Cadastro Nula??');
      Abort;
    end;

  if MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0) = mrNo
  then
    Abort;
  if (DataSet.State = dsEdit) and
    ((not CheckMudancaOk(DataSet.FieldByName('COD').Value)) or
    (not Filtro4CheckMudancaOk(DataSet.FieldByName('COD').Value))) then
    Abort;
  GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'PARCERIA');
end;

procedure TfrmSelPar.tblParceiroBeforeDelete(DataSet: TDataSet);
begin
  if dsCto.DataSet.RecordCount > 0 then
    raise Exception.Create('Existem Contratos Subordinados.Delete-os Primeiro');
  DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'PARCERIA');
end;

procedure TfrmSelPar.tblContratoBeforeDelete(DataSet: TDataSet);
begin
  if dsProducao.DataSet.RecordCount > 0 then
    raise Exception.Create('Existem Produtos Informados.Delete-os Primeiro');
  if MessageDlg('Confirma Deleta?', mtConfirmation, [mbYes, mbNo], 0) = mrNo
  then
    Abort;
  DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'CONTRATO');
end;

procedure TfrmSelPar.tblContratoBeforePost(DataSet: TDataSet);
var
  tcod: string;
begin
  if DataSet.FieldByName('INICIO').isNull then
    begin
      ShowMessage('Inicio do Contrato Deve Ser Preenchido');
      Abort;
    end;
  if DataSet.FieldByName('FIM').isNull then
    begin
      ShowMessage('Fim do Contrato Deve Ser Preenchido');
      Abort;
    end;
  if DataSet.FieldByName('GLEBA').isNull then
    begin
      ShowMessage('Gleba Deve Ser Preenchida');
      Abort;
    end;
  if DataSet.FieldByName('FIM').AsDateTime < DataSet.FieldByName('INICIO').AsDateTime
  then
    begin
      ShowMessage('Fim < Inicio ?');
      Abort;
    end;
  tcod := GlebacomContrato(DataSet.FieldByName('GLEBA').asString,
    DataSet.FieldByName('INICIO').AsDateTime, DataSet.FieldByName('FIM')
    .AsDateTime);
  if (tcod <> '') and (tcod <> DataSet.FieldByName('COD').asString) then
    begin
      ShowMessage('Essa Gleba está Informada para o Parceiro:' + tcod);
      Abort;
    end;
  if MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0) = mrNo
  then
    Abort;
  if (DataSet.State = dsEdit) and (dsProducao.DataSet.RecordCount > 0) then
    try
      MudePrgAreaTambem(DataSet);
    except
      Abort;
    end;
  GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'CONTRATO');
end;

procedure TfrmSelPar.prgareabeforeDelete(DataSet: TDataSet);
begin
  DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'PRGAREA');
end;

procedure TfrmSelPar.prgareabeforePost(DataSet: TDataSet);
var
  olist: TStrings;
begin
  olist := TStringList.Create;
  olist.Add('UNIDPROD');
  olist.Add('NOMEPROD');
  GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'PRGAREA', olist);
end;

function TfrmSelPar.CheckMudancaOk(tcod: string): Boolean;
var
  i: Integer;
  BMark: TBytes;

  oldBefore: TDataSetNotifyEvent;
begin

  if (dsCto.DataSet.RecordCount < 1) then
    exit;

  result := true;
  BMark := nil;
  // oldpoint := -1;
  if dsCto.DataSet.FieldByName('COD').Value = tcod then
    exit;

  with dsCto.DataSet do
    begin
      oldBefore := BeforePost;
      BeforePost := nil;
      // oTable.BeforePost := MudePrgAreaTambem;
      try
        BMark := GetBookMark;

        DisableControls;
        First;
        while not eof do
          begin

            Edit;
            FieldByName('COD').asString := tcod;
            GraveRegistro(dsCto.DataSet, dmadofinan.PATH_TRABALHO, 'CONTRATO');
            Post;
            MudePrgAreaTambem(dsCto.DataSet);
            next;
          end;

      finally
        if BMark <> nil then
          begin
            GotoBookmark(BMark);
            FreeBookmark(BMark);
          end;

        EnableControls;
        BeforePost := oldBefore
      end;

    end;
end;

function TfrmSelPar.Filtro4CheckMudancaOk(tcod: string): Boolean;
var
  i: Integer;
  BMark: TBytes;
  oldBefore: TDataSetNotifyEvent;
begin

  result := true;
  if (dsFamilia.DataSet.RecordCount < 1) then
    exit;

  BMark := nil;
  if dsFamilia.DataSet.FieldByName('COD').Value = tcod then
    exit;
  with dsFamilia.DataSet do
    begin
      oldBefore := BeforePost;
      BeforePost := nil;
      BMark := GetBookMark;
      try
        DisableControls;
        First;
        while not eof do
          begin
            Edit;
            FieldByName('COD').asString := tcod;
            GraveRegistro(dsFamilia.DataSet, dmadofinan.PATH_TRABALHO,
              'FAMILIA');
            Post;
            next;
          end;
      finally
        if BMark <> nil then
          begin
            GotoBookmark(BMark);
            FreeBookmark(BMark);
          end;
        EnableControls;
        BeforePost := oldBefore
      end;
    end;
end;

procedure TfrmSelPar.MudePrgAreaTambem(DataSet: TDataSet);
var
  i: Integer;
  BMark: TBytes;
  oldBefore: TDataSetNotifyEvent;
  tcod, tcontra, tgleba: string;
  tinicio, tfim: TDate;
  olist: TStrings;
begin

  if not(dsProducao.DataSet.RecordCount > 0) then
    exit;

  olist := TStringList.Create;
  olist.Add('UNIDPROD');
  olist.Add('NOMEPROD');

  tcod := DataSet.FieldByName('COD').Value;
  tcontra := DataSet.FieldByName('NCONTRA').Value;
  tgleba := DataSet.FieldByName('GLEBA').Value;
  tinicio := DataSet.FieldByName('INICIO').Value;
  tfim := DataSet.FieldByName('FIM').Value;
  with dsProducao.DataSet do
    begin

      oldBefore := BeforePost;
      BeforePost := nil;
      DisableControls;
      BMark := GetBookMark;
      try
        First;
        while not eof do
          begin
            Edit;
            FieldByName('COD').asString := tcod;
            FieldByName('NCONTRA').asString := tcontra;
            FieldByName('GLEBA').asString := tgleba;
            FieldByName('INICIO').AsDateTime := tinicio;
            FieldByName('FIM').AsDateTime := tfim;
            GraveRegistro(dsProducao.DataSet, dmadofinan.PATH_TRABALHO,
              'PRGAREA', olist);
            Post;
            next;
          end;

      finally
        if BMark <> nil then
          begin
            GotoBookmark(BMark);
            FreeBookmark(BMark);
          end;
        EnableControls;
        BeforePost := oldBefore
      end;
    end;
end;

end.
