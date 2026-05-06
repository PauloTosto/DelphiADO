unit funcoes_aprop;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, ComCtrls, ExtCtrls, Db, DBctrls, DBGrids, funcoes_obj,
  Buttons, mask, Grids, funcoes_check, NumEdit, // dbfuncoes,
  funcoes_prev, // funcoes,
  fPadraoOk, ufuncoes, variants, nTableAdo, ADODB, funcoes_server,
  funcoes_novas, funcoes_conversao, funcoes_parceria, funcoes_aprop_extendida,
  ClassPMedio, ClassApropPrecoCacau,  System.Json, funcoes_classApi;

// System.JSON,System.IOUtils,fServidor_Ponto_Thread,
// DBXJSON,adoparsept;
type

  TGerencialRelat = class(TWinControl)
    ListAprop: TStrings;
    ObjFinAprop: TOBJFIN_APROP;
    FrmFinAprop: TCustomFOrm;
    TableProv, TableMaterial, TableCtaCentr: TAdoDataSet;
    Modelo, Categoria: TAdoDataSet;

    oClassPrecos: TClassPMedio;

    ListaCacauFazendas: TStrings;

  private

    ProdutoPrecoCacau: TAdoDataSet;

    Function PreencheTabProv: boolean;
    Function NovoPreencheTabProv: boolean; // trabalhar
    procedure FiltroFinanBreve(oPagar, oReceber: TAdoFiltroEspecial;
      tdata1, tdata2: TDateTime);
    procedure rbRelatorioClick(Sender: TObject);

 // procedure GereTabelaProdutoPrecoCacau;

  public
    oFinPagar, oFinReceber: TAdoFiltroEspecial;
    Data0Fin, Data1Fin, Data2Fin: Tdate;
    TipoRelatorio: Integer;
    IFinanceiro, IPrevisto, ITrabCLT, ISoTrabCLT, IForaNoLanc, ICoop, IAssoc,
      IGerencial, IEncargos, IEncargosSeparados: boolean;
    NaoPegPrev: boolean;

    CrieReceitaCacau: boolean;
    PrecoTipoContrato: boolean;
    PrecoMedio: double;

    QuantVendido: double;
    ValorVendido: double;
    PrecoEstoque: double;
    QuantProduzido: double;
    ValorProduzido: double;

    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    function Execute: boolean;
    procedure AbreRelatorio;

    function AbreGerencialRelatorio: boolean; // FSel3Completo
    Function CrieTabProvGerencial: boolean; // para o relatorio gerencial
    Function PrepareCompleto: boolean;
    Function PrepareCompleto_SP: boolean;


    // ACOMPANHAMENTO GERENCIAL
    function AbreAcompanheOrcamento: boolean; // FAcompanha_Orc
    Function Orc_CrieTabProvGerencial: boolean;
    Function Orc_CrieTabMaterial: boolean;
    function Orc_CrieTabLancamentos: boolean;

    Function Orc_PrepareCompleto: boolean;

    function ExecuteSimples: boolean;


    // trabalha como o CrieTabProvisoria para o relatorio gerencial completo

    // Function CrieTabPrevisao:boolean;  // para o relatorio gerencial
    Function CrieTabProvisoria: boolean;

    // Previsao
    Function AbrePrevisaoRelatorio: boolean;

    Function CrieTabPrevGerencial: boolean;
    Function PreparePrevCompleto: boolean; //

    Function AbrePrevRealRelatorio: boolean;
    Function CrieTabPrevRealGerencial: boolean;
    function PreparePrevrealCompleto: boolean; // Gerencial

    // pedaço do código SQL com formula para string de pesquisa sql visando devolver
    // a quantidade de cacau conforme o tipo e o alias da tabela

  end;


  // function AdoQuery(diretorio: String; strselect: string;
  // indexname: string = ''): TJSONArray;

implementation

uses U_dmAdoFinan, FFinAprop;

{ function AdoQuery(diretorio: String; strselect: string;
  indexname: string = ''): TJSONArray;
  var
  ADODataSet1: TADODataSet;
  ConnStr: WideString;
  ojson: ClassAdoParse;
  begin
  ConnStr := 'Provider=VFPOLEDB.1;Data Source =' + diretorio + ';';
  ADODataSet1 := TADODataSet.Create(nil); // CoRecordSet.Create;
  // AdoDataSet1.Connection := AdoConnection1;
  ADODataSet1.ConnectionString := ConnStr;
  ADODataSet1.CommandType := CmdText;
  ADODataSet1.CommandText := strselect;
  ADODataSet1.CursorLocation := clUseClient;
  if (indexname <> '') then
  ADODataSet1.indexname := indexname;
  ADODataSet1.Active := true;

  ojson := ClassAdoParse.Create;
  result := ojson.AdoDataSettoJson(ADODataSet1);

  ADODataSet1.Destroy;
  ojson.Free;
  end;
}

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
  TableMaterial := TAdoDataSet.Create(self);
  TableCtaCentr := TAdoDataSet.Create(self);

  Modelo := TAdoDataSet.Create(self);
  Categoria := TAdoDataSet.Create(self);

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
          if TOBJFIN_APROP(ListAprop.Objects[i]).ListObjReg[j] <> nil then
            TObject(TOBJFIN_APROP(ListAprop.Objects[i]).ListObjReg[j]).Free;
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
            TObject(TOBJFIN_APROP(ListAprop.Objects[i]).ListObjReg[j]).Free;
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
            ObjFinAprop := ErroFin_Aprop(oFinReceber.oTable, Ent_Sai, oPesquisa)
          else
            ObjFinAprop := Fin_Aprop(oFinReceber.oTable,
              FieldbyName(tcampodetalhe).asInteger,
              FieldbyName('DATA').asDateTime, Ent_Sai,
              FieldbyName('VALOR').asFloat, oPesquisa);
          if ObjFinAprop <> nil then
          begin
            ListAprop.AddObject(FormatDateTime('yyyymmdd',
              FieldbyName('DATA').asDateTime) + inttostr(Ent_Sai), ObjFinAprop);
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
            ObjFinAprop := ErroFin_Aprop(oFinPagar.oTable, Ent_Sai, oPesquisa)
          else
            ObjFinAprop := Fin_Aprop(oFinPagar.oTable,
              FieldbyName(tcampodetalhe).asInteger,
              FieldbyName('DATA').asDateTime, Ent_Sai,
              FieldbyName('VALOR').asFloat, oPesquisa);
          if ObjFinAprop <> nil then
          begin
            ListAprop.AddObject(FormatDateTime('yyyymmdd',
              FieldbyName('DATA').asDateTime) + inttostr(Ent_Sai), ObjFinAprop);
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
            TObject(TOBJFIN_APROP(ListAprop.Objects[i]).ListObjReg[j]).Free;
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
              FieldbyName('DATA').asDateTime) + inttostr(Ent_Sai), ObjFinAprop);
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
              FieldbyName('DATA').asDateTime) + inttostr(Ent_Sai), ObjFinAprop);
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
      Add('NATUREZA', ftString, 1, false); // Invest, custeio,man.in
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

              PesqeGrave(TableProv, RegCentro.SETOR, RegCentro.Centro,
                RegCentro.NUM, RegCentro.CODSER, RegCentro.tipo,
                objReg.Aprop_Est, ObjFinAprop.Ent_Sai, RegCentro.ValorCalc,
                RegCentro.Quant, RegCentro.Historico)
            end
            else if objReg.Aprop_Est = 2 then
            begin
              RegEstoque := objReg.ListReg[j];
              if RegEstoque.SETOR <> '' then
              begin
                PesqeGrave(TableProv, RegEstoque.SETOR, RegEstoque.Centro,
                  RegEstoque.NUM_mod, RegEstoque.CODSER, 2, objReg.Aprop_Est,
                  ObjFinAprop.Ent_Sai, RegEstoque.ValorCalc,
                  RegEstoque.Quant, '')
              end
              else
              begin
                next;
                continue;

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

      tconta := complete(tsetor, 2) + complete(tcentro, 4) + complete(tnum, 3) +
        complete('', 7);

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

      tconta := complete(tsetor, 2) + complete(tcentro, 4) + complete(tnum, 3) +
        complete(tcodser, 3) + '   ';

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

      tconta := complete(tsetor, 2) + complete(tcentro, 4) + complete(tnum, 3) +
        complete(tcodser, 3) + complete(inttostr(ttipomov), 3);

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
              FieldbyName('ENTRADA').asCurrency := FieldbyName('ENTRADA')
                .asCurrency + ObjFinAprop.RegMovFin.Valor
            else
              FieldbyName('SAIDA').asCurrency := FieldbyName('SAIDA').asCurrency
                + ObjFinAprop.RegMovFin.Valor;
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
                PesqeGrave(TableProv, RegCentro.SETOR, RegCentro.Centro,
                  RegCentro.NUM, RegCentro.CODSER, RegCentro.tipo,
                  objReg.Aprop_Est, ObjFinAprop.Ent_Sai, RegCentro.ValorCalc,
                  RegCentro.Historico)
              end
              else if objReg.Aprop_Est = 2 then
              begin
                RegEstoque := objReg.ListReg[j];
                if RegEstoque.SETOR <> '' then
                begin
                  PesqeGrave(TableProv, RegEstoque.SETOR, RegEstoque.Centro,
                    RegEstoque.NUM_mod, RegEstoque.CODSER, 2, objReg.Aprop_Est,
                    ObjFinAprop.Ent_Sai, RegEstoque.ValorCalc, '')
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
                    FieldbyName('ORIGEM').asInteger := objReg.Aprop_Est;

                  end
                  else
                    Edit;
                  if ObjFinAprop.Ent_Sai = 1 then
                    FieldbyName('ENTRADA').asCurrency := FieldbyName('ENTRADA')
                      .asCurrency + RegEstoque.ValorCalc
                  else
                    FieldbyName('SAIDA').asCurrency := FieldbyName('SAIDA')
                      .asCurrency + RegEstoque.ValorCalc;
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
      + '  FROM NOVACLTFOLHA as CLTFOLHA ' + ' where ' + ' ( DATA <= CTOD(''' +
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
            oQuery.FieldbyName('CENTRO').asString, oQuery.FieldbyName('NUM_MOD')
            .asString, oQuery.FieldbyName('CODSER').asString, 4, 1, 2,
            oQuery.FieldbyName('tSAL').asFloat + oQuery.FieldbyName('tHXA')
            .asFloat + oQuery.FieldbyName('tHXN').asFloat +
            oQuery.FieldbyName('tHXS').asFloat + (oQuery.FieldbyName('tsalfam')
            .asFloat - oQuery.FieldbyName('tinss').asFloat), '')
        else
        begin
          if not IEncargosSeparados then
            PesqeGrave(TableProv, oQuery.FieldbyName('SETOR').asString,
              oQuery.FieldbyName('CENTRO').asString,
              oQuery.FieldbyName('NUM_MOD').asString,
              oQuery.FieldbyName('CODSER').asString, 4, 1, 2,
              oQuery.FieldbyName('tSAL').asFloat + oQuery.FieldbyName('tgratif')
              .asFloat + oQuery.FieldbyName('tHXA').asFloat +
              oQuery.FieldbyName('tHXN').asFloat + oQuery.FieldbyName('tHXS')
              .asFloat + (oQuery.FieldbyName('tsalfam').asFloat -
              oQuery.FieldbyName('tinss').asFloat) +
              (oQuery.FieldbyName('tinss').asFloat + oQuery.FieldbyName('tterc')
              .asFloat - oQuery.FieldbyName('tinss').asFloat) +
              oQuery.FieldbyName('tfgts').asFloat, '')
          else
          begin
            PesqeGrave(TableProv, oQuery.FieldbyName('SETOR').asString,
              oQuery.FieldbyName('CENTRO').asString,
              oQuery.FieldbyName('NUM_MOD').asString,
              oQuery.FieldbyName('CODSER').asString, 4, 1, 2,
              oQuery.FieldbyName('tSAL').asFloat + oQuery.FieldbyName('tgratif')
              .asFloat + oQuery.FieldbyName('tHXA').asFloat +
              oQuery.FieldbyName('tHXN').asFloat + oQuery.FieldbyName('tHXS')
              .asFloat + (oQuery.FieldbyName('tsalfam').asFloat -
              oQuery.FieldbyName('tinss').asFloat), '');
            PesqeGrave(TableProv, oQuery.FieldbyName('SETOR').asString,
              oQuery.FieldbyName('CENTRO').asString,
              oQuery.FieldbyName('NUM_MOD').asString,
              oQuery.FieldbyName('CODSER').asString, 5, 1, 2,
              (oQuery.FieldbyName('tinss').asFloat + oQuery.FieldbyName('tterc')
              .asFloat - oQuery.FieldbyName('tinss').asFloat) +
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

        Add('BULK_KG', ftFloat, 0, false);
        Add('FINO', ftFloat, 0, false);
        Add('DALTON', ftFloat, 0, false);
        Add('PO', ftFloat, 0, false);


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
      Filter := '(SETOR = ''' + tsetor + ''') AND ' + '(CENTRO = ''' + tcentro +
        ''') AND ' + '(PROD = ''' + tproduto + ''') ';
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
      + '  FROM LANCPRG, TIPOMOV ' + ' WHERE (Lancprg.ICODSER = tipomov.tpmov) '
      + ' and ' + '(DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      TMeses(MesesAno.Objects[i]).datafim) + ''') ) ' + ' and (DATA >= CTOD('''
      + FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[i]).dataini) +
      ')) and ( ARQ = 22) ' +
      ' group by Setor,Gleba,QUA,Num_mod,Chave,CodSer,TipoMov.GRUPO,DBCR ' +
      ' order by Setor,Gleba,QUA,Num_mod,Chave,Codser,tipoMov.GRUPO,DBCR ';
    oQuery := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', oQuery);
    while not eof do
    begin
      tvalor := oQuery.FieldbyName('Tval').asFloat;
      tquant := oQuery.FieldbyName('Tquant').asFloat;
      if (tvalor = 0) and (tquant <> 0) then
      begin
        tpreco := PrecoItemsPrg(oQuery.FieldbyName('NUM_MOD').asString, '22',
          oQuery.FieldbyName('chave').asString, oQuery.FieldbyName('CODSER')
          .asString, TMeses(MesesAno.Objects[i]).dataini,
          oQuery.FieldbyName('SETOR').asString, oQuery.FieldbyName('GLEBA')
          .asString);
        if (tpreco = 0) then
          ShowMessage('Falta Preco p/:' + 'Setor:' + oQuery.FieldbyName('SETOR')
            .asString + ' Gleba:' + oQuery.FieldbyName('gleba').asString +
            'Modelo:' + oQuery.FieldbyName('NUM_MOD').asString + ' CodSer: ' +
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
        oQuery.FieldbyName('chave').asString, FormatDateTime('yyyymm',
        TMeses(MesesAno.Objects[i]).dataini), tipomovimento, 4, entsai, tvalor,
        tquant, '', 0);

      oQuery.next;
    end;
    // active := false;

  end;
  // Params.Clear;
  // SQL.Clear;

  with oQuery do
  begin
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
          tpreco := PrecoItemsPrg(oQuery.FieldbyName('NUM_MOD').asString, '22',
            oQuery.FieldbyName('chave').asString, oQuery.FieldbyName('CODSER')
            .asString, TMeses(MesesAno.Objects[i]).dataini,
            oQuery.FieldbyName('SETOR').asString, oQuery.FieldbyName('GLEBA')
            .asString);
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
          oQuery.FieldbyName('CHAVE').asString, FormatDateTime('yyyymm',
          TMeses(MesesAno.Objects[i]).dataini), 2, 4, 2, tvalor, tquant, '', 0);

        oQuery.next;
      end;
      active := false;

    end;
  end;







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
        ' AND  (Quadras.Gleba = Glebas.Cod)' + ' AND (DATA BETWEEN CTOD(''' +
        FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[i]).dataini) +
        ''')  ' + ' and  CTOD(''' + FormatDateTime('mm/dd/yyyy',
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
            odadosParceiro.VerifiqueParceria(FieldbyName('QUA').asString,
              FieldbyName('GLEBA').asString, FieldbyName('CHAVE').asString,
              Data1Fin);
            if (odadosParceiro.EParceiro = true) then
            begin
              if TobjProd(Produtos.Objects[Produtos.IndexOf(tprod)]).Parceria <> 0
              then
                tquant_pa :=
                  ptround(totprod *
                  (TobjProd(Produtos.Objects[Produtos.IndexOf(tprod)]).Parceria
                  / 100), 3);

              if TobjProd(Produtos.Objects[Produtos.IndexOf(tprod)]).Reinvest <> 0
              then
              begin
                tquant_ri :=
                  ptround(tquant_pa *
                  (TobjProd(Produtos.Objects[Produtos.IndexOf(tprod)]).Reinvest
                  / 100), 3);
                tquant_pa := tquant_pa - tquant_ri;
              end;
              tquant_fr := (totprod - tquant_pa);
            end
            else
              tquant_fr := totprod;
            totarea := 0;
            // totprod := totprod +
            PesqeGrave(TableProv, tset, tgleba, oQuery.FieldbyName('Qua')
              .asString, '', '', FormatDateTime('yyyymm',
              TMeses(MesesAno.Objects[i]).dataini), 8, 2, 2, tquant_fr,
              tquant_pa, tprod, totarea);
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

end;

// Parte do Real

function TGerencialRelat.AbreGerencialRelatorio: boolean;
var
  i: Integer;
  str: string;
  filtro: string;
  BMark: TBytes;
  filtrado: boolean;

begin
  if not CrieTabProvGerencial then
    exit;
  try
    oClassPrecos.TabPrecoporTipo.DisableControls;
    filtro := oClassPrecos.TabPrecoporTipo.Filter;
    filtrado := oClassPrecos.TabPrecoporTipo.Filtered;
    BMark := oClassPrecos.TabPrecoporTipo.GetBookMark;

    try
      str := 'SELECT DISTINCT num, tipo FROM modelo WHERE (cod = '''') AND (tipo <> '''') ';

      Modelo := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', Modelo);

      PrepareCompleto_SP;
    except
      result := false;
      ShowMessage('Problemas no Sintetico');

    end;
    result := true;

  finally
    oClassPrecos.TabPrecoporTipo.Filter := filtro;
    oClassPrecos.TabPrecoporTipo.Filtered := filtrado;
    oClassPrecos.TabPrecoporTipo.GotoBookMark(BMark);
    oClassPrecos.TabPrecoporTipo.EnableControls;

  end;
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
      Add('NATUREZA', ftString, 1, false); // Invest, custeio,man.in
      Add('ICODSER', ftiNTEGER, 0, false); // insumo, m.o.
      // Add( 'HISTORICO',ftString,70,false);
      Add('AREA', ftFloat, 0, false);

      Add('PROD_ANT1', ftFloat, 0, false);
      Add('PARC_ANT1', ftFloat, 0, false);
      Add('AREA_ANT1', ftFloat, 0, false);

      Add('PROD_ANT2', ftFloat, 0, false);
      Add('PARC_ANT2', ftFloat, 0, false);
      Add('AREA_ANT2', ftFloat, 0, false);


      Add('BULK_KG', ftFloat, 0, false);
      Add('FINO', ftFloat, 0, false);
      Add('DALTON', ftFloat, 0, false);
      Add('PO', ftFloat, 0, false);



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


function TGerencialRelat.PrepareCompleto_SP: boolean; //STORE PROCEDURE
var
arrayjson, arraymensagens: TJSONArray;
  obool, cod: string;
  i: integer;
  opreco: TPrecoMedio;
begin
PrecoMedio := 0;
  QuantVendido := 0;
  ValorVendido := 0;
  QuantProduzido := 0;
  ValorProduzido := 0;
  if (oClassPrecos <> nil) and (oClassPrecos.oListaPreco <> nil) and
    (oClassPrecos.oListaPreco.Count > 0) then
  begin
    opreco := TPrecoMedio(oClassPrecos.oListaPreco.Objects[0]);
    PrecoMedio := opreco.PMedio;
    QuantVendido := opreco.Quant;
    ValorVendido := opreco.Valor;
  end;
  PrecoEstoque := PrecoMedio;


  if (dmadoFinan.UD_APIMODO) then
  begin
    arrayjson := TJSONArray.Create;
    cod := '    '; // mesmo zerado tem que ter o mesmo tamanho esperado pelo param nchar(4)
    arrayjson.Add('inicio=' + formatdatetime('yyyy-mm-dd', Data1Fin));
    arrayjson.Add('fim=' + formatdatetime('yyyy-mm-dd', Data2Fin));
    arrayjson.Add('TIPORELATORIO=0');
    arrayjson.Add('AGRUPADO=1');
    //@TIPORELATORIO

    arrayjson.Add('sp_numero=411');    //"410", "[dbo].[Relatorio_Gerencial]"
                                       // //"411", "[dbo].[Relatorio_Gerencial_quadras]"

    TableProv := Devolve_SP_SIMPLES(arrayjson,TableProv);

   {
    
    }

 end;

end;

function TGerencialRelat.PrepareCompleto: boolean; // Gerencial

  function PesqeGrave(oTable: TAdoDataSet;
    tsetor, tcentro, tnum, tcodser: string; ttipomov, tipoarq, Ent_Sai: Integer;
    Valor, tquant: double; tproduto: string; totarea: double): boolean;
  var
    tconta: string;
    natureza: string;
  begin
    result := true;
    if Valor = 0 then
      exit;
    natureza := '';
    if (trim(tnum) <> '') then
    begin
      try
        if not((tnum = '37') and (tcodser = '')) then
        begin
          Modelo.Filtered := false;
          Modelo.Filter := 'num = ''' + tnum + '''';
          Modelo.Filtered := true;
          if Modelo.REcordCount > 0 then
            natureza := Modelo.FieldbyName('tipo').asString;
          Modelo.Filtered := false;
          if natureza = 'M' then
            natureza := 'I';
        end;
      except
      end;
    end;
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
      FieldbyName('NATUREZA').asString := natureza;
      FieldbyName('quant').asFloat := tquant;
      FieldbyName('area').asFloat := totarea;
      if Ent_Sai = 1 then
        FieldbyName('SAIDA').asCurrency := (Valor * -1)
      else
        FieldbyName('SAIDA').asCurrency := Valor;
      post;
    end;

  end;

  function PesqeGrave_receitas(oTable: TAdoDataSet;
    tsetor, tcentro, tnum, tcodser: string; ttipomov, tipoarq, Ent_Sai: Integer;
    Valor, tquant: double; tproduto: string; totarea: double): boolean;
  var
    tconta: string;
    natureza: string;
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
      FieldbyName('NATUREZA').asString := natureza;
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
      Filter := '(SETOR = ''' + tsetor + ''') AND ' + '(CENTRO = ''' + tcentro +
        ''') AND ' + '(PROD = ''' + tproduto + ''') ';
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

  function AltereeGraveTipoCacau(oTable: TAdoDataSet;
    tsetor, tcentro, tquadra, tproduto: string; ttipomov: Integer;
    bulk,fino,dalton,po: double): boolean;
  begin
    result := true;
    if (bulk+fino+po+dalton) = 0 then
      exit;


    with oTable do
    begin
      Filter := '(SETOR = ''' + tsetor + ''') AND ' + '(CENTRO = ''' + tcentro +
        ''') AND ' + '(PROD = ''' + tproduto + ''') ';
      Filtered := true;
      if (REcordCount > 0) then
      begin
        Edit;
        FieldbyName('BULK_KG').asFloat := bulk;
        FieldbyName('FINO').asFloat := fino;
        FieldbyName('DALTON').asFloat := dalton;
        FieldbyName('PO').asFloat := po;
        post;
      end
      else
      begin
        Append;
        FieldbyName('SETOR').asString := tsetor;
        FieldbyName('CENTRO').asString := tcentro;
        FieldbyName('ICODSER').asInteger := ttipomov;

        FieldbyName('PROD').asString := tproduto;
        FieldbyName('BULK_KG').asFloat := bulk;
        FieldbyName('FINO').asFloat := fino;
        FieldbyName('DALTON').asFloat := dalton;
        FieldbyName('PO').asFloat := po;

        post;
      end

    end;

  end;



var

  ano, mes, dia: word;
  i, j, z: Integer;
  ind1, ind2, ind3, tipocacau: Integer;
  ponto: TPoint;
  ObjFinAprop: TOBJFIN_APROP;
  tconta: String;
  objReg: TOBJReg;
  RegCentro: TRegCentro;
  RegEstoque: TRegEstoque;
  RegMovFin: TRegMovFin;
  ObjSint: TObjSint;
  oQuery, oQueryFerias: TAdoDataSet;
  QrAreas, QrProdCacauTipos: TAdoDataSet;
  tset, tgleba, tprod: string;
  totprod, totprod_virtual, vlrproduto_virtual, totparceria, totarea,
    vlrproduto: double;

  QuantLinkVenda, VlrLinkvenda, QuantNoLink, VlrNoLink: double;

  str: string;
  tsetor, tproduto: string;
  data1passado, data2passado: TDateTime;
  opreco: TPrecoMedio;
  oClassApropria: TApropPrecoCacau;
  oGerCacauTipo, oGleba: TCacauTipo;

begin

  result := true;
  PrecoMedio := 0;
  QuantVendido := 0;
  ValorVendido := 0;
  QuantProduzido := 0;
  ValorProduzido := 0;
  if (oClassPrecos <> nil) and (oClassPrecos.oListaPreco <> nil) and
    (oClassPrecos.oListaPreco.Count > 0) then
  begin
    opreco := TPrecoMedio(oClassPrecos.oListaPreco.Objects[0]);
    PrecoMedio := opreco.PMedio;
    QuantVendido := opreco.Quant;
    ValorVendido := opreco.Valor;
  end;
  PrecoEstoque := PrecoMedio;

 // if PrecoTipoContrato then
 // begin
  //  oClass
    //GereTabelaProdutoPrecoCacau;
  //end;
  oQuery := TAdoDataSet.Create(self);

  with oQuery do
  begin

    str := 'SELECT SETOR,CENTRO,NUM_MOD,CODSER, SUM(SALARIO) as tsaL , SUM(GRATIF) as tgratif ,SUM(VLR_HXA) as thxa, SUM(VLR_HXN) as tHXN, '
      + ' SUM(VLR_HXS) as thxs , SUM(SALFAM) tsalfam, SUM(INSS) as tinss,' +
      ' SUM(QUANT) as QrQuant, SUM(EDUC) as teduc, SUM(TERC) as tTerc, SUM(FGTS) as tfgts,'
      + ' SUM(FGTS_FE) as tfgts_fe, SUM(FERIAS) as tferias, SUM(DECIMO) as tdecimo, SUM(FGTS_DEC) as tfgts_dec ,'
      + ' SUM(EDUC_FE+EDUC_DEC) as Educ_FE_DEC,SUM(MULTA_FGTS) as Multa_fgts  FROM CUSTOFOLHA as CLTFOLHA'
      + ' where ' + ' ( DATA_FOLHA <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      Data2Fin) + ''')) ' + ' and ( DATA_FOLHA >= CTOD(''' +
      FormatDateTime('mm/dd/yyyy', Data1Fin) + ''') )' +
      ' group by Setor,Centro,Num_mod,CodSer' +
      ' order by Setor,Centro,Num_mod,CodSer';
    oQuery := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', oQuery);

    while not eof do
    begin
      // tsetor :=
      tsetor := SetorAtual(oQuery.FieldbyName('CENTRO').asString);
      if (tsetor = '') then
        tsetor := oQuery.FieldbyName('SETOR').asString;
      PesqeGrave(TableProv, tsetor, // oQuery.FieldbyName('SETOR').asString,
        oQuery.FieldbyName('CENTRO').asString, oQuery.FieldbyName('NUM_MOD')
        .asString, oQuery.FieldbyName('CODSER').asString, 1, 4, 2,
        oQuery.FieldbyName('tSAL').asFloat + oQuery.FieldbyName('tGRATIF')
        .asFloat + oQuery.FieldbyName('tHXA').asFloat +
        oQuery.FieldbyName('tHXN').asFloat + oQuery.FieldbyName('tHXS').asFloat
        + oQuery.FieldbyName('tfgts').asFloat + oQuery.FieldbyName('tferias')
        .asFloat + oQuery.FieldbyName('tfgts_fe').asFloat +
        oQuery.FieldbyName('tdecimo').asFloat + oQuery.FieldbyName('tfgts_dec')
        .asFloat + oQuery.FieldbyName('teduc').asFloat +
        oQuery.FieldbyName('tterc').asFloat + oQuery.FieldbyName('Educ_FE_DEC')
        .asFloat, // + oQuery.FieldbyName('multa_fgts').asFloat,
        oQuery.FieldbyName('qrquant').asFloat, '', 0);

      oQuery.next;
    end;
  end;
  oQuery.Destroy;






  // Folha Trabalhadores (tipo = 1)


  // Insumos do Estoque (tipo = 2)

  oQuery := TAdoDataSet.Create(self);
  with oQuery do
  begin
    str := 'SELECT SETOR,GLEBA,NUM_MOD,CODSER, SUM(VALOR) as tval, SUM(QUANT) as tquant '
      + '  FROM MOVEST ' + ' where ' + ' ( DATA <= CTOD(''' +
      FormatDateTime('mm/dd/yyyy', Data2Fin) + ''') ) ' +
      ' and ( DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy', Data1Fin) +
      ''') )' + ' and ( TIPO = ''S'') ' + ' and ( TIPO2 = '''') ' +
      ' group by Setor,Gleba,Num_mod,CodSer' +
      ' order by Setor,Gleba,Num_mod,Codser';

    oQuery := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '', oQuery);

    while not eof do
    begin

      tsetor := SetorAtual(oQuery.FieldbyName('GLEBA').asString);
      if (tsetor = '') then
        tsetor := oQuery.FieldbyName('SETOR').asString;
      PesqeGrave(TableProv, tsetor, oQuery.FieldbyName('GLEBA').asString,
        oQuery.FieldbyName('NUM_MOD').asString, oQuery.FieldbyName('CODSER')
        .asString, 2, 2, 2, oQuery.FieldbyName('tval').asFloat, 0, '', 0);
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
      tsetor := SetorAtual(oQuery.FieldbyName('GLEBA').asString);
      if (tsetor = '') then
        tsetor := oQuery.FieldbyName('SETOR').asString;

      PesqeGrave(TableProv, tsetor, // oQuery.FieldbyName('SETOR').asString,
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
      tsetor := SetorAtual(oQuery.FieldbyName('GLEBA').asString);
      if (tsetor = '') then
        tsetor := oQuery.FieldbyName('SETOR').asString;

      PesqeGrave(TableProv, tsetor, // oQuery.FieldbyName('SETOR').asString,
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
      tsetor := SetorAtual(oQuery.FieldbyName('GLEBA').asString);
      if (tsetor = '') then
        tsetor := oQuery.FieldbyName('SETOR').asString;

      PesqeGrave(TableProv, tsetor, // oQuery.FieldbyName('SETOR').asString,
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
      ''') )' + ' and ( DBCR = ''C'') ' + ' and ( GRUPO = 11  ) ' +
      ' group by Setor,Gleba,Num_mod,CodSer ' +
      ' order by Setor,Gleba,Num_mod,Codser ';

    oQuery := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '', oQuery);
    while not eof do
    begin
      tsetor := SetorAtual(oQuery.FieldbyName('GLEBA').asString);
      if (tsetor = '') then
        tsetor := oQuery.FieldbyName('SETOR').asString;

      PesqeGrave(TableProv, tsetor, // oQuery.FieldbyName('SETOR').asString,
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
  if (dmAdoFinan.TabelasDBF.IndexOf('RATEIODB') <> -1) then
  begin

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
  end;

  /// // Pesquisas Para a Producao e Produtividade das Áreas
  // só para o cacau...
  tproduto := '  1';
  QrAreas := TAdoDataSet.Create(self);
  QrAreas := DevolveQuery('SELECT QUA,HA,AIR,CENT FROM AREAS',
    dmAdoFinan.PATH_TRABALHO, '', QrAreas);

  if PrecoTipoContrato then
  begin
   // GereTabelaProdutoPrecoCacau;
    oClassApropria := TApropPrecoCacau.Create;
    oClassApropria.Execute(Data1Fin, Data2Fin, oClassPrecos);
   // oGleba := oClassApropria.PegueLnkSetor(' 2');
   // ShowMessage(Floattostr(oGleba.Bulk_lkQUANT+oGleba.Bulk_NolkQUANT+
    //  oGleba.Fino_lkQUANT+oGleba.Fino_NolkQUANT+
    //  oGleba.Dalton_lkQUANT+oGleba.Dalton_NolkQUANT+
    //  oGleba.Po_NolkQUANT));
  end;

  oQuery := TAdoDataSet.Create(self);
  str := 'Select Produto.Setor ,Quadras.Gleba ,produto.Qua,produto.PROD  , '
  +'SUM(QUANT_FR) as tprod, SUM(QUANT_PA) as tparceria, SUM(QUANT_RI) as tRemun, SUM(QUANT) as totprod  FROM Produto,'
    + ' Quadras where  (PRODUTO.QUA = Quadras.QUA) and ' +
       ' (DATAP BETWEEN CTOD(''' +
    FormatDateTime('mm/dd/yyyy', Data1Fin) + ''')  ' + ' and  CTOD(''' +
    FormatDateTime('mm/dd/yyyy', Data2Fin) + ''')) ' +
    ' and (alltrim(dtos(Quadras.FIM)) = '''')' +
     ' and (PROD = ''' + tproduto +
    ''') ' + ' group by Produto.setor,Quadras.Gleba,Produto.Qua,produto.Prod ' +
    ' order by Produto.setor,Quadras.Gleba,produto.Qua,produto.Prod ';

 

  QuantProduzido := 0;
  oGerCacauTipo := TCacauTipo.Create;
  oQuery := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', oQuery);
  with oQuery do
  begin
    while not eof do
    begin
      tset := FieldbyName('SETOR').asString;
      tgleba := FieldbyName('GLEBA').asString;
      tprod := FieldbyName('PROD').asString;
      totprod := 0;
      totparceria := 0;
      totarea := 0;
      while ((not eof) and (tset = FieldbyName('SETOR').asString) and
        (tgleba = FieldbyName('GLEBA').asString) and
        (tprod = FieldbyName('PROD').asString)) do
      begin
        totprod := totprod + FieldbyName('tprod').asFloat +
          FieldbyName('tremun').asFloat;
        totparceria := totparceria + oQuery.FieldbyName('tparceria').asFloat;

        WITH QrAreas do
        begin
          Filter := 'QUA = ''' + oQuery.FieldbyName('Qua').asString + '''';
          Filtered := true;
          if REcordCount > 0 then
          begin
            totarea := totarea + ((FieldbyName('HA').asFloat * 10000) +
              (FieldbyName('AIR').asFloat * 100) + FieldbyName('CENT')
              .asFloat) / 10000;
          end;
          Filtered := false;
        end;

        next;
      end;
   

      PesqeGrave(TableProv, tset, tgleba, '', '', 8, 2, 2, totprod, totparceria,
        tprod, totarea);
      if CrieReceitaCacau then
      begin
        if PrecoTipoContrato then
        begin

          oGleba := oClassApropria.PegueLnkGleba(tset, tgleba);


          if (oGleba.Bulk_lkValor <> 0) then
            PesqeGrave_receitas(TableProv, tset, tgleba, '37', '833', 21, 2, 1,
              oGleba.Bulk_lkValor, 0, '', 0);

          if (oGleba.Bulk_NolkValor <> 0) then
            PesqeGrave_receitas(TableProv, tset, tgleba, '72', '833', 21, 2, 1,
              oGleba.Bulk_NolkValor, 0, '', 0);

          if (oGleba.Fino_lkValor <> 0) then
            PesqeGrave_receitas(TableProv, tset, tgleba, '37', ' 54', 21, 2, 1,
              oGleba.Fino_lkValor, 0, '', 0);

          if (oGleba.Fino_NolkValor <> 0) then
            PesqeGrave_receitas(TableProv, tset, tgleba, '72', ' 54', 21, 2, 1,
              oGleba.Fino_NolkValor, 0, '', 0);

          if (oGleba.Dalton_lkValor <> 0) then
            PesqeGrave_receitas(TableProv, tset, tgleba, '37', ' 64', 21, 2, 1,
              oGleba.Dalton_lkValor, 0, '', 0);

          if (oGleba.Dalton_NolkValor <> 0) then
            PesqeGrave_receitas(TableProv, tset, tgleba, '72', ' 64', 21, 2, 1,
              oGleba.Dalton_NolkValor, 0, '', 0);


            AltereeGraveTipoCacau(TableProv, tset, tgleba,'', tprod, 99,
            oGleba.Bulk_lkQUANT +  oGleba.Bulk_NolkQUANT,
            oGleba.Fino_lkQUANT +  oGleba.Fino_NolkQUANT,
            (oGleba.Dalton_lkQUANT +  oGleba.Dalton_NolkQUANT),
            oGleba.Po_noLkQuant );


          oGerCacauTipo.Bulk_lkQUANT := oGerCacauTipo.Bulk_lkQUANT +
            oGleba.Bulk_lkQUANT;
          oGerCacauTipo.Bulk_lkValor := oGerCacauTipo.Bulk_lkValor +
            oGleba.Bulk_lkValor;

          oGerCacauTipo.Fino_lkQUANT := oGerCacauTipo.Fino_lkQUANT +
            oGleba.Fino_lkQUANT;
          oGerCacauTipo.Fino_lkValor := oGerCacauTipo.Fino_lkValor +
            oGleba.Fino_lkValor;



          oGerCacauTipo.Dalton_lkQUANT := oGerCacauTipo.Dalton_lkQUANT +
            oGleba.Dalton_lkQUANT;
          oGerCacauTipo.Dalton_lkValor := oGerCacauTipo.Dalton_lkValor +
            oGleba.Dalton_lkValor;

          oGerCacauTipo.Bulk_NoLkQUANT := oGerCacauTipo.Bulk_NoLkQUANT +
            oGleba.Bulk_NoLkQUANT;
          oGerCacauTipo.Bulk_NolkValor := oGerCacauTipo.Bulk_NolkValor +
            oGleba.Bulk_NolkValor;

          oGerCacauTipo.Fino_NoLkQUANT := oGerCacauTipo.Fino_NoLkQUANT +
            oGleba.Fino_NoLkQUANT;
          oGerCacauTipo.Fino_NolkValor := oGerCacauTipo.Fino_NolkValor +
            oGleba.Fino_NolkValor;

          oGerCacauTipo.Dalton_NoLkQUANT := oGerCacauTipo.Dalton_NoLkQUANT +
            oGleba.Dalton_NoLkQUANT;
          oGerCacauTipo.Dalton_NolkValor := oGerCacauTipo.Dalton_NolkValor +
            oGleba.Dalton_NolkValor;

        end
        else
        begin

          if tprod = '  1' then
          begin
            vlrproduto := (totprod * PrecoMedio);
            QuantProduzido := QuantProduzido + totprod;

            ValorProduzido := ValorProduzido + vlrproduto;
            PesqeGrave_receitas(TableProv, tset, tgleba, '37', '', 21, 2, 1,
              vlrproduto, 0, '', 0);
          end;
        end;
      end;

    end;
  end;
  // aglomerados
  if PrecoTipoContrato then
  begin
    if ((oGerCacauTipo.Bulk_lkValor + oGerCacauTipo.Fino_lkValor +
      oGerCacauTipo.Dalton_lkValor) <> 0) or
      ((oGerCacauTipo.Bulk_NolkValor + oGerCacauTipo.Fino_NolkValor +
      oGerCacauTipo.Dalton_NolkValor) <> 0) then
    begin
      // cacau produzido no periodo com os preços de vendas de contratos ligados
      // e, na falta, o valor de venda é calculado a partir do preço médio
      // por tipo de cacau (bulk,fino,dalton)
      if (oGerCacauTipo.Bulk_lkValor <> 0) then
        PesqeGrave_receitas(TableProv, '20', '2003', '58', '833', 21, 1, 2,
          oGerCacauTipo.Bulk_lkValor + oGerCacauTipo.Bulk_NolkValor, 0, '', 0);
      if (oGerCacauTipo.Fino_lkValor <> 0) then
        PesqeGrave_receitas(TableProv, '20', '2003', '58', ' 54', 21, 1, 2,
          oGerCacauTipo.Fino_lkValor + oGerCacauTipo.Fino_NolkValor, 0, '', 0);
      if (oGerCacauTipo.Dalton_lkValor <> 0) then
        PesqeGrave_receitas(TableProv, '20', '2003', '58', ' 64', 21, 1, 2,
          oGerCacauTipo.Dalton_lkValor + oGerCacauTipo.Dalton_NolkValor,
          0, '', 0);

      // aqui devo publicar a diferença entre o cacau produzido e o vendido (considerando os contratos de vendas)
      // por tipo de cacau (encontrando o valor de cada tipo pelo preço medio)
      // bulk
      tipocacau := 0;
      QuantProduzido := oGerCacauTipo.Bulk_lkQUANT +
        oGerCacauTipo.Bulk_NoLkQUANT;
      if QuantProduzido > 0 then
      begin
        oClassPrecos.TabPrecoporTipo.Filter := '(TIPOPROD = ' +
          inttostr(tipocacau) + ' ) and (CERTIF = -1)';
        oClassPrecos.TabPrecoporTipo.Filtered := true;
        QuantVendido := 0;
        if oClassPrecos.TabPrecoporTipo.REcordCount = 0 then
          PrecoMedio := TPrecoMedio(oClassPrecos.oListaPreco.Objects[0]).PMedio
        else
          PrecoMedio := oClassPrecos.TabPrecoporTipo.FieldbyName
            ('PMedio').asFloat;
        QuantVendido := oClassPrecos.TabPrecoporTipo.FieldbyName
          ('Quant').asFloat;
        vlrproduto :=
          ptround(((QuantProduzido - QuantVendido) * PrecoMedio), 2);
        PesqeGrave_receitas(TableProv, '20', '2003', '72', '833', 21, 1, 1,
          vlrproduto, 0, '', 0);

      end;
      tipocacau := 1;
      QuantProduzido := oGerCacauTipo.Fino_lkQUANT +
        oGerCacauTipo.Fino_NoLkQUANT;
      if QuantProduzido > 0 then
      begin
        oClassPrecos.TabPrecoporTipo.Filter := '(TIPOPROD = ' +
          inttostr(tipocacau) + ' ) and (CERTIF = -1)';
        oClassPrecos.TabPrecoporTipo.Filtered := true;
        QuantVendido := 0;
        if oClassPrecos.TabPrecoporTipo.REcordCount = 0 then
          PrecoMedio := TPrecoMedio(oClassPrecos.oListaPreco.Objects[0]).PMedio
        else
          PrecoMedio := oClassPrecos.TabPrecoporTipo.FieldbyName
            ('PMedio').asFloat;
        QuantVendido := oClassPrecos.TabPrecoporTipo.FieldbyName
          ('Quant').asFloat;
        vlrproduto :=
          ptround(((QuantProduzido - QuantVendido) * PrecoMedio), 2);
        PesqeGrave_receitas(TableProv, '20', '2003', '72', ' 54', 21, 1, 1,
          vlrproduto, 0, '', 0);
      end;

      tipocacau := 11;
      QuantProduzido := oGerCacauTipo.Dalton_lkQUANT +
        oGerCacauTipo.Dalton_NoLkQUANT;
      if QuantProduzido > 0 then
      begin
        oClassPrecos.TabPrecoporTipo.Filter := '(TIPOPROD = ' +
          inttostr(tipocacau) + ' ) and (CERTIF = -1)';
        oClassPrecos.TabPrecoporTipo.Filtered := true;
        QuantVendido := 0;
        if oClassPrecos.TabPrecoporTipo.REcordCount = 0 then
          PrecoMedio := TPrecoMedio(oClassPrecos.oListaPreco.Objects[0]).PMedio
        else
          PrecoMedio := oClassPrecos.TabPrecoporTipo.FieldbyName
            ('PMedio').asFloat;
        QuantVendido := oClassPrecos.TabPrecoporTipo.FieldbyName
          ('Quant').asFloat;
        vlrproduto :=
          ptround(((QuantProduzido - QuantVendido) * PrecoMedio), 2);
        PesqeGrave_receitas(TableProv, '20', '2003', '72', ' 64', 21, 1, 1,
          vlrproduto, 0, '', 0);

      end;

    end;

  end
  else
  begin
    if (QuantProduzido > 0) then
    begin
      vlrproduto := ptround(QuantProduzido * PrecoMedio, 2); // estoque

      PesqeGrave_receitas(TableProv, '20', '2003', '58', '', 21, 1, 2,
        vlrproduto, 0, '', 0);

      if (QuantProduzido > QuantVendido) then
      begin
        // abata o que foi apropriado pelas fazendas das receitas de venda
        vlrproduto :=
          ptround(((QuantProduzido - QuantVendido) * PrecoMedio), 2);
        // estoque

        PesqeGrave_receitas(TableProv, '20', '2003', '37', '', 21, 1, 1,
          vlrproduto, 0, '', 0);

      end;
    end;

  end;



  // oQuery.Destroy;

  // pRODUTIVIDADE PASSADA
  //
  // oQuery := TAdoDataSet.Create(self);

  DecodeDate(Data1Fin, ano, mes, dia);
  data1passado := EncodeDate((ano - 1), mes, dia);

  DecodeDate(Data2Fin, ano, mes, dia);
  data2passado := EncodeDate((ano - 1), mes, dia);

  str := 'Select Produto.Setor ,Quadras.Gleba ,produto.Qua,produto.PROD  , SUM(QUANT_FR) as tprod, SUM(QUANT_PA) as tparceria, SUM(QUANT_RI) as tRemun, SUM(QUANT) as totprod  FROM Produto,'
    + ' Quadras, Glebas where  (PRODUTO.QUA = Quadras.QUA) and ' +
    ' (Quadras.Gleba = Glebas.Cod) ' + ' AND (DATAP BETWEEN CTOD(''' +
    FormatDateTime('mm/dd/yyyy', data1passado) + ''')  ' + ' and  CTOD(''' +
    FormatDateTime('mm/dd/yyyy', data2passado) + ''')) ' +
    ' and (alltrim(dtos(Quadras.FIM)) = '''')' +
    ' and (alltrim(dtos(Glebas.FIM)) = '''')' + ' and (PROD = ''' + tproduto +
    ''') ' + ' group by Produto.setor,Quadras.Gleba,Produto.Qua,produto.Prod ' +
    ' order by Produto.setor,Quadras.Gleba,produto.Qua,produto.Prod ';

  oQuery := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', oQuery);

  with oQuery do
  begin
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
        totparceria := totparceria + oQuery.FieldbyName('tparceria').asFloat;
        WITH QrAreas do
        begin
          Filter := 'QUA = ''' + oQuery.FieldbyName('Qua').asString + '''';
          Filtered := true;
          if REcordCount > 0 then
          begin
            totarea := totarea + ((FieldbyName('HA').asFloat * 10000) +
              (FieldbyName('AIR').asFloat * 100) + FieldbyName('CENT')
              .asFloat) / 10000;
          end;
          Filtered := false;
        end;
        next;
      end;
      AltereeGrave(TableProv, tset, tgleba, tprod, 99, totprod,
        totparceria, totarea);
    end;
  end;
  oQuery.Destroy;

end;

/// / ACOMPANHE ORÇAMENTO DOS GERENTES (MODELO PAINEIRAS)

function TGerencialRelat.AbreAcompanheOrcamento: boolean;
var
  i: Integer;
  str: string;
begin
  if not Orc_CrieTabProvGerencial then
    exit;
  if not Orc_CrieTabMaterial then
    exit;

  try
    str := 'SELECT DISTINCT num, tipo FROM modelo WHERE (cod = '''') AND (tipo <> '''') ';

    Modelo := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', Modelo);

    Orc_PrepareCompleto
  except
    result := false;
    ShowMessage('Problemas no Sintetico');
    exit;
  end;
  result := true;

end;

function TGerencialRelat.Orc_CrieTabMaterial: boolean;
var
  i: Integer;
  ano, mes, dia: word;
  anomes, passo_sum, group_sum, virgula: string;
  tdata: Tdate;
begin

  result := false;
  with TableMaterial do
  begin
    Name := 'MAT_ORC';

    RecordSet := nil;
    Fields.Clear;

    with FieldDefs do
    begin
      Clear;

      // FieldbyName('SETOR').asString := tsetor;

      Add('NATUREZA', ftString, 1, false); // Invest, custeio,man.in

      // Add('NUMCATEGORIA', ftiNTEGER, 0, false);
      Add('SETOR', ftString, 2, false);
      Add('CENTRO', ftString, 4, false);
      Add('CODMAT', ftString, 4, false);
      Add('UNID', ftString, 3, false);
      Add('DESCMAT', ftString, 40, false);
      // Add('NUM_MOD', ftString, 2, false);
      // Add('CODSER', ftString, 3, false);

      Add('QUANT', ftFloat, 0, false);
      Add('VALOR', ftFloat, 0, false);

      tdata := Data1Fin;
      while tdata <= Data2Fin do
      begin
        anomes := FormatDateTime('yyyymm', tdata);
        Add('QUANT' + anomes, ftFloat, 0, false);
        Add('VALOR' + anomes, ftFloat, 0, false);

        DecodeDate(tdata, ano, mes, dia);
        INC(mes, 1);
        IF mes > 12 then
        begin
          mes := 1;
          INC(ano, 1);
        end;
        tdata := EncodeDate(ano, mes, 1);
      end;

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

function TGerencialRelat.Orc_CrieTabLancamentos: boolean;
var
  i: Integer;
  ano, mes, dia: word;
  anomes, passo_sum, group_sum, virgula: string;
  tdata: Tdate;
begin

  result := false;
  with TableCtaCentr do
  begin
    Name := 'CTACENTR_ORC';

    RecordSet := nil;
    Fields.Clear;

    with FieldDefs do
    begin
      Clear;

      // FieldbyName('SETOR').asString := tsetor;

      Add('NATUREZA', ftString, 1, false); // Invest, custeio,man.in

      Add('ORIGEM', ftiNTEGER, 0, false);

      Add('TPMOV', ftiNTEGER, 0, false);
      // Add('NUMCATEGORIA', ftiNTEGER, 0, false);
      Add('SETOR', ftString, 2, false);
      Add('CENTRO', ftString, 4, false);
      Add('HISTORICO', ftString, 70, false);
      // Add('UNID', ftString, 3, false);
      // Add('DESCMAT', ftString, 40, false);
      // Add('NUM_MOD', ftString, 2, false);
      // Add('CODSER', ftString, 3, false);

      // Add('QUANT', ftFloat, 0, false);
      Add('VALOR', ftFloat, 0, false);

      tdata := Data1Fin;
      while tdata <= Data2Fin do
      begin
        anomes := FormatDateTime('yyyymm', tdata);
        // Add('QUANT' + anomes, ftFloat, 0, false);
        Add('VALOR' + anomes, ftFloat, 0, false);

        DecodeDate(tdata, ano, mes, dia);
        INC(mes, 1);
        IF mes > 12 then
        begin
          mes := 1;
          INC(ano, 1);
        end;
        tdata := EncodeDate(ano, mes, 1);
      end;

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

Function TGerencialRelat.Orc_CrieTabProvGerencial: boolean;
var
  i: Integer;
  ano, mes, dia: word;
  anomes, passo_sum, group_sum, virgula: string;
  tdata: Tdate;
begin

  result := false;
  with TableProv do
  begin
    Name := 'PROV_ORC';

    RecordSet := nil;
    Fields.Clear;

    with FieldDefs do
    begin
      Clear;

      // FieldbyName('SETOR').asString := tsetor;

      Add('NATUREZA', ftString, 1, false); // Invest, custeio,man.in

      Add('NUMCATEGORIA', ftiNTEGER, 0, false);
      Add('SETOR', ftString, 2, false);
      Add('GLECAD', ftString, 4, false);

      if (TipoRelatorio = 0) then
        Add('CENTRO', ftString, 4, false)
      else
      begin
        Add('NUM_MOD', ftString, 2, false);
        Add('CODSER', ftString, 3, false);
      end;

      Add('DEMI', ftDAte, 0, false);

      // onde o trabalhador deveria estar classificado
      Add('CENTRO_ORC', ftString, 4, false);
      Add('SETOR_ORC', ftString, 2, false);
      Add('NATUREZA_ORC', ftString, 1, false);

      // Add('NUM_MOD', ftString, 2, false);
      // Add('CODSER', ftString, 3, false);
      Add('TRAB', ftString, 4, false); // coorresponde à PROD no modelo.dbf

      Add('TOTAL', ftFloat, 0, false);
      Add('HEFETIVA', ftFloat, 0, false);
      // Add('APOIO', ftFloat, 0, false);
      // Add('CUSTEIO', ftFloat, 0, false);
      // Add('INVEST', ftFloat, 0, false);

      tdata := Data1Fin;
      while tdata <= Data2Fin do
      begin
        anomes := FormatDateTime('yyyymm', tdata);
        Add('TOTAL' + anomes, ftFloat, 0, false);
        Add('HEFETIVA' + anomes, ftFloat, 0, false);
        // Add('CUSTEIO' + anomes, ftFloat, 0, false);
        // Add('INVEST' + anomes, ftFloat, 0, false);

        DecodeDate(tdata, ano, mes, dia);
        INC(mes, 1);
        IF mes > 12 then
        begin
          mes := 1;
          INC(ano, 1);
        end;
        tdata := EncodeDate(ano, mes, 1);
      end;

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

function TGerencialRelat.Orc_PrepareCompleto: boolean; // Gerencial

  function PesqeGrave_ORC(oTable: TAdoDataSet; tsetor, tsetor_outro, tanomes,
    ttipo, tcategoria, tcentro, ttrab, glecad, tnum, tcodser: string;
    ttipomov, tipoarq, Ent_Sai: Integer; Valor, Hefetiva: double): boolean;
  var
    tconta: string;
    natureza: string;
    numcategoria, i: Integer;
    // anomes:string;
  begin
    result := true;
    if Valor = 0 then
      exit;
    natureza := ttipo;
    if trim(natureza) = '' then
      natureza := 'A' // apoio
    else if ttipo = 'M' then
      natureza := 'I'
    else if natureza = 'R' then
    begin
      // Valor := Valor * -1;
      natureza := 'C';
    end;

    // o acompanhamento aqui será por trabalhador
    // primeiro em que tipo ele trabalhou (Apoio,custeio ou investimento)
    // a categoria e a gleba cadastrada indica
    // TRABALHADOR RURAL  e (60 0u abaixo) (60 = geral) abaixo (gleba)
    //
    numcategoria := 0;
    Categoria.Filtered := false;
    Categoria.Filter := 'DESCRICAO = ' + QuotedStr(tcategoria);
    Categoria.Filtered := true;
    if Categoria.REcordCount > 0 then
      numcategoria := Categoria.FieldbyName('NUMCAT').asInteger;
    if (numcategoria = 14) and (Copy(glecad, 3, 2) <> '60') then
    begin
      dmAdoFinan.AtualQuery('QUADRAS');
      with dmAdoFinan.QrQuadras do
      begin
        Filtered := false;
        Filter := '(GLEBA = ' + QuotedStr(glecad) + ') ' + 'and (FIM < #' +
          FormatDateTime('dd/mm/yyyy', strtodate('01/01/1900')) + '#) ';
        Filtered := true;
        if REcordCount > 0 then // se a gleba não fôr de produção
        begin
          numcategoria := numcategoria + 10;
        end;
        Filtered := false;
      end;

    end;

    // if (numcategoria = 14) then
    // if (Copy(glecad, 3, 2) >= '60') then
    // numcategoria := numcategoria + 10;

    with oTable do
    begin
      // trab e glecad são unívocos (ou seja, 1 trab para uma glecad)
      if tsetor <> tsetor_outro then
        tsetor := tsetor_outro;
      if (TipoRelatorio = 0) then

        Filter := '(SETOR = ''' + tsetor + ''') AND ' + '(TRAB = ''' + ttrab +
          ''') AND ' + '(CENTRO = ''' + tcentro + ''') AND ' + ' (GLECAD = ''' +
          glecad + ''') AND ' + '(NUMCATEGORIA = ' +
          inttostr(numcategoria) + ')'
      else
        Filter := '(SETOR = ''' + tsetor + ''') AND ' + '(TRAB = ''' + ttrab +
          ''') AND ' + '(NUM_MOD = ''' + tnum + ''') AND ' + '(CODSER = ''' +
          tcodser + ''') AND ' + ' (GLECAD = ''' + glecad + ''') AND ' +
          '(NUMCATEGORIA = ' + inttostr(numcategoria) + ')';

      Filtered := true;
      if REcordCount > 0 then
      begin
        Edit;
        FieldbyName('TOTAL').asFloat := FieldbyName('TOTAL').asFloat + Valor;
        FieldbyName('HEFETIVA').asFloat := FieldbyName('HEFETIVA').asFloat
          + Hefetiva;
        { if natureza = 'A' then
          FieldbyName('APOIO').asFloat := FieldbyName('APOIO').asFloat + Valor
          else if natureza = 'I' then
          FieldbyName('INVEST').asFloat := FieldbyName('INVEST').asFloat + Valor
          else if natureza = 'C' then
          FieldbyName('CUSTEIO').asFloat := FieldbyName('CUSTEIO')
          .asFloat + Valor; }
        FieldbyName('TOTAL' + tanomes).asFloat := FieldbyName('TOTAL' + tanomes)
          .asFloat + Valor;
        FieldbyName('HEFETIVA' + tanomes).asFloat :=
          FieldbyName('HEFETIVA' + tanomes).asFloat + Hefetiva;

        { if natureza = 'A' then
          FieldbyName('APOIO' + tanomes).asFloat :=
          FieldbyName('APOIO' + tanomes).asFloat + Valor
          else if natureza = 'I' then
          FieldbyName('INVEST' + tanomes).asFloat :=
          FieldbyName('INVEST' + tanomes).asFloat + Valor
          else if natureza = 'C' then
          FieldbyName('CUSTEIO' + tanomes).asFloat :=
          FieldbyName('CUSTEIO' + tanomes).asFloat + Valor; }

        post;
      end
      else
      begin
        Append;
        FieldbyName('SETOR').asString := tsetor;
        FieldbyName('GLECAD').asString := glecad;
        FieldbyName('TRAB').asString := ttrab;
        if TipoRelatorio = 0 then
          FieldbyName('CENTRO').asString := tcentro
        else
        begin
          FieldbyName('NUM_MOD').asString := tnum;
          FieldbyName('CODSER').asString := tcodser;
        end;

        FieldbyName('NUMCATEGORIA').asInteger := numcategoria;
        FieldbyName('NATUREZA').asString := natureza;

        FieldbyName('TOTAL').asFloat := Valor;
        FieldbyName('TOTAL' + tanomes).asFloat := Valor;
        FieldbyName('HEFETIVA').asFloat := Hefetiva;
        FieldbyName('HEFETIVA' + tanomes).asFloat := Hefetiva;

        { if natureza = 'A' then
          begin
          FieldbyName('APOIO').asFloat := Valor;
          FieldbyName('APOIO' + tanomes).asFloat := Valor
          end
          else if natureza = 'I' then
          begin
          FieldbyName('INVEST').asFloat := Valor;
          FieldbyName('INVEST' + tanomes).asFloat := Valor
          end
          else if natureza = 'C' then
          begin
          FieldbyName('CUSTEIO').asFloat := Valor;
          FieldbyName('CUSTEIO' + tanomes).asFloat := Valor;
          end;
        }
        post;
      end;
      Filtered := false;
    end;

  end;

  function Classifique_Trabalhador_Glecad(oTable: TAdoDataSet): boolean;
  var
    tglecad, tsetor, ttrab, tnatureza: string;
    // anomes:string;
    BMark: TBytes;
    tabela_Pesq: TAdoDataSet;
    tabela_Pesq_Natureza: TAdoDataSet;
    tdemi: Tdate;
    // num : integer;
  begin

    result := false;
    tabela_Pesq := TAdoDataSet.Create(self);
    with tabela_Pesq do
    begin
      RecordSet := nil;
      Fields.Clear;

      with FieldDefs do
      begin
        Clear;
        Add('NATUREZA', ftString, 1, false);
        Add('SETOR', ftString, 2, false); //
        Add('GLEBA', ftString, 4, false); // Invest, custeio,man.in
        Add('TOTAL', ftFloat, 0, false);
        // Add('HEFETIVA', ftFloat, 0, false);
        // Add('APOIO', ftFloat, 0, false);
        // Add('CUSTEIO', ftFloat, 0, false);
        // Add('INVEST', ftFloat, 0, false);
      end;

      try

        CreateDataSet;
      except
        ShowMessage('Erro ao Criar Tabela Pesquisa');
        exit;
      end;
    end;

    with oTable do
    begin
      Sort := 'TRAB,setor,natureza'; // ,TOTAL DESC';
      // num := 0;
      First;
      while (not eof) do
      begin
        ttrab := FieldbyName('TRAB').asString;
        // Verifica se trabalhador foi demitido...
        tdemi := CLTCAD_Demi(ttrab);

        BMark := GetBookMark;
        tglecad := FieldbyName('GLECAD').asString; // GLEBA DO CADASTRO

        tabela_Pesq.RecordSet := nil;
        tabela_Pesq.CreateDataSet;

        while (not eof) and (FieldbyName('TRAB').asString = ttrab) do
        begin
          tabela_Pesq.Filtered := false;
          tabela_Pesq.Filter := '(SETOR = ' +
            QuotedStr(FieldbyName('SETOR').asString) + ') and ' + '(NATUREZA = '
            + QuotedStr(FieldbyName('NATUREZA').asString) + ') ';

          tabela_Pesq.Filtered := true;

          if (tabela_Pesq.REcordCount > 0) then
          begin
            tabela_Pesq.Edit;
            tabela_Pesq.FieldbyName('TOTAL').asFloat :=
              tabela_Pesq.FieldbyName('TOTAL').asFloat +
              FieldbyName('TOTAL').asFloat;
            tabela_Pesq.post;
          end
          else
          begin
            tabela_Pesq.Append;
            tabela_Pesq.FieldbyName('SETOR').asString :=
              FieldbyName('SETOR').asString;
            tabela_Pesq.FieldbyName('NATUREZA').asString :=
              FieldbyName('NATUREZA').asString;

            tabela_Pesq.FieldbyName('TOTAL').asFloat :=
              FieldbyName('TOTAL').asFloat;
            tabela_Pesq.post;
          end;

          next;
        end;

        tabela_Pesq.Filtered := false;
        tabela_Pesq.Sort := 'TOTAL DESC';
        tabela_Pesq.First;
        tsetor := tabela_Pesq.FieldbyName('SETOR').asString;

        tnatureza := tabela_Pesq.FieldbyName('NATUREZA').asString;

        GotoBookMark(BMark);

        while (not eof) and (FieldbyName('TRAB').asString = ttrab) do
        begin
          Edit;
          // FieldbyName('CENTRO_ORC').asString := tglecad;
          FieldbyName('SETOR_ORC').asString := tsetor;
          FieldbyName('NATUREZA_ORC').asString := tnatureza;
          FieldbyName('DEMI').asDateTime := tdemi;
          post;
          next;
        end;
      end;

    end;

  end;

  function PesqeGrave_Material_ORC(oTable: TAdoDataSet;
    tsetor, tanomes, ttipo, tcodmat: string; tipoarq: Integer;
    Quant, Valor: double): boolean;
  var
    i: Integer;
    natureza: string;
    // anomes:string;
  begin
    result := true;
    if (Valor = 0) and (Quant = 0) then
      exit;

    natureza := '';
    natureza := ttipo;
    if natureza = '' then
      natureza := 'A' // apoio
    else if ttipo = 'M' then
      natureza := 'I'
    else if natureza = 'R' then
    begin
      // Valor := Valor * -1;
      // Quant := Quant * -1;
      natureza := 'C';
    end;

    with oTable do
    begin
      Filter := '(SETOR = ' + QuotedStr(tsetor) + ') AND ' + '(CODMAT = ' +
        QuotedStr(tcodmat) + ') AND (NATUREZA = ' + QuotedStr(natureza) + ')';

      Filtered := true;
      if REcordCount > 0 then
      begin
        Edit;
        FieldbyName('VALOR').asFloat := FieldbyName('VALOR').asFloat + Valor;
        FieldbyName('QUANT').asFloat := FieldbyName('QUANT').asFloat + Quant;

        FieldbyName('VALOR' + tanomes).asFloat := FieldbyName('VALOR' + tanomes)
          .asFloat + Valor;
        FieldbyName('QUANT' + tanomes).asFloat := FieldbyName('QUANT' + tanomes)
          .asFloat + Quant;
        post;
      end
      else
      begin
        Append;
        FieldbyName('SETOR').asString := tsetor;
        FieldbyName('CODMAT').asString := tcodmat;
        FieldbyName('NATUREZA').asString := natureza;

        FieldbyName('VALOR').asFloat := Valor;
        FieldbyName('QUANT').asFloat := Quant;

        FieldbyName('VALOR' + tanomes).asFloat := Valor;
        FieldbyName('QUANT' + tanomes).asFloat := Quant;

        post;
      end;
      Filtered := false;
    end;

  end;

  function PesqeGrave_CompraDireta(oTable: TAdoDataSet;
    tsetor, tanomes, ttipo, thistorico, tcentro: string;
    ttpmov, tipoarq: Integer; Valor: double): boolean;
  var
    i: Integer;
    natureza: string;
    // anomes:string;
  begin
    result := true;
    if (Valor = 0) then
      exit;

    natureza := '';
    natureza := ttipo;
    if natureza = '' then
      natureza := 'A' // apoio
    else if ttipo = 'M' then
      natureza := 'I'
    else if natureza = 'R' then
    begin
      natureza := 'C';
    end;

    with oTable do
    begin
      Filter := '(SETOR = ' + QuotedStr(tsetor) + ') AND ' + '(HISTORICO = ' +
        QuotedStr(thistorico) + ') AND (NATUREZA = ' + QuotedStr(natureza) + ')'
        + ' AND (TPMOV = ' + inttostr(ttpmov) + ')' + ' AND (ORIGEM = ' +
        inttostr(tipoarq) + ')';

      Filtered := true;
      if REcordCount > 0 then
      begin
        Edit;
        FieldbyName('VALOR').asFloat := FieldbyName('VALOR').asFloat + Valor;

        FieldbyName('VALOR' + tanomes).asFloat := FieldbyName('VALOR' + tanomes)
          .asFloat + Valor;
        post;
      end
      else
      begin
        Append;
        FieldbyName('SETOR').asString := tsetor;
        FieldbyName('HISTORICO').asString := thistorico;
        FieldbyName('CENTRO').asString := tcentro;
        FieldbyName('NATUREZA').asString := natureza;
        FieldbyName('TPMOV').asInteger := ttpmov;
        FieldbyName('ORIGEM').asInteger := tipoarq;

        FieldbyName('VALOR').asFloat := Valor;

        FieldbyName('VALOR' + tanomes).asFloat := Valor;

        post;
      end;
      Filtered := false;
    end;

  end;

  function PesqeGrave_receitas(oTable: TAdoDataSet;
    tsetor, tcentro, tnum, tcodser: string; ttipomov, tipoarq, Ent_Sai: Integer;
    Valor, tquant: double; tproduto: string; totarea: double): boolean;
  var
    tconta: string;
    natureza: string;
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
      FieldbyName('NATUREZA').asString := natureza;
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
      Filter := '(SETOR = ''' + tsetor + ''') AND ' + '(CENTRO = ''' + tcentro +
        ''') AND ' + '(PROD = ''' + tproduto + ''') ';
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
  oQuery, oQueryFerias: TAdoDataSet;
  QrAreas: TAdoDataSet;
  tset, tgleba, tprod: string;
  totprod, totparceria, totarea: double;
  str: string;
  tsetor, tproduto, tsetor_outro: string;
  data1passado, data2passado: TDateTime;
begin

  result := true;

  Categoria := DevolveQuery('SELECT * FROM CATEGORIA', dmAdoFinan.PATH_TRABALHO,
    '', Categoria);

  oQuery := TAdoDataSet.Create(self);

  // with oQuery do
  // begin
 str := 'SELECT CLTFOLHA.setor,  modelo.tipo, cltcad.categoria, ' +
    'cltfolha.num_mod,cltfolha.Codser,' + 'CLTFOLHA.TRAB ,cltcad.GLECAD,' +
    'SUBS(DTOS(cltfolha.data),1,6)  as anomes,' +
    ' SUM(salario +gratif+ vlr_hxa+vlr_hxn+vlr_hxs+ educ+terc+fgts+' +
  // Multa_FGts
    ' ferias+decimo+fgts_dec+fgts_fe+EDUC_fe+EDUC_DEC) aS Custo,SUM(Hefetiva) as Hefetiva'
    + ' FROM NOVACLTFOLHA as CLTFOLHA, cltcad,modelo ' +
    ' WHERE  (CLTFOLHA.trab = cltcad.codcad) AND (modelo.num = cltfolha.num_mod) and  '
    + ' ( CLTFOLHA.DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy', Data2Fin) +
    ''')) ' + ' and ( CLTFOLHA.DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy',
    Data1Fin) + ''') ) and ' + ' (modelo.DESCRI <> '''') ' +
    ' GROUP BY CLTFOLHA.setor,modelo.tipo, cltcad.categoria,' +
    'cltfolha.trab,cltcad.GLECAD,num_mod,codser,anomes ' +
    ' ORDER BY CLTFOLHA.setor, cltcad.categoria,modelo.tipo,cltcad.glecad';

  oQuery := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', oQuery);

  while not oQuery.eof do
  begin

    // tsetor_outro := SetorAtual(oQuery.FieldbyName('CENTRO').asString);
    // if (tsetor_outro = '') then
    tsetor_outro := oQuery.FieldbyName('SETOR').asString;

    PesqeGrave_ORC(TableProv, oQuery.FieldbyName('SETOR').asString,
      tsetor_outro, oQuery.FieldbyName('ANOMES').asString,
      oQuery.FieldbyName('TIPO').asString, oQuery.FieldbyName('CATEGORIA')
      .asString, '', // centro
      oQuery.FieldbyName('TRAB').asString, oQuery.FieldbyName('GLECAD')
      .asString, oQuery.FieldbyName('NUM_MOD').asString,
      oQuery.FieldbyName('CODSER').asString, 1, 4, 2,
      oQuery.FieldbyName('CUSTO').asFloat,
      oQuery.FieldbyName('HEFETIVA').asFloat);

    oQuery.next;
  end;
  // end;
  // end;
  oQuery.Destroy;

  Classifique_Trabalhador_Glecad(TableProv);



  // Folha Trabalhadores (tipo = 1)


  // Insumos do Estoque (tipo = 2)

  oQuery := TAdoDataSet.Create(self);
  // with oQuery do
  // begin
  str := 'SELECT SETOR,movest.COD, ' + 'modelo.tipo as natureza,' +
    'SUBS(DTOS(movest.data),1,6)  as anomes,' +
    'SUM(VALOR) as tval, SUM(QUANT) as tquant ' + '  FROM MOVEST ,MODELO' +
    ' where ' + ' (modelo.num = MOVEST.num_mod) and  ' +

    ' ( MOVEST.DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy', Data2Fin) +
    ''') ) ' + ' and ( MOVEST.DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy',
    Data1Fin) + ''') )' + ' and ( MOVEST.TIPO = ''S'') ' +
    ' and ( MOVEST.TIPO2 = '''') ' + ' and (modelo.DESCRI <> '''') ' +
    ' group by Setor,natureza,movest.COD,anomes' +
    ' order by Setor,natureza,movest.COD,anomes';

  oQuery := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '', oQuery);

  while not oQuery.eof do
  begin
    // tsetor := SetorAtual(oQuery.FieldbyName('GLEBA').asString);
    // if (tsetor = '') then
    tsetor := oQuery.FieldbyName('SETOR').asString;
    PesqeGrave_Material_ORC(TableMaterial, tsetor, oQuery.FieldbyName('ANOMES')
      .asString, oQuery.FieldbyName('NATUREZA').asString,
      oQuery.FieldbyName('COD').asString, 2, oQuery.FieldbyName('tquant')
      .asFloat, oQuery.FieldbyName('tval').asFloat);
    oQuery.next;
  end;
  // end;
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

  Orc_CrieTabLancamentos;

  oQuery := TAdoDataSet.Create(self);

  str := 'SELECT SETOR,TIPOMOV.GRUPO, CTACENTR.GLEBA, SUM(VALOR) as tval, ' +
    'modelo.tipo as natureza, HISTORICO,tipomov.tpmov, ' +
    'SUBS(DTOS(CTACENTR.data),1,6)  as anomes' +
    '  FROM CTACENTR, TIPOMOV,MODELO ' +
    ' where ctacentr.icodser = tipomov.tpmov AND ' +
    ' (modelo.num = CTACENTR.num_mod) and  ' + ' ( DATA <= CTOD(''' +
    FormatDateTime('mm/dd/yyyy', Data2Fin) + ''') ) ' + ' and ( DATA >= CTOD('''
    + FormatDateTime('mm/dd/yyyy', Data1Fin) + ''') )' + ' and ( DBCR = ''D'') '
    + ' and (modelo.DESCRI <> '''') '
  // ' and (( GRUPO = 3) or (ICODSER = 0 ) ) ' + ' and (modelo.d<> '''') '
    + ' group by Setor,TIPOMOV.GRUPO,natureza,tpmov,CTACENTR.GLEBA,HISTORICO,anomes '
    + ' order by Setor,natureza,anomes';

  // copiar TIPOMOV para PATH_ESCRITOR
  oQuery := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '', oQuery);

  while not oQuery.eof do
  begin
    // tsetor := SetorAtual(oQuery.FieldbyName('GLEBA').asString);
    // if (tsetor = '') then
    tsetor := oQuery.FieldbyName('SETOR').asString;

    PesqeGrave_CompraDireta(TableCtaCentr, tsetor,
      // oQuery.FieldbyName('SETOR').asString,
      oQuery.FieldbyName('ANOMES').asString, oQuery.FieldbyName('NATUREZA')
      .asString, oQuery.FieldbyName('HISTORICO').asString,
      oQuery.FieldbyName('GLEBA').asString, oQuery.FieldbyName('TPMOV')
      .asInteger, oQuery.FieldbyName('GRUPO').asInteger,
      oQuery.FieldbyName('tval').asFloat);
    oQuery.next;
  end;

  // end;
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


      Add('BULK_KG', ftFloat, 0, false);
      Add('FINO', ftFloat, 0, false);
      Add('DALTON', ftFloat, 0, false);
      Add('PO', ftFloat, 0, false);




    end;
    try
      CreateDataSet;
    except
      ShowMessage('Erro ao Criar Tabela ' + Name);
      exit;
    end;
    // active := true;

  end;
  result := true;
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
            PrecoCacau[i] := (PrecoCacau[i] + FieldbyName('CACAU').asFloat);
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
    + '  FROM NOVACLTFOLHA as CLTFOLHA' + ' where ' + ' DATA BETWEEN CTOD(''' +
    FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[0]).dataini) +
    ''') and ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
    TMeses(MesesAno.Objects[(MesesAno.Count - 1)]).datafim) + ''') ' +
    ' group by Setor,Centro,Quadra,Num_mod,CodSer,AnoMes' +
    ' order by Setor,Centro,Quadra,Num_mod,Codser';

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
          oQuery.FieldbyName('tgratif').asFloat + oQuery.FieldbyName('tHXA')
          .asFloat + oQuery.FieldbyName('tHXN').asFloat +
          oQuery.FieldbyName('tHXS').asFloat + oQuery.FieldbyName('tfgts')
          .asFloat + oQuery.FieldbyName('tferias').asFloat +
          oQuery.FieldbyName('tfgts_fe').asFloat + oQuery.FieldbyName('tdecimo')
          .asFloat + oQuery.FieldbyName('tfgts_dec').asFloat +
          oQuery.FieldbyName('teduc').asFloat + oQuery.FieldbyName
          ('tterc').asFloat;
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
  str := 'SELECT SETOR,GLEBA,QUADRA,NUM_MOD,CODSER,SUBSTR(DTOS(DATA),1,6) as AnoMes, SUM(VALOR) as tval, SUM(QUANT) as tquant '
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

  str := 'SELECT SETOR,GLEBA,QUADRA,NUM_MOD,CODSER,GRUPO,ICODSER,SUBSTR(DTOS(DATA),1,6) as AnoMes, SUM(VALOR) as tval '
    + '  FROM CTACENTR,TIPOMOV ' + ' WHERE (ctacentr.icodser = tipomov.tpmov) '
    + ' AND ' + ' DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
    TMeses(MesesAno.Objects[0]).dataini) + ''') and ' + ' CTOD(''' +
    FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[MesesAno.Count - 1])
    .datafim) + ''') ' + ' and ( DBCR = ''D'') ' +
  // ' and (( GRUPO = 3) or (ICODSER = 0 ) ) ' +

    ' group by Setor,Gleba,QUADRA,Num_mod,CodSer,GRUPO,ICODSER,ANoMes ' +
    ' order by Setor,Gleba,QUADRA,Num_mod,Codser ';

  oQuery := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '', oQuery);

  for i := 0 to MesesAno.Count - 1 do
  begin
    oQuery.Filter := '( anomes = ''' + FormatDateTime('yyyymm',
      TMeses(MesesAno.Objects[i]).dataini) + ''' AND ( GRUPO = 3)) ' +
      'OR ( anomes = ''' + FormatDateTime('yyyymm', TMeses(MesesAno.Objects[i])
      .dataini) + ''' AND (ICODSER = 0 )) ';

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

  for i := 0 to MesesAno.Count - 1 do
  begin
    oQuery.Filter := 'anomes = ''' + FormatDateTime('yyyymm',
      TMeses(MesesAno.Objects[i]).dataini) + ''' ' + ' and ( GRUPO = 4) ';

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

  for i := 0 to MesesAno.Count - 1 do
  begin
    oQuery.Filter := 'anomes = ''' + FormatDateTime('yyyymm',
      TMeses(MesesAno.Objects[i]).dataini) + ''' ' + ' and ( GRUPO = 5) ';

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
  str := 'SELECT SETOR,GLEBA,QUADRA,NUM_MOD,CODSER,SUBSTR(DTOS(DATA),1,6) as AnoMes, SUM(VALOR) as tval '
    + '  FROM CTACENTR ' + ' WHERE  ' + ' DATA BETWEEN CTOD(''' +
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

  if (dmAdoFinan.TabelasDBF.IndexOf('RATEIODB') <> -1) then
  begin

    oQuery := TAdoDataSet.Create(self);
    ograve.Quadra := '';
    ograve.totarea := 0;
    ograve.tproduto := '';
    str := 'SELECT SETOR,CENTRO,NUM_MOD,CODSER,SETOR_CRE,CENTRO_CRE,NUM_MOD_CR,CODSER_CRE,'
      + 'SUBSTR(DTOS(DATA),1,6) as AnoMes,SUM(VLR_FR) as tval_Fr ,SUM(VLR_PA) as tval_Pa'
      + '  FROM RATEIODB' + ' where ' + ' DATA BETWEEN CTOD(''' +
      FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[0]).dataini) +
      ''') and ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
      TMeses(MesesAno.Objects[MesesAno.Count - 1]).datafim) + ''') ' +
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
                ograve.VLR_CAC := ptround(ograve.Valor / PrecoCacau[i], 5);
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
                ograve.VLR_CAC := ptround(ograve.Valor / PrecoCacau[i], 5);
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
                ograve.VLR_CAC := ptround(ograve.Valor / PrecoCacau[i], 5);
            end;

            PesqeGrave(TableProv, ograve);
          end;
          oQuery.next;
        end;
      end;

    end;
    oQuery.Destroy;
  end;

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
  str := 'Select Glebas.Setor as Setor,Quadras.Gleba as Gleba,PRODUTO.Qua,PROD ,'
    + 'SUBSTR(DTOS(DATAP),1,6) as AnoMes, SUM(QUANT_FR) as tprod, SUM(QUANT_PA) as tparceria, SUM(QUANT_RI) as tRemun  FROM Produto,'
    + 'QUADRAS,GLEBAS   WHERE (PRODUTO.QUA = Quadras.QUA) ' +
    ' and (Quadras.Gleba = Glebas.Cod) ' + ' and ' + ' DATAP BETWEEN CTOD(''' +
    FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[0]).dataini) +
    ''') and ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
    TMeses(MesesAno.Objects[MesesAno.Count - 1]).datafim) + ''') ' +
    ' and (ALLTRIM(DTOS(Quadras.FIM)) = '''')' +
    ' and (ALLTRIM(DTOS(Glebas.FIM)) = '''' )' +
    ' group by PROD,glebas.setor,Quadras.Gleba,PRODUTO.Qua,ANOMES ' +
    ' order by PROD,glebas.setor,Quadras.Gleba,PRODUTO.Qua,ANOMES ';
  oQuery := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', oQuery);

  for i := 0 to (MesesAno.Count - 1) do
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
        ograve.tproduto := FieldbyName('PROD').asString;
        oAreaPlantio.Produto := FieldbyName('PROD').asString;
        // totprod := 0;
        // totparceria := 0;
        // totarea := 0;
        while (not eof) and (ograve.SETOR = FieldbyName('SETOR').asString) and
          (ograve.Centro = FieldbyName('GLEBA').asString) and
          (ograve.tproduto = FieldbyName('PROD').asString) do
        begin
          // totprod := totprod + (FieldbyName('tprod').asFloat + FieldbyName('tremun').asFloat);
          // totparceria := totparceria + oQuery.FieldbyName('tparceria').asFloat;
          ograve.Quadra := FieldbyName('QUA').asString;
          if AreasBloco.IndexOf(oQuery.FieldbyName('Qua').asString) = -1 then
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
            (FieldbyName('tprod').asFloat + FieldbyName('tremun').asFloat);
          // totprod;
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
  str := 'SELECT SETOR,GLEBA,QUADRA,NUM_MOD,CODSER,VENDAS.PROD as PROD,SUBSTR(DTOS(VENDAS.DATA),1,6) as AnoMes,'
    + ' SUM(VENDAS.QUANT) as tquant, SUM((VENDAS.VALOR + ISNULL(compl.VALOR_COMPLEM,0))) as tval ' +
    '  FROM CTACENTR, vendas '+
    'LEFT JOIN  VENDAS_COMPLEM compl ON '
	  +' compl.SAFRA = vendas.safra and '
		+' compl.PROD = vendas.PROD and '
	 +'	compl.CONT = vendas.CONT '
       + '  where (CTACENTR.MOV_ID = VENDAS.MOV_ID) ' +
    ' and ' + ' VENDAS.DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
    TMeses(MesesAno.Objects[0]).dataini) + ''') and ' + ' CTOD(''' +
    FormatDateTime('mm/dd/yyyy', TMeses(MesesAno.Objects[MesesAno.Count - 1])
    .datafim) + ''') ' +

    ' and ( DBCR = ''C'') ' +
    ' group by Setor,Gleba,QUADRA,Num_mod,CodSer,PROD,anomes ' +
    ' order by Setor,Gleba,QUADRA,Num_mod,Codser,PROD,anomes ';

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
