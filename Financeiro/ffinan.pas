unit ffinan;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  uFormPad, ComCtrls, ToolWin, Menus, ImgList, DBActns, ActnList, Db,
  ExtCtrls, StdCtrls, DBCtrls, Grids, DBGrids,
  Funcoes_Edite, funcoes_conversao, funcoes_server,
  dbedit1, funcoes_hist, funcoesfiltro,funcoes_aprop, // funcoespesq

  Mask, NumEdit, funcoes_obj, funcoes_prev, funcoes_check, ufuncoes, fPadraoOk,
  funcoes_aprop_extendida, nTableAdo, funcoes_imprime, U_dmAdoFinan, ADODB, Vcl.Buttons,
  System.Actions,eventos_finan, System.ImageList;

  type
  TFrmFinan = class(TFrmPadrao1)
    ToolBar1: TToolBar;
    tbIncluir: TToolButton;
    ToolButton2: TToolButton;
    tbAltera: TToolButton;
    ToolButton4: TToolButton;
    tbDeleta: TToolButton;
    ToolButton6: TToolButton;
    tbConfirma: TToolButton;
    ToolButton8: TToolButton;
    tbCancela: TToolButton;
    tbConsulta: TToolButton;
    ToolButton12: TToolButton;
    tbSair: TToolButton;
    GbReceber: TGroupBox;
    DBGReceber: TDBGrid;
    sbReceber: TStatusBar;
    dbcbctaReceber: TDBComboBox;
    DBCBCtaPagar: TDBComboBox;
    PnEditar: TPanel;
    GBPagar: TGroupBox;
    DBGPagar: TDBGrid;
    SbPagar: TStatusBar;
    DBCBBcoPagar: TDBComboBox;
    DBCBBcoReceber: TDBComboBox;
    Consulta: TDataSetInsert;
    Sair: TDataSetInsert;
    ImpCheques: TDataSetInsert;
    ToolButton14: TToolButton;
    ToolButton15: TToolButton;
    impcheq: TToolButton;
    ToolButton10: TToolButton;
    tbExtrato: TToolButton;
    Extratos: TDataSetInsert;
    Cheques1: TMenuItem;
    Extratos1: TMenuItem;
    sbSaldo: TStatusBar;
    ApropriaReg: TDataSetInsert;
    PopupMenu1: TPopupMenu;
    VerApropriaes1: TMenuItem;
    GeralApropriaes1: TMenuItem;
    ApropriaGeral: TDataSetInsert;
    ToolButton1: TToolButton;
    tbAprop: TToolButton;
    MaskEdit1: TMaskEdit;
    MaskEdit2: TMaskEdit;
    MaskEdit3: TMaskEdit;
    MaskEdit4: TMaskEdit;
    MaskEdit5: TMaskEdit;
    MaskEdit6: TMaskEdit;
    GeralAprop1: TMenuItem;
    ToolButton3: TToolButton;
    TRansfFin: TDataSetInsert;
    Transf: TMenuItem;
    Imprime: TDataSetInsert;
    PagarReceber1: TMenuItem;
    geral1: TMenuItem;
    qrMovFin: TADODataSet;
    BuscaAltera: TAction;
    Localiza: TMenuItem;
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure DBGReceberEnter(Sender: TObject);
    procedure DBGPagarEnter(Sender: TObject);
    procedure ConsultaExecute(Sender: TObject);
    procedure ConsultaUpdate(Sender: TObject);
    procedure SairExecute(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
    procedure ImpChequesUpdate(Sender: TObject);
    procedure ImpChequesExecute(Sender: TObject);
    procedure DBGReceberKeyPress(Sender: TObject; var Key: Char);
    procedure ExtratosExecute(Sender: TObject);
    procedure ExtratosUpdate(Sender: TObject);
    procedure DataSetDelete1Execute(Sender: TObject);
    procedure DataSetPost1Execute(Sender: TObject);
    procedure ApropriaRegUpdate(Sender: TObject);
    procedure ApropriaRegExecute(Sender: TObject);
    procedure ApropriaGeralExecute(Sender: TObject);
    procedure TRansfFinExecute(Sender: TObject);
    procedure TRansfFinUpdate(Sender: TObject);
    procedure ImprimeExecute(Sender: TObject);
    procedure ImprimeUpdate(Sender: TObject);
    procedure geral1Click(Sender: TObject);
    procedure BuscaAlteraUpdate(Sender: TObject);
    procedure BuscaAlteraExecute(Sender: TObject);

    // procedure EdSaldoChange(Sender: TObject);

    private
      // procedure AtualizeTotal; // atualiza saldo entre receber e pagar (financ)
      procedure MonteEdits;
      procedure Mst_DataExit(Sender: TObject);
      procedure ComboBoxValideConta(Sender: TField);
      procedure ComboBoxValideBco(Sender: TField);
      procedure SetEdit_AtualTotal(Sender: TField; const Text: String);
      procedure Change_AtualTotal(Sender: TField);
      // procedure Valide_RangeDetalhe(Sender: TField);
      procedure tblBancosSetText(Sender: TField; const Text: String);
      procedure COlocaSaldo;
      procedure Mst_ValorEnter(Sender: TObject);
      function VerifiqueApropria: boolean;

      // procedure ColocaSaldo;
      { Private declarations }
    public
      EditePagar, EditeReceber: TArmeEdicao;
      oList: TCheckList_edite;
      saldoFinanceiro: double;
      ContaFinanceira: string;
      Data1Fin, Data2Fin: TDateTime;
      Recomece: boolean;
      ListAprop: TStrings;
      ObjFinAprop: TOBJFIN_APROP;
      TipoRelatorio: Integer;
      oRelGerencial: TGerencialRelat;
      { Public declarations }
  end;

  // procedure MonteEspecialQuery( var QRPesq:TQuery; tdado,tcampo1,tcampo2:string);
function MonteEspecialQuery(str: string;
  tdado, tcampo1, tcampo2: string): string;
function MonteQuery(str: string; tdado, tnomecampo: string): string;

const

  DATA_ger = 0;
  VALOR_ger = 1;
  CONTA_ger = 2;
  CONTAFIN_ger = 3;
  TITULAR_ger = 4;
  HIST_ger = 5;
  DOC_ger = 6;
  VENC_ger = 8;
  DOC_FISC_ger = 7;
  OBS_ger = 9;

  TAM_BANCOS = 2;

var
  FrmFinan: TFrmFinan;

implementation

uses ffiltrofinan, fImpCheque, fSelData, fextrato, fFinAprop, fFiltroPgrc,freplacecampos;

{$R *.DFM}

procedure TFrmFinan.FormCreate(Sender: TObject);
var
  OBJguarde: TObjDoc;
begin

  oRelGerencial := TGerencialRelat.Create(self);

  ListAprop := TStringList.Create;
  Recomece := true;
  Menu := MeuMenu;
  EditePagar := TArmeEdicao.Create(self, DBGPagar);
  EditeReceber := TArmeEdicao.Create(self, DBGReceber);

  Menu := MeuMenu;

  with dmAdoFinan.oPagar do
    begin
      DBGrid := DBGPagar;
      sbTotal := SbPagar;
      // sbTotalGeral := sbSaldo;
    end;

  with dmAdoFinan.oReceber do
    begin
      DBGrid := DBGReceber;
      sbTotal := sbReceber;
      // sbTotalGeral := sbSaldo;
    end;


  // auxiliares das contas desc2

  with dbcbctaReceber do
    begin
      Items.clear;
      Sorted := true;
      DataSource := dmAdoFinan.dsFinRC;
      CharCase := ecuppercase;
      DataField := 'CREDITO';
      Field.onValidate := ComboBoxValideConta;
    end;

  With DBCBCtaPagar do
    begin
      Items.clear;
      Sorted := true;
      DataSource := dmAdoFinan.dsFinPg;
      CharCase := ecuppercase;
      DataField := 'DEBITO';
      Field.onValidate := ComboBoxValideConta;
    end;
  dmadofinan.AtualQuery('PLACON');
  with dmAdoFinan.QrPesqDesc2 do
    begin
      filtered := false;
      First;
      DBCBCtaPagar.Items.clear;
      dbcbctaReceber.Items.clear;

      while not eof do
        begin
          DBCBCtaPagar.Items.Add(fieldbyName('Desc2').asString);
          dbcbctaReceber.Items.Add(fieldbyName('Desc2').asString);
          next;
        end;
    end;

  With DBCBBcoPagar do
    begin
      Items.clear;
      Sorted := true;
      DataSource := dmAdoFinan.dsFinPg;
      CharCase := ecuppercase;
      DataField := 'CREDITO';
      Field.onSetText := tblBancosSetText;

    end;

  With DBCBBcoReceber do
    begin
      Items.clear;
      Sorted := true;
      DataSource := dmAdoFinan.dsFinRC;
      CharCase := ecuppercase;
      DataField := 'DEBITO';
      Field.onSetText := tblBancosSetText;
    end;

  dmadofinan.AtualQuery('BANCOS');
  with dmAdoFinan.QrBancos do
    begin
      // active := true;
      First;
      DBCBBcoReceber.Items.clear;
      DBCBBcoPagar.Items.clear;
      while not eof do
        begin
          DBCBBcoPagar.Items.Add(ConvertaStrZero(fieldbyName('NBANCO').asString,
            2) + ' ' + fieldbyName('NOME_BANCO').asString);
          DBCBBcoReceber.Items.Add
            (ConvertaStrZero(fieldbyName('NBANCO').asString, 2) + ' ' +
            fieldbyName('NOME_BANCO').asString);
          next;
        end;
        First;
      // Active := false;
    end;

  inherited;
end;

procedure TFrmFinan.FormDestroy(Sender: TObject);
begin
  ListAprop.Destroy;
  EditePagar.Destroy;
  EditeReceber.Destroy;
  oRelGerencial.Destroy;
  inherited;

end;

procedure TFrmFinan.FormActivate(Sender: TObject);
var
  i, ind: Integer;

begin

  if Recomece = true then
    begin
      with dmAdoFinan do
        begin

        //  oReceber.DBGrid.DataSource := dsFinRC;
         // oPagar.DBGrid.DataSource := dsFinPg;

          DBGReceber.DataSource := dsFinRC;
          DBGPagar.DataSource := dsFinPg;

          dsDados := dmAdoFinan.dsFinRC;

          oReceber.ConfigureDBGrid;
          oPagar.ConfigureDBGrid;
          // configuração do sbSaldo (modelo em configuredbgrid (ntale1))
          sbSaldo.Panels.clear;
          sbSaldo.Width := 14;
          for i := 0 to DBGPagar.Columns.Count - 1 do
            begin
              if DBGPagar.Columns[i].Visible then
                begin
                  sbSaldo.Panels.Add;
                  sbSaldo.Panels.Items[sbSaldo.Panels.Count - 1].Width :=
                    DBGPagar.Columns[i].Width;
                  sbSaldo.Width := sbSaldo.Width + DBGPagar.Columns[i].Width;
                  ind := dmAdoFinan.oPagar.Campos.IndexOf
                    (DBGPagar.Columns[i].FieldName);
                  if ind <> -1 then
                    if dmAdoFinan.oPagar.Campos.Soma[ind] then
                      begin
                        sbSaldo.Panels.Items[sbSaldo.Panels.Count - 1].Bevel :=
                          pbLowered;
                        sbSaldo.Panels.Items[sbSaldo.Panels.Count - 1].Alignment
                          := taRightJustify;
                      end
                    else
                      sbSaldo.Panels.Items[sbSaldo.Panels.Count - 1].Bevel
                        := pbNone;
                end;
            end;

          with DBGReceber do
            begin
              if DBGReceber.parent.Width < Width then
                begin
                  Width := DBGReceber.parent.Width;
                  left := 0;
                end
              else
                left := ((DBGReceber.parent.Width - Width) div 2) - 1;
            end;
          with DBGPagar do
            begin
              if DBGPagar.parent.Width < Width then
                begin
                  Width := DBGPagar.parent.Width;
                  left := 0;
                end
              else
                left := ((DBGPagar.parent.Width - DBGPagar.Width) div 2) - 1;

            end;

          sbSaldo.parent := self;
          sbSaldo.Top := GBPagar.Top + GBPagar.Height + 2;
          sbSaldo.left := DBGPagar.left + 14;

          oReceber.Otable.First;
          oReceber.DBGrid.Refresh;
          oPagar.Otable.First;
          oPagar.DBGrid.Refresh;

          oReceber.ColocaTotal;
          oPagar.ColocaTotal;
          COlocaSaldo;
        end;
      MonteEdits;

      with EditeReceber do
        begin
          EPanel.parent := PnEditar.parent;
          Top := PnEditar.Top + 5;
          left := PnEditar.left + ((PnEditar.Width - EPanel.Width) div 2) - 1;
        end;
      with EditePagar do
        begin
          EPanel.parent := PnEditar.parent;
          Top := PnEditar.Top + 5;
          left := PnEditar.left + ((PnEditar.Width - EPanel.Width) div 2) - 1;
        end;
      Recomece := false;

      dmAdoFinan.oReceber.DBGrid.SetFocus;
      { tsEstoque.TabVisible := false;
        tsCentros.TabVisible := false; }
      // AtualizeTotal;

    end
  else
    begin
      dmAdoFinan.oReceber.DBGrid.Refresh;
      dmAdoFinan.oPagar.DBGrid.Refresh;
    end;
  inherited;
  // incorpora a habilitação das teclas

end;

procedure TFrmFinan.MonteEdits;
begin

  DBCBCtaPagar.Field.onValidate := ComboBoxValideConta;
  dbcbctaReceber.Field.onValidate := ComboBoxValideConta;

  DBCBBcoPagar.Field.onValidate := ComboBoxValideBco;
  DBCBBcoReceber.Field.onValidate := ComboBoxValideBco;

  DBCBBcoReceber.Field.onSetText := tblBancosSetText;
  DBCBBcoPagar.Field.onSetText := tblBancosSetText;

  with EditePagar do
    begin
      clear;
      Add('');
      Cabecalho[Count - 1, 0] := DBGPagar.Columns[DATA_ger].Title.caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGPagar.Columns[DATA_ger]);
      with OEdite[Count - 1, 0] as TDBEdit do
        onExit := Mst_DataExit;

      Cabecalho[Count - 1, 1] := DBGPagar.Columns[VALOR_ger].Title.caption;
      OEdite[Count - 1, 1] := CrieDBEDit(DBGPagar.Columns[VALOR_ger]);
      (OEdite[Count - 1, 1] as TDBEdit).onEnter := Mst_ValorEnter;
      (OEdite[Count - 1, 1] as TDBEdit).Field.onSetText := SetEdit_AtualTotal;
      (OEdite[Count - 1, 1] as TDBEdit).Field.onChange := Change_AtualTotal;;

      Add('');
      Cabecalho[Count - 1, 0] := DBGPagar.Columns[CONTA_ger].Title.caption;
      OEdite[Count - 1, 0] := DBCBCtaPagar;

      Cabecalho[Count - 1, 1] := DBGPagar.Columns[CONTAFIN_ger].Title.caption;
      OEdite[Count - 1, 1] := DBCBBcoPagar;

      Add('');
      Cabecalho[Count - 1, 0] := DBGPagar.Columns[TITULAR_ger].Title.caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGPagar.Columns[TITULAR_ger]);

      Add('');
      Cabecalho[Count - 1, 0] := DBGPagar.Columns[HIST_ger].Title.caption;
      OEdite[Count - 1, 0] := TDBEDitCheckList.Create(self);
      with OEdite[Count - 1, 0] as TDBEDitCheckList do
        begin
          Visible := false;
          parent := self;
          DataSource := DBGPagar.Columns[HIST_ger].Grid.DataSource;
          DataField := DBGPagar.Columns[HIST_ger].Field.FieldName;
          Width := DBGPagar.Columns[HIST_ger].Width;
          if Field.DataType = ftstring then
            CharCase := ecuppercase;
          CrieCheckList;
        end;

      Add('');
      Cabecalho[Count - 1, 0] := DBGPagar.Columns[DOC_ger].Title.caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGPagar.Columns[DOC_ger]);

      // Cabecalho[Count-1,1] := DBGPagar.Columns[VENC_ger].Title.caption;
      // OEdite[Count-1,1]    := CrieDBEDit(DBGPagar.Columns[VENC_ger]);

      Cabecalho[Count - 1, 1] := DBGPagar.Columns[DOC_FISC_ger].Title.caption;
      OEdite[Count - 1, 1] := CrieDBEDit(DBGPagar.Columns[DOC_FISC_ger]);

      Add('');
      Cabecalho[Count - 1, 0] := DBGPagar.Columns[OBS_ger].Title.caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGPagar.Columns[OBS_ger]);

    end;

  with EditeReceber do
    begin
      clear;
      Add('');
      Cabecalho[Count - 1, 0] := DBGReceber.Columns[DATA_ger].Title.caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGReceber.Columns[DATA_ger]);
      with OEdite[Count - 1, 0] as TDBEdit do
        onExit := Mst_DataExit;

      Cabecalho[Count - 1, 1] := DBGReceber.Columns[VALOR_ger].Title.caption;
      OEdite[Count - 1, 1] := CrieDBEDit(DBGReceber.Columns[VALOR_ger]);
      (OEdite[Count - 1, 1] as TDBEdit).onEnter := Mst_ValorEnter;
      (OEdite[Count - 1, 1] as TDBEdit).Field.onSetText := SetEdit_AtualTotal;
      (OEdite[Count - 1, 1] as TDBEdit).Field.onChange := Change_AtualTotal;

      Add('');
      Cabecalho[Count - 1, 0] := DBGReceber.Columns[CONTA_ger].Title.caption;
      OEdite[Count - 1, 0] := dbcbctaReceber;

      Cabecalho[Count - 1, 1] := DBGReceber.Columns[CONTAFIN_ger].Title.caption;
      OEdite[Count - 1, 1] := DBCBBcoReceber;

      Add('');
      Cabecalho[Count - 1, 0] := DBGReceber.Columns[TITULAR_ger].Title.caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGReceber.Columns[TITULAR_ger]);

      Add('');
      Cabecalho[Count - 1, 0] := DBGReceber.Columns[HIST_ger].Title.caption;
      OEdite[Count - 1, 0] := TDBEDitCheckList.Create(self);
      with OEdite[Count - 1, 0] as TDBEDitCheckList do
        begin
          Visible := false;
          parent := self;
          DataSource := DBGReceber.Columns[HIST_ger].Grid.DataSource;
          DataField := DBGReceber.Columns[HIST_ger].Field.FieldName;
          Width := DBGReceber.Columns[HIST_ger].Width;
          if Field.DataType = ftstring then
            CharCase := ecuppercase;
          CrieCheckList;
        end;

      Add('');
      Cabecalho[Count - 1, 0] := DBGReceber.Columns[DOC_ger].Title.caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGReceber.Columns[DOC_ger]);

      // Cabecalho[Count-1,1] := DBGReceber.Columns[VENC_ger].Title.caption;
      // OEdite[Count-1,1]    := CrieDBEDit(DBGReceber.Columns[VENC_ger]);

      Cabecalho[Count - 1, 1] := DBGReceber.Columns[DOC_FISC_ger].Title.caption;
      OEdite[Count - 1, 1] := CrieDBEDit(DBGReceber.Columns[DOC_FISC_ger]);
      Add('');
      Cabecalho[Count - 1, 0] := DBGPagar.Columns[OBS_ger].Title.caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGPagar.Columns[OBS_ger]);

    end;

  EditeReceber.ArmeEdicao;

  EditePagar.ArmeEdicao;

end;

procedure TFrmFinan.Mst_DataExit(Sender: TObject);
begin
  if (dmAdoFinan.oMestre.Otable.state in [dsInsert]) and
    (dmAdoFinan.oMestre.Otable.fieldbyName('DATA_EMI').asDateTime = 0) and
    (dmAdoFinan.oMestre.Otable.fieldbyName('DATA').asDateTime <> 0) then
    dmAdoFinan.oMestre.Otable.fieldbyName('VENC').asDateTime :=
      dmAdoFinan.oMestre.Otable.fieldbyName('DATA').asDateTime;
end;

procedure TFrmFinan.ComboBoxValideConta(Sender: TField);
begin
  with Sender as TStringField do
    begin
      if (copy(Text, 1, 1) = '*') then
        exit;
      if ((DataSet as TCustomADODataSet).name = 'PMOV_FIN') then
        begin
          if (DBCBCtaPagar.Items.IndexOf(Text) = -1) then
            raise EInvalidOp.CreateFmt('campo Invalido', []);
        end
      else if ((DataSet as TCustomADODataSet).name = 'RMOV_FIN') then
        begin
          if (dbcbctaReceber.Items.IndexOf(Text) = -1) then
            raise EInvalidOp.CreateFmt('campo Invalido', []);
        end;

    end;

end;

procedure TFrmFinan.ComboBoxValideBco(Sender: TField);
var
  i: Integer;
  ok: boolean;
begin
  with Sender as TStringField do
    begin
      if copy(Text, 1, 1) = '*' then
        exit;
      if Text = '00' then
        exit;
      ok := false;
      if ((DataSet as TCustomADODataSet).name = 'PMOV_FIN') then
        begin
          if (DBCBBcoPagar.Items.IndexOf(Text) <> -1) then
            exit;
          for i := 0 to DBCBBcoPagar.Items.Count - 1 do
            if ((length(Text) = 2) and (copy(DBCBBcoPagar.Items[i], 1,
              2) = Text)) then
              begin
                ok := true;
                break;
              end;
        end
      else if ((DataSet as TCustomADODataSet).name = 'RMOV_FIN') then
        begin
          if (DBCBBcoReceber.Items.IndexOf(Text) <> -1) then
            exit;
          for i := 0 to DBCBBcoReceber.Items.Count - 1 do
            if ((copy(DBCBBcoReceber.Items[i], 1, 2) = Text) and
              (length(Text) = 2)) then
              begin
                ok := true;
                break;
              end;
        end;
      if ok = false then
        raise EInvalidOp.CreateFmt('campo Invalido', []);
    end;

end;

procedure TFrmFinan.SetEdit_AtualTotal(Sender: TField; const Text: String);
var
  tvalor: double;
begin
  try
    tvalor := checkstrtofloat(Text);
  except
    raise ERangeError.CreateFmt('Não é um número válido', []);
  end;
  with Sender as TBCDField do
    begin
      if (DataSet as TCustomADODataSet).name = 'RMOV_FIN' then
        IndFuncaoSoma(dmAdoFinan.oReceber.Campos, 'VALOR', value, false, false)
      else if (DataSet as TCustomADODataSet).name = 'PMOV_FIN' then
        IndFuncaoSoma(dmAdoFinan.oPagar.Campos, 'VALOR', value, false, true);

      if (DataSet as TCustomADODataSet).name = 'RMOV_FIN' then
        IndFuncaoSoma(dmAdoFinan.oReceber.Campos, 'VALOR', tvalor, true, false)
      else if (DataSet as TCustomADODataSet).name = 'PMOV_FIN' then
        IndFuncaoSoma(dmAdoFinan.oPagar.Campos, 'VALOR', tvalor, true, true);

      value := tvalor;

    end;

end;

procedure TFrmFinan.Change_AtualTotal(Sender: TField);
var
  tvalor: double;
begin

  with Sender as TBCDField do
    begin
      if (DataSet as TCustomADODataSet).name = 'RMOV_FIN' then
        begin
          with dmAdoFinan.oReceber do
            if (Campos.IndexOf(FieldName) <> -1) and
              Campos.Soma[Campos.IndexOf(FieldName)] then
              ColocaTotal;
        end
      else if (DataSet as TCustomADODataSet).name = 'PMOV_FIN' then
        begin
          with dmAdoFinan.oPagar do
            if (Campos.IndexOf(FieldName) <> -1) and
              Campos.Soma[Campos.IndexOf(FieldName)] then
              ColocaTotal;
        end;
      COlocaSaldo;
      // AtualizeTotal;
    end;
  inherited;

end;

procedure TFrmFinan.Mst_ValorEnter(Sender: TObject);
begin
  if (dsDados.DataSet.state in [dsInsert, dsEdit]) and (VerifiqueApropria = true)
  then
    SelectNext(Sender as TWinControl, true, true);
end;

function TFrmFinan.VerifiqueApropria: boolean;
var
  // ObjAprop : TObjFin_Aprop;
  objReg: TObjReg;

  ent_sai: Integer;
begin
  result := false;
  if dsDados.DataSet = nil then
    exit;
  if dsDados.DataSet.state in [dsInsert] then
    begin
      result := true;
    end;
  result := EstaVinculado(dsDados.DataSet);

end;

procedure TFrmFinan.tblBancosSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    begin
      TStringField(Sender).value := copy(Text, 1, TAM_BANCOS)
    end
  else
    TStringField(Sender).value := '';
end;

procedure TFrmFinan.FormClose(Sender: TObject; var Action: TCloseAction);
begin

  if not(dsDados.DataSet.state in [dsBrowse]) then
    abort;

  If ExisteForm(TFrmImpCheque, FrmImpCheque) then
    begin
      FrmImpCheque.show;
      abort;
    end
  else If ExisteForm(TFrmExtrato, FrmExtrato) then
    begin
      FrmExtrato.show;
      abort;
    end

  else If ExisteForm(TFrmFinAprop, FrmFinAprop) then
    begin
      FrmFinAprop.show;
      abort;
    end
  else
    Action := caFree;

  inherited;

end;

procedure TFrmFinan.DBGReceberEnter(Sender: TObject);
begin

  EditeDados := EditeReceber;
  dsDados := dmAdoFinan.dsFinRC;

  (Sender as TDBGrid).color := clwhite;
  // ColocaSaldo;
  dmAdoFinan.oReceber.ColocaTotal;
  COlocaSaldo;

  inherited;

end;

procedure TFrmFinan.DBGPagarEnter(Sender: TObject);
begin

  EditeDados := EditePagar;
  dsDados := dmAdoFinan.dsFinPg;

  (Sender as TDBGrid).color := clwhite;
  dmAdoFinan.oPagar.ColocaTotal;
  COlocaSaldo;
  inherited;

end;
{
  procedure TfrmPgrc.SairExecute(Sender: TObject);
  begin

  end;

  procedure TFrmpgrc.SairUpdate(Sender: TObject);
  begin


  end;




  procedure TFrmpgrc.ConsultarExecute(Sender: TObject);
  begin


  end;


  procedure TFrmpgrc.ConsultarUpdate(Sender: TObject);
  begin

  end;

}

procedure TFrmFinan.ConsultaExecute(Sender: TObject);
begin
  if not(dsDados.DataSet.state in [dsBrowse]) then
    begin

      exit;
    end;
  if (EditeDados <> nil) and EditeDados.Focused then
    EditeDados.Close;
  Close;
  frmfiltrofinan.show;

end;

procedure TFrmFinan.ConsultaUpdate(Sender: TObject);
begin

  if (EditeDados <> nil) and (EditeDados.Focused) then
    begin
      (Sender as TAction).enabled := false
    end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmFinan.SairExecute(Sender: TObject);
begin
  Close;
end;

procedure TFrmFinan.SairUpdate(Sender: TObject);
begin
  if dsDados.DataSet <> nil then
    begin
      if (dsDados.DataSet.state in dsEditModes) then
        (Sender as TAction).enabled := false
      else
        (Sender as TAction).enabled := true;
    end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmFinan.ImpChequesUpdate(Sender: TObject);
begin
  if dsDados.DataSet <> nil then
    begin
      if (dsDados.DataSet.state in dsEditModes) then
        (Sender as TAction).enabled := false
      else
        (Sender as TAction).enabled := true;
    end
  else if ((dsDados.DataSet as TCustomADODataSet).name = 'PMOV_FIN') and
    not(dsDados.DataSet.eof and dsDados.DataSet.bof) then
    (Sender as TAction).enabled := true;

end;

procedure TFrmFinan.ImpChequesExecute(Sender: TObject);
begin
  _OpenWindow(TFrmImpCheque, FrmImpCheque);
end;

procedure TFrmFinan.DBGReceberKeyPress(Sender: TObject; var Key: Char);
begin
  inherited;

  if (Key in [#32 .. #255]) then
    begin
      tbAltera.Click;
    end;

end;

// esta rotina veio do frmcheque em 12.11.2001
procedure TFrmFinan.ExtratosExecute(Sender: TObject);
var

  ind, i: Integer;

  Campos: TStrings;
  Data1, Data2: TDateTime;
  tfin, tcampo: string;
  vetSub: TStrings;
  resp, ano, mes, dia: word;
  velhoCursor: TCursor;
  ttabela: string;
  str: String;

begin

  Application.CreateForm(TFrmSelData, FrmSelData);

  Campos := TStringList.Create;
  Campos.clear;
  with dmAdoFinan do
    begin
      if oPesqFin.Pagina['Geral'] <> nil then
        with oPesqFin.Pagina['Geral'] do
          begin
            for i := 0 to NumLinhas - 1 do
              begin
                if checked[i] and (variavel[i, 0] <> '') then
                  Campos.Add(Campo[i] + '=' + variavel[i, 0]);
              end;
          end;
    end;

//{$IFDEF Versao2}
  ttabela := 'MOV_FIN';
//{$ELSE}
 // ttabela := 'MOVFIN';
//{$ENDIF}
  FrmSelData.CbBancos.Visible := true;
  FrmSelData.sbCalcule.Visible := true;
  tcampo := PegLista(Campos, 'CTAFIN');
  { if (tcampo = '') or (length(tcampo) < 2) or (length(tcampo) > 2) then
    begin
    tcampo := '';
    end
    else }
  FrmSelData.CbBancos.Text := tcampo;
  dmadofinan.AtualQuery('BANCOS');
  with dmAdoFinan.QrBancos do
    begin
      // active := true;
      First;
      FrmSelData.CbBancos.Items.clear;
      while not eof do
        begin
          FrmSelData.CbBancos.Items.Add
            (ConvertaStrZero(fieldbyName('NBANCO').asString, 2) + ' ' +
            fieldbyName('NOME_BANCO').asString);
          if (tcampo <> '') and (ConvertaStrZero(fieldbyName('NBANCO').asString,
            2) = ConvertaStrZero(tcampo, 2)) then
            FrmSelData.CbBancos.ItemIndex :=
              FrmSelData.CbBancos.Items.Count - 1;

          next;
        end;
      // Active := false;
    end;

  Decodedate(frmfiltrofinan.dtData1.Date, ano, mes, dia);

  FrmSelData.edvalor.Visible := true;

  FrmSelData.Datade.Date := frmfiltrofinan.dtData1.Date;
  FrmSelData.DataAte.Date := frmfiltrofinan.dtData2.Date;

  if FrmSelData.CbBancos.Text <> '' then
    FrmSelData.edvalor.Text :=
      floattostr(FrmSelData.SaldoAtual(EncodeDate(ano, 1, 1),
      (frmfiltrofinan.dtData1.Date - 1), tcampo));

  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  resp := FrmSelData.ShowModal;
  Refresh;

  FrmSelData.sbCalcule.Visible := false;
  FrmSelData.CbBancos.Visible := false;
  FrmSelData.edvalor.Visible := false;

  // frmSelData.edvalor.visible := false;

  if resp <> mrOk then
    begin
      Screen.Cursor := velhoCursor;
      FrmSelData.Destroy;
      exit;
    end;

  try
    if FrmSelData.edvalor.Text = '' then
      FrmSelData.edvalor.Text := '0';
    saldoFinanceiro := FrmSelData.edvalor.NumVal;
  except
    ShowMessage('Valor Saldo Invalido');
    Screen.Cursor := velhoCursor;
    FrmSelData.Destroy;
    exit;

  end;

  Data1Fin := FrmSelData.Datade.Date;
  Data2Fin := FrmSelData.DataAte.Date;

  FrmSelData.CbBancos.Visible := false;
  if Pos('/', FrmSelData.CbBancos.Text) = 0 then
    ContaFinanceira := copy(FrmSelData.CbBancos.Text, 1, 2)
  else
    ContaFinanceira := FrmSelData.CbBancos.Text;

  str := 'Select  *  FROM ' + ttabela +
    ' where ( TP_FIN =  1) AND DATA BETWEEN ' + ' CTOD(''' +
    Formatdatetime('mm/dd/yyyy', (Data1Fin)) + ''') AND ' + ' CTOD(''' +
    Formatdatetime('mm/dd/yyyy', Data2Fin) + ''')  ';
  // rotina para

  with qrMovFin do
    begin
      if ContaFinanceira <> '' then
        str := MonteEspecialQuery(str, ContaFinanceira, 'DEBITO', 'CREDITO');
      tcampo := PegLista(Campos, 'CRE');
      if tcampo <> '' then
        str := MonteQuery(str, tcampo, 'CREDITO');

      tcampo := PegLista(Campos, 'DEB');
      if tcampo <> '' then
        str := MonteQuery(str, tcampo, 'DEBITO');
      // credito
      tcampo := PegLista(Campos, 'CRE');
      if tcampo <> '' then
        str := MonteQuery(str, tcampo, 'CREDITO');

      tcampo := PegLista(Campos, 'CONTA');
      if tcampo <> '' then
        begin
          vetSub := PegSubCampos(tcampo);
          for ind := 0 to (vetSub.Count - 1) do
            begin
              if ind = 0 then
                str := str + 'and ( '
              else
                str := str + 'or ';
               str := str + ' and ( (''%' + vetSub.Strings[ind] +
                '%'' LIKE DEBITO ) or (''%' + vetSub.Strings[ind] + '%'' LIKE CREDITO ) ';

              if ind = (vetSub.Count - 1) then
                str := str + ')';
            end;
        end;
      tcampo := PegLista(Campos, 'HIST');
      if tcampo <> '' then
        str := MonteQuery(str, tcampo, 'HIST');

      tcampo := PegLista(Campos, 'TIT');
      if tcampo <> '' then
        str := MonteQuery(str, tcampo, 'FORN');

      str := str + ' Order by DATA,TIPO DESC, DOC ASC';
    end;
  qrMovFin := DevolveQuery(str, dmAdoFinan.PATH_ESCRITOR, '', qrMovFin);
  // Open;
  // First;

Screen.Cursor := velhoCursor;

if ExisteForm(TFrmExtrato, FrmExtrato) then
  begin
    FrmExtrato.Reconstrua1.Click;
    FrmExtrato.show;
  end
else
  _OpenWindow(TFrmExtrato, FrmExtrato);

qrMovFin.Close;

Screen.Cursor := velhoCursor;

FrmSelData.Destroy;
end;

procedure TFrmFinan.ExtratosUpdate(Sender: TObject);
begin
  if dsDados.DataSet <> nil then
    begin
      if (dsDados.DataSet.state in dsEditModes) then
        (Sender as TAction).enabled := false
      else
        (Sender as TAction).enabled := true;
    end
  else
    (Sender as TAction).enabled := false;
end;

procedure TFrmFinan.COlocaSaldo;
var
  i: Integer;
  tsdo: double;
begin
  tsdo := 0;
  with dmAdoFinan.oReceber do
    begin
      if (Campos.IndexOf('VALOR') <> -1) then
        tsdo := Campos.Total[Campos.IndexOf('VALOR')];
    end;
  with dmAdoFinan.oPagar do
    begin
      if (Campos.IndexOf('VALOR') <> -1) then
        tsdo := tsdo - Campos.Total[Campos.IndexOf('VALOR')];

      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          begin
            if (i < sbSaldo.Panels.Count) then
              begin
                sbSaldo.Panels[i].Text :=
                  trim(floattostrf(tsdo, ffnumber, 12, 2));
              end;
          end;
    end;
end;

procedure TFrmFinan.DataSetDelete1Execute(Sender: TObject);
begin
  inherited;
  COlocaSaldo;
end;

procedure TFrmFinan.DataSetPost1Execute(Sender: TObject);
begin
  inherited;
  COlocaSaldo;

end;

procedure TFrmFinan.ApropriaRegUpdate(Sender: TObject);
begin
  if dsDados.DataSet <> nil then
    begin
      if (dsDados.DataSet.state in dsEditModes) then
        (Sender as TAction).enabled := false
      else
        (Sender as TAction).enabled := true;
    end
  else
    (Sender as TAction).enabled := false;

end;

procedure TFrmFinan.BuscaAlteraExecute(Sender: TObject);
var
oDbgrid : TDBGrid;
oform : TForm;
begin
 if  (DBGPagar.Focused = true) or  (DBGReceber.Focused = true) then
 begin
     Application.CreateForm(TFrmReplaceCampos,FrmReplaceCampos);

     if  (DBGPagar.Focused = true) then
         FrmReplaceCampos.oDbGrid := DBGPagar
     else
         FrmReplaceCampos.oDbGrid := DBGReceber;
     FrmReplaceCampos.ShowModal;
  //   if  oDbgrid

 //end;
//
end;
end;

procedure TFrmFinan.BuscaAlteraUpdate(Sender: TObject);
begin

   if dsDados.DataSet <> nil then
    begin
      if (dsDados.DataSet.state in dsEditModes) then
        (Sender as TAction).enabled := false
      else
      begin
        if  (DBGPagar.Focused = true) or  (DBGReceber.Focused = true) then
            (Sender as TAction).enabled := true;
      end;
    end
  else
    (Sender as TAction).enabled := false;



end;

procedure TFrmFinan.ApropriaRegExecute(Sender: TObject);
var
  // ObjAprop : TObjFin_Aprop;
  objReg: TObjReg;
  tRecno: LongInt;
  ent_sai, i: Integer;
  aa, mm, dd: word;
begin
  Data1Fin := dsDados.DataSet.fieldbyName('DATA').asDateTime;
  Data2Fin := Data1Fin;

  ListAprop.clear;

  if (dsDados.DataSet as TCustomADODataSet).name = 'RMOV_FIN' then
    ent_sai := 1
  else
    ent_sai := 2;

  ObjFinAprop := Fin_Aprop(dsDados.DataSet,
    dsDados.DataSet.fieldbyName('OUTRO_ID').asInteger,
    dsDados.DataSet.fieldbyName('DATA').asDateTime, ent_sai,
    dsDados.DataSet.fieldbyName('VALOR').asFloat, nil);

  if ObjFinAprop <> nil then
    begin
      ListAprop.AddObject(Formatdatetime('aaaammdd',
        dsDados.DataSet.fieldbyName('DATA').asDateTime) + inttostr(ent_sai),
        ObjFinAprop);
      if ExisteForm(TFrmFinAprop, FrmFinAprop) then
        begin
          TFrmFinAprop(FrmFinAprop).TipoRelatorio := 0;
          TFrmFinAprop(FrmFinAprop).ListAprop := ListAprop;
          TFrmFinAprop(FrmFinAprop).Data1Fin := Data1Fin;
          TFrmFinAprop(FrmFinAprop).Data2Fin := Data2Fin;
          TFrmFinAprop(FrmFinAprop).Reconstrua1.Click;
          FrmFinAprop.show;
        end
      else
        begin
          _OpenWindow(TFrmFinAprop, FrmFinAprop);
          TFrmFinAprop(FrmFinAprop).TipoRelatorio := 0;
          TFrmFinAprop(FrmFinAprop).ListAprop := ListAprop;
          TFrmFinAprop(FrmFinAprop).Data1Fin := Data1Fin;
          TFrmFinAprop(FrmFinAprop).Data2Fin := Data2Fin;
          TFrmFinAprop(FrmFinAprop).Reconstrua1.Click;
          TFrmFinAprop(FrmFinAprop).windowstate := wsNormal;
        end;

      { if ExisteForm(TFrmFinAprop,FrmFinAprop) then
        begin
        // FrmFinAprop.Reconstrua1.Click;
        FrmFinAprop.show;
        end
        else
        _OpenWindow(TFrmFinAprop,FrmFinAprop);
        TFrmFinAprop(FrmFinAprop).windowstate := wsNormal; }

    end;

end;



procedure TFrmFinan.ApropriaGeralExecute(Sender: TObject);
begin

  if (dmAdoFinan.oPagar is TAdoFiltroEspecial) then
    begin
      ShowMessage('Falta Implementar para ADO');
      exit;
    end;

  with oRelGerencial do
    begin
      oFinPagar := dmAdoFinan.oPagar;
      oFinReceber := dmAdoFinan.oReceber;
      Data1Fin := frmfiltrofinan.dtData1.Date;
      Data2Fin := frmfiltrofinan.dtData2.Date;
      if Execute = true then
        AbreRelatorio;
    end;

end;

procedure TFrmFinan.TRansfFinExecute(Sender: TObject);

  function PegNumBanco(DataSet: TdataSet; tconta: string): string;
  var
    pesqTable: TADoDataSet;
    tcampo : string;
  begin
        if copy(DataSet.fieldbyName(tconta).asString, 1, 1) = '*' then
             tcampo :=
            copy(DataSet.fieldbyName(tconta).asString, 2, 24)
        else
            tcampo  :=
            DataSet.fieldbyName(tconta).asString;

        result := '';
    pesqTable := TADoDataSet.Create(self);
  //  pesqTable.Connection := (DataSet as TCustomADODataSet).Connection;
    PEsqTable := DevolveQuery('Select NBANCO,DESC2 from Bancos WHERE '+
       ' DESC2 = '''+tcampo + '''',
       dmadofinan.PATH_ESCRITOR, '',PEsqTable);

  {  pesqTable := TADoQuery.Create(self);
    pesqTable.Connection := (DataSet as TCustomADODataSet).Connection;
    with pesqTable do
      begin
        Parameters.clear();
        with Parameters.AddParameter do
          begin
            Name := 'PDESC2';
            DataType := ftstring;
            Direction := pdInput;
            // Size := 3;
          end;
        Sql.clear;
        Sql.Add('Select NBANCO,DESC2 from Bancos');
        Sql.Add('where ( DESC2 =  :PDESC2) ');
        if copy(DataSet.fieldbyName(tconta).asString, 1, 1) = '*' then
          Parameters.ParambyName('PDESC2').value :=
            copy(DataSet.fieldbyName(tconta).asString, 2, 24)
        else
          Parameters.ParambyName('PDESC2').value :=
            DataSet.fieldbyName(tconta).asString;
        Active := true;
      end; }
    if pesqTable.RecordCount < 1 then
      result := ''
    else
      begin
        result := pesqTable.fieldbyName('NBANCO').asString;
      end;
    pesqTable.Destroy;
  end;

  function PegDesc2Banco(DataSet: TdataSet; tconta: string): string;
  var
    pesqTable: TADoDataSet;
  begin
    result := '';
    pesqTable := TADoDataSet.Create(self);
  //  pesqTable.Connection := (DataSet as TCustomADODataSet).Connection;
    PEsqTable := DevolveQuery('Select NBANCO,DESC2 from Bancos WHERE NBANCO = '+trim(DataSet.fieldbyName(tconta).asString),
       dmadofinan.PATH_ESCRITOR, '',PEsqTable);
    {with pesqTable do
      begin
        Parameters.clear();
        with Parameters.AddParameter do
          begin
            Name := 'PNBANCO';
            DataType := ftInteger;
            Direction := pdInput;
          end;

        Sql.clear;
        Sql.Add('Select NBANCO,DESC2 from Bancos');
        Sql.Add('where (NBANCO =  :PNBANCO) ');
        Parameters.ParambyName('PNBANCO').value :=
          strtoint(trim(DataSet.fieldbyName(tconta).asString));
        Active := true;
      end;}
    if pesqTable.RecordCount < 1 then
      result := ''
    else
      begin
        result := pesqTable.fieldbyName('DESC2').asString;
      end;
    pesqTable.Destroy;
  end;

var
  ttipo, tcre, tdeb: string;
  TabFonte, TabDestino: TADODataSet;
  oFiltro: TAdoFiltroEspecial;
begin

  if dsDados.DataSet.RecordCount < 1 then
    exit;
  if ((dsDados.DataSet as TCustomADODataSet).name = 'PMOV_FIN') then
    begin
      tcre := PegDesc2Banco(dsDados.DataSet, 'CREDITO');
      if (tcre <> '') and (copy(dsDados.DataSet.fieldbyName('DEBITO').asString,
        1, 1) = '*') then
        tcre := '*' + tcre;
      tdeb := PegNumBanco(dsDados.DataSet, 'DEBITO');
      if tdeb <> '' then
        tdeb := ConvertaStrZero(tdeb, 2);
      ttipo := 'R';
      TabFonte := dmAdoFinan.oPagar.Otable;
      TabDestino := dmAdoFinan.oReceber.Otable;
      oFiltro := dmAdoFinan.oReceber;
    end
  else if ((dsDados.DataSet as TCustomADODataSet).name = 'RMOV_FIN') then
    begin
      tdeb := PegDesc2Banco(dsDados.DataSet, 'DEBITO');
      if (tdeb <> '') and (copy(dsDados.DataSet.fieldbyName('CREDITO').asString,
        1, 1) = '*') then
        tdeb := '*' + tdeb;
      tcre := PegNumBanco(dsDados.DataSet, 'CREDITO');
      if tcre <> '' then
        tcre := ConvertaStrZero(tcre, 2);
      ttipo := 'P';
      TabDestino := dmAdoFinan.oPagar.Otable;
      TabFonte := dmAdoFinan.oReceber.Otable;
      oFiltro := dmAdoFinan.oPagar;

    end
  else
    exit;

  if (tdeb = '') or (tcre = '') then
  begin
    ShowMessage(' tdeb = '+tdeb + ' e tcre = '+tcre);
    exit;
  end;

  with TabFonte do
    begin
      TabDestino.append;
      TabDestino.fieldbyName('DATA').asDateTime := fieldbyName('DATA')
        .asDateTime;
      TabDestino.fieldbyName('VALOR').asFloat := fieldbyName('VALOR').asFloat;
      TabDestino.fieldbyName('DEBITO').asString := tdeb;
      TabDestino.fieldbyName('CREDITO').asString := tcre;
      TabDestino.fieldbyName('TIPO').asString := ttipo;
      TabDestino.fieldbyName('HIST').asString := fieldbyName('HIST').asString;
      TabDestino.fieldbyName('DOC').asString := fieldbyName('DOC').asString;
      TabDestino.fieldbyName('TP_FIN').asBoolean := true;
      IndFuncaoSoma(oFiltro.Campos, 'VALOR', TabDestino.fieldbyName('VALOR')
        .asFloat, true, false);
      TabDestino.Post;
      oFiltro.ColocaTotal;
      COlocaSaldo;
    end;

end;

procedure TFrmFinan.TRansfFinUpdate(Sender: TObject);
begin
  if dsDados.DataSet <> nil then
    begin
      if (dsDados.DataSet.state in dsEditModes) then
        (Sender as TAction).enabled := false
      else
        (Sender as TAction).enabled := true;
    end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmFinan.ImprimeExecute(Sender: TObject);
var
  oImprime: TObjImprime;
begin
  oImprime := TObjImprime.Create;
{$IFDEF MLSA}
  oImprime.empresa := dmadofinan.UD_NOMEFIRMA;// 'M.Libanio Agric. S.A.';
{$ENDIF}
{$IFDEF DLS}
  oImprime.empresa := 'DJALMA LISBOA DA SILVA';
{$ENDIF}
  if ((dsDados.DataSet as TCustomADODataSet).name = 'RMOV_FIN') then
    begin
      oImprime.Cabecalho := 'Planilha Financeira - ENTRADAS';
      oImprime.DBGrid := dmAdoFinan.oReceber.DBGrid;
      oImprime.TotalImp := dmAdoFinan.oReceber.Campos.Total
        [dmAdoFinan.oReceber.Campos.IndexOf('VALOR')];
    end
  else
    begin
      oImprime.Cabecalho := 'Planilha Financeira - SAIDAS';
      oImprime.DBGrid := dmAdoFinan.oPagar.DBGrid;
      oImprime.TotalImp := dmAdoFinan.oPagar.Campos.Total
        [dmAdoFinan.oPagar.Campos.IndexOf('VALOR')];
    end;
  oImprime.DBGrid.Columns[HIST_ger].Width := oImprime.DBGrid.Columns[HIST_ger]
    .Width - 120;
  oImprime.DBGrid.Columns[TITULAR_ger].Width := oImprime.DBGrid.Columns
    [TITULAR_ger].Width - 40;

  oImprime.ImprimeDBGrid;
  oImprime.Destroy;
  oImprime.DBGrid.Columns[HIST_ger].Width := oImprime.DBGrid.Columns[HIST_ger]
    .Width + 120;
  oImprime.DBGrid.Columns[TITULAR_ger].Width := oImprime.DBGrid.Columns
    [TITULAR_ger].Width + 40;

end;

procedure TFrmFinan.ImprimeUpdate(Sender: TObject);
begin
  inherited;
  if dsDados.DataSet <> nil then
    begin
      if (dsDados.DataSet.state in dsEditModes) then
        (Sender as TAction).enabled := false
      else
        (Sender as TAction).enabled := true;
    end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmFinan.geral1Click(Sender: TObject);
begin
  _OpenWindow(TfrmFiltroPgrc, frmFiltroPgrc);

end;

function MonteEspecialQuery(str: string;
  tdado, tcampo1, tcampo2: string): string;
var
  vetSub: TStrings;
  ind: Integer;
  // tlit : string;
begin
  vetSub := PegSubCampos(tdado);

  //with QRPesq do
   // begin
      if tcampo2 <> '' then
        str := str + 'AND (  ('
      else
        str := str + 'AND (  ';
      for ind := 0 to (vetSub.Count - 1) do
        begin
          if ind <> 0 then
            str := str + 'or ';
          str := str + ' (' + tcampo1 + ' = ''' + vetSub.Strings[ind] + ''') ';

        end;
      if tcampo2 <> '' then
        begin
          str := str + ') OR ( ';
          for ind := 0 to (vetSub.Count - 1) do
            begin
              if (ind <> 0) then
                str := str + ' or ';
              str := str + ' (' + tcampo2 + ' = ''' + vetSub.Strings
                [ind] + ''') ';

            end;
          str := str + ')';
        end;
      str := str + ')';
   // end;
  result := str;
  // vetSub.Free;
end;

function MonteQuery(str: string; tdado, tnomecampo: string): string;

var
  vetSub: TStrings;
  ind: Integer;
begin
  vetSub := PegSubCampos(tdado);
 // with QRPesq do
    for ind := 0 to (vetSub.Count - 1) do
      begin
        if ind = 0 then
          str := str + ' and ( '
        else
          str := str + 'or ';
        str := str + ' (' + tnomecampo + ' LIKE ''%' + vetSub.Strings[ind]
          + '%'') ';
        if ind = (vetSub.Count - 1) then
          str := str + ')';
      end;
  result := str;
  // vetSub.Free;
end;

end.
