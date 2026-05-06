unit Parc2_Cto;

interface

uses
  Windows, Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  Dialogs, DBCtrls, DB, DBGrids, Grids, ExtCtrls, Mask, DM,
  // Ntable1,DBTables,funcoes,
  OleServer, Buttons, ComCtrls, variants, Word2000, WordXP, ntableAdo,
  ADODB, funcoes_server, DBXJSON, funcoes_uti, funcoes_conversao,
  funcoes_parceria; // funcoes;
// ,  Bde ;

{ const
  MLSA: Boolean = false; //true; }

type

  { THackInplaceEdit = class(TInplaceEdit)
    protected
    procedure KeyDown(var Key: Word; Shift: TShiftState); override;
    end; }

  TDBGrid = class(DBGrids.TDBGrid)
    protected
      function CreateEditor: TInplaceEdit; override;
  end;

  TFrm2Parc_Cto = class(TForm)
    DBGrid2: TDBGrid;
    Panel1: TPanel;
    Panel2: TPanel;
    Panel3: TPanel;
    Splitter1: TSplitter;
    Label1: TLabel;
    DBGrid3: TDBGrid;
    WordApplication1: TWordApplication;
    Panel4: TPanel;
    SpeedButton1: TSpeedButton;
    btnImpWord: TButton;
    DBGrid1: TDBGrid;
    Button1: TButton;
    DBNavigator1: TDBNavigator;
    WordDocument1: TWordDocument;
    procedure FormCreate(Sender: TObject);
    procedure DBGrid3Enter(Sender: TObject);
    procedure btnImpWordClick(Sender: TObject);
    procedure FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure DBGrid1KeyPress(Sender: TObject; var Key: Char);
    procedure DBGrid2Exit(Sender: TObject);
    procedure DBGrid3Exit(Sender: TObject);
    procedure DBGrid2Enter(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure DBGrid1Enter(Sender: TObject);
    procedure DBGrid3KeyPress(Sender: TObject; var Key: Char);
    procedure FormDestroy(Sender: TObject);

    private

      { private declarations }
    public
      { public declarations }
  end;

var
  Frm2Parc_Cto: TFrm2Parc_Cto;

implementation

uses fcadastro, FamiliaParc, SelPar, u_dmadofinan; // DmTrabalho,

// uses DM;

{$R *.DFM}

function TDBGrid.CreateEditor: TInplaceEdit;
begin
  result := inherited CreateEditor;
end;
{
  procedure THackInplaceEdit.KeyDown(var Key: Word; Shift: TShiftState);
  begin
  inherited KeyDown(Key, Shift);
  end; }

procedure TFrm2Parc_Cto.FormCreate(Sender: TObject);
var
i : integer;
begin
  dmadofinan.AtualQuery('QUADRAS');
  Application.CreateForm(TFrmCAdParceiro, FrmCAdParceiro);
  Application.CreateForm(TFrmFamilia, FrmFamilia);
  SysUtils.FormatSettings.TwoDigitYearCenturyWindow := 20;
  btnImpWord.Enabled := false;
  /// /DMTRab.tblCatProd.Active := true;
 dmadofinan.AtualQuery('CATPROD');

  Dmadofinan.QrCatProd.First;
  DBGrid3.Columns[0].PickList.Clear;

  with Dmadofinan.QrCatProd do
    begin
      while not(Eof = true) do
        begin
          if trim(FieldbyName('DESC').AsString) = '' then
            begin
              Next;
              continue;
            end;
          DBGrid3.Columns[0].PickList.Add(FieldbyName('DESC').AsString);
          Next;
        end;
      Dmadofinan.QrCatProd.First;
    end;
  DBNavigator1.DataSource := frmSelPar.DsParc;
  // end;
end;

procedure TFrm2Parc_Cto.DBGrid3Enter(Sender: TObject);
var

  tgleba: string;
begin
  // DbNavigator1.Enabled := false;
  DBNavigator1.DataSource := frmSelPar.DsProducao;
  if (frmSelPar.DsCto.Dataset.RecordCount > 0) and
    not(trim(frmSelPar.DsCto.Dataset.FieldbyName('GLEBA').AsString) = '') then
    begin

      DBGrid3.Columns[1].PickList.Clear;
      tgleba := frmSelPar.DsCto.Dataset.FieldbyName('GLEBA').Value;
      DBGrid3.Columns[1].PickList.Add('Todas');
      Dmadofinan.QrQuadras.Filter := 'GLEBA = ''' + tgleba + '''';
      Dmadofinan.QrQuadras.Filtered := true;
      with Dmadofinan.QrQuadras do
        begin
          while not(Eof = true) do
            begin
              if FieldbyName('FIM').AsFloat = 0 then
                DBGrid3.Columns[1].PickList.Add
                  (Dmadofinan.QrQuadras.FieldbyName('QUA').AsString);
              Next;
            end;
          Dmadofinan.QrQuadras.Filtered := false;

        end;
    end
  else
    begin
      Keybd_Event(VK_TAB, 0, 0, 0);
      Keybd_Event(VK_TAB, 0, KEYEVENTF_KEYUP, 0);
    end;
end;

procedure TFrm2Parc_Cto.DBGrid2Enter(Sender: TObject);
begin
  // DbNavigator1.Enabled := false;

  DBNavigator1.DataSource := frmSelPar.DsCto;
  if not(frmSelPar.DsParc.Dataset.RecordCount > 0) or
    (frmSelPar.DsParc.Dataset.FieldbyName('COD').isNull) then
    begin
      Keybd_Event(VK_TAB, 0, 0, 0);
      Keybd_Event(VK_TAB, 0, KEYEVENTF_KEYUP, 0);
    end
  else
    btnImpWord.Enabled := true;
end;

procedure TFrm2Parc_Cto.DBGrid2Exit(Sender: TObject);
var
  velhoestado: TDataSetState;
begin
  // velhoestado := FrmSelPar.DsCto.DataSet.State;
  if frmSelPar.DsCto.Dataset.State in [dsEdit, dsInsert] then
    begin
      try
        frmSelPar.DsCto.Dataset.post;
      except
        begin
          if velhoestado in [dsEdit] then
            begin
              Keybd_Event(VK_ESCAPE, 0, 0, 0);
              Keybd_Event(VK_ESCAPE, 0, KEYEVENTF_KEYUP, 0);
            end;
          DBGrid2.SetFocus;
        end;
      end;
    end;
end;

procedure TFrm2Parc_Cto.DBGrid3Exit(Sender: TObject);
var
  velhoestado: TDataSetState;
begin
  velhoestado := frmSelPar.DsProducao.Dataset.State;
  if frmSelPar.DsProducao.Dataset.State in [dsEdit, dsInsert] then
    begin
      try
        frmSelPar.DsProducao.Dataset.post;
      except
        begin
          if velhoestado in [dsEdit] then
            begin
              Keybd_Event(VK_ESCAPE, 0, 0, 0);
              Keybd_Event(VK_ESCAPE, 0, KEYEVENTF_KEYUP, 0);
            end;
          DBGrid3.SetFocus;
        end;
      end;
    end;
end;

procedure TFrm2Parc_Cto.FormKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
  if (Key = VK_ESCAPE) then
    begin
      if (ActiveControl.ClassName = 'TDBGrid') then
        begin
          if (TDBGrid(ActiveControl).DataSource.Dataset = nil) then
            close
          else if not(TDBGrid(ActiveControl).DataSource.Dataset.State
            in [dsEdit, dsInsert]) then
            close;
        end
      else
        close;
    end;
  inherited;

end;

procedure TFrm2Parc_Cto.DBGrid1KeyPress(Sender: TObject; var Key: Char);
begin
  if (Key in [#32 .. #255]) then
    begin
      FrmCAdParceiro.ShowModal;
      // Abort;
    end;
end;








// Funcoes Gerais do Sistema

procedure TFrm2Parc_Cto.SpeedButton1Click(Sender: TObject);
begin
  FrmFamilia.Show;
end;

procedure TFrm2Parc_Cto.FormClose(Sender: TObject; var Action: TCloseAction);
var
  i: Integer;
begin
  for i := 0 to ComponentCount - 1 do
    begin
      if Components[i] is TDBGrid then
        if TDBGrid(Components[i]).DataSource.Dataset.State in [dsEdit, dsInsert]
        then
          Abort;
    end;
  if FrmFamilia.visible = true then
    FrmFamilia.close;

  Action := CAFREE;

end;

procedure TFrm2Parc_Cto.btnImpWordClick(Sender: TObject);
var
  tdoc, tfaz: string;
  pFileName, ConfirmConversions, ReadOnly: OleVAriant;
  AddToRecentFiles, PasswordDocument, PasswordTemplate, Revert: OleVAriant;
  WritePasswordDocument, WritePasswordTemplate, Format: OleVAriant;
  SaveChanges: OleVAriant;
  What, Which, Count, Unit_: OleVAriant;
  Name_, type_: OleVAriant;
  RePlace: OleVAriant;
  DiretorioAtual: string;
  oldPoint, i: Integer;
  BMark: TBookMark;
  velhoCursor: TCursor;
  ListPlant: TStringList;
  Literais: TStringList;
begin
  try
    ListPlant := Plantacoes(frmSelPar.DsCto.Dataset.FieldbyName('GLEBA')
      .AsString);
  except
    raise Exception.Create('Erro na Pesquisa das Plantacoes');
  end;

  // 4.301  cacaueiros, tipo híbridos,
  Literais := TStringList.Create;

  for i := 0 to (ListPlant.Count - 1) do
    begin
      Literais.Add('');
      if Integer(TList(ListPlant.Objects[i]).Items[0]) <> 0 then
        Literais.Strings[i] := Literais.Strings[i] +
          inttostr(Integer(TList(ListPlant.Objects[i]).Items[0])) +
          ' árvores adultas , em produção,';
      if Integer(TList(ListPlant.Objects[i]).Items[1]) <> 0 then
        Literais.Strings[i] := Literais.Strings[i] + ' e ,' +
          inttostr(Integer(TList(ListPlant.Objects[i]).Items[1])) +
          ' árvores em desenvolvimento,';
      Literais.Strings[i] := Literais.Strings[i] + ' da cultura do ' +
        ListPlant.Strings[i];
      if (Integer(TList(ListPlant.Objects[i]).Items[0]) <> 0) and
        (Integer(TList(ListPlant.Objects[i]).Items[1]) <> 0) then
        Literais.Strings[i] := Literais.Strings[i] + ' ambos';
      Literais.Strings[i] := Literais.Strings[i] +
        ' adubados e roçados e com todas as ' +
        'práticas agrícolas atualizadas';
      Literais.Strings[i] := Literais.Strings[i] +
        ' conforme o Calendário Agrícola elaborado pela CEPLAC específico para a Gleba objeto deste contrato.';
    end;
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  DiretorioAtual := ExtractFilePAth(ParamStr(0));
  tdoc := DiretorioAtual + 'Contrato' +
    trim(frmSelPar.DsParc.Dataset.FieldbyName('COD').AsString) + '_' +
    trim(frmSelPar.DsCto.Dataset.FieldbyName('NCONTRA').AsString) + '.DOC';
  try
    CopiaArquivos(DiretorioAtual + 'Padrao.DOC', tdoc);
  except
    raise Exception.Create('Erro na Criação dos arquivos .DOC');
  end;

  with WordApplication1 do
    begin
      // visible := true;
      connect;

      try
        // visible := false;
        pFileName := tdoc;
        ConfirmConversions := false;
        ReadOnly := false;
        AddToRecentFiles := false;
        PasswordDocument := '';
        PasswordTemplate := '';
        Revert := false;
        WritePasswordDocument := '';
        WritePasswordTemplate := '';
        Format := wdOpenFormatAuto;
        try
          Documents.OpenOld(pFileName, ConfirmConversions, ReadOnly,
            AddToRecentFiles, PasswordDocument, PasswordTemplate, Revert,
            WritePasswordDocument, WritePasswordTemplate, Format);

        except
          disconnect;

          ShowMessage('eRRO AO ABRIR dOCUMENTO');
          exit;
        end;

        try

          RePlace := wdReplaceOne;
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

        With Selection.Find do
          begin
            Text := '[NOME_DO_PARCEIRO]';
            Replacement.Text := frmSelPar.DsParc.Dataset.FieldbyName
              ('Nome').AsString;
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
{$IFDEF MLSA}
        tfaz := SetorDesc
          (SetorAtual(frmSelPar.DsCto.Dataset.FieldbyName('GLEBA').AsString));
        // Replace :=wdReplaceOne;
        Selection.Find.ClearFormatting;
        Selection.Find.Replacement.ClearFormatting;

        With Selection.Find do
          begin
            Text := '[FAZENDA]';
            Replacement.Text := tfaz;
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            while ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace) = true do
              begin
                Wrap := wdFindContinue; // Continue;
              end;

          end;
        With Selection.Find do
          begin
            Text := '[INCRA]';
            Replacement.Text :=
              Incra(SetorAtual(frmSelPar.DsCto.Dataset.FieldbyName('GLEBA')
              .AsString));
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

{$ENDIF}
        With Selection.Find do
          begin
            Text := '[ECIVIL]';
            if frmSelPar.DsParc.Dataset.FieldbyName('ECIVIL').AsString = 'C'
            then
              Replacement.Text := 'casado'
            else if frmSelPar.DsParc.Dataset.FieldbyName('ECIVIL').AsString = 'S'
            then
              Replacement.Text := 'solteiro';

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
            Text := '[CIDENT]';
            Replacement.Text := frmSelPar.DsParc.Dataset.FieldbyName
              ('CIDENT').AsString;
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
            Text := '[CPF]';
            Replacement.Text := frmSelPar.DsParc.Dataset.FieldbyName
              ('CPF').AsString;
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
            Text := '[RESID]';
            Replacement.Text :=
              trim(frmSelPar.DsParc.Dataset.FieldbyName('RESID').AsString);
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

{$IFDEF MLSA}
        With Selection.Find do
          begin
            Text := '[MEMBROS]';
            Replacement.Text := '';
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

        with frmSelPar.oFiltro4 do
          begin
            if oTable.RecordCount > 0 then
              begin
                // oldpoint := PointRecord;
                oTable.DisableControls;
                BMark := oTable.GetBookMark;
                try
                  Unit_ := wdLine;
                  Count := 1;
                  oTable.First;
                  i := 0;
                  while not oTable.Eof do
                    begin
                      tfaz := oTable.FieldbyName('NOME').AsString;

                      if oTable.FieldbyName('GRAUFAM').AsString = 'CO' then
                        begin
                          if frmSelPar.DsParc.Dataset.FieldbyName('ECIVIL')
                            .AsString = 'S' then
                            begin
                              if oTable.FieldbyName('SEXO').AsString = 'M' then
                                tfaz := tfaz + ' , companheiro a '
                              else
                                tfaz := tfaz + ' , companheira a ';
                            end
                          else
                            begin
                              if oTable.FieldbyName('SEXO').AsString = 'M' then
                                tfaz := tfaz + ' , casado a '
                              else
                                tfaz := tfaz + ' , casada a ';
                            end;
                        end;

                      if oTable.FieldbyName('GRAUFAM').AsString = 'F' then
                        begin
                          if oTable.FieldbyName('SEXO').AsString = 'M' then
                            tfaz := tfaz + ' , filho '
                          else
                            tfaz := tfaz + ' , filha ';
                          if not oTable.FieldbyName('NASC').isNull then
                            tfaz := tfaz + ',' +
                              inttostr(IdadeAnos(oTable.FieldbyName('NASC')
                              .Value, date)) + ' anos de idade';
                        end;

                      if oTable.FieldbyName('GRAUFAM').AsString = 'AG' then
                        begin
                          if oTable.FieldbyName('SEXO').AsString = 'M' then
                            tfaz := tfaz + ' , agregado '
                          else
                            tfaz := tfaz + ' , agregada ';
                        end;

                      if i = (oTable.RecordCount - 1) then
                        tfaz := tfaz + '.'
                      else
                        tfaz := tfaz + ';';

                      Selection.TypeText(tfaz);

                      if i > 0 then
                        begin
                          Selection.TypeParagraph;
                          // Selection.InsertParagraph;
                        end
                      else
                        Selection.MoveDown(Unit_, Count, emptyParam);
                      inc(i, 1);
                      oTable.Next;
                      // if i = oldPoint then BMark := oTable.GetBookMark;
                    end;
                finally
                  if BMark <> nil then
                    begin
                      oTable.GotoBookMark(BMark);
                      oTable.FreeBookMark(BMark);
                    end;
                end;
                oTable.EnableControls;
              end;

          end;
{$ENDIF}
        With Selection.Find do
          begin
            Text := '[AREA]';
            Replacement.Text := trim(frmSelPar.DsCto.Dataset.FieldbyName('AREA')
              .AsString) + ' Ha';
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
            Text := '[GLEBA_DESC]';
            Replacement.Text :=
              trim(GlebaDesc(frmSelPar.DsCto.Dataset.FieldbyName('GLEBA')
              .AsString));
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
            Text := '[CULTURAS]';
            Replacement.Text := '';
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
        { unit_:= wdLine;
          count := 1; }
        for i := 0 to (Literais.Count - 1) do
          begin
            Selection.TypeText(Literais.Strings[i]);
            Selection.TypeParagraph;
          end;
        What := wdGoToTable;
        Which := wdGoToFirst;
        Count := 1;
        Selection.GoTo_(What, Which, Count, emptyParam);
        Unit_ := wdLine;
        Count := 1;
        Selection.MoveDown(Unit_, Count, emptyParam);
        Count := 1;
        Selection.InsertRows(Count);
        // percorre a Tabela de produçao com os dados do Produto
        with frmSelPar.oFIltro3 do
          begin
            if oTable.RecordCount > 0 then
              begin
                // oldpoint := PointRecord;
                oTable.DisableControls;
                BMark := oTable.GetBookMark;
                try
                  Unit_ := wdCell;
                  i := 0;
                  oTable.First;
                  while not oTable.Eof do
                    begin
                      // PointRecord := i;
                      // oTable.GotoNreg(LongInt(ListRecord[PointRecord]));
                      Selection.TypeText(oTable.FieldbyName('NomeProd').AsString
                        + '(' + trim(oTable.FieldbyName('UnidProd')
                        .AsString) + ')');
                      Selection.MoveRight(Unit_, Count, emptyParam);
                      Selection.TypeText('   ' + oTable.FieldbyName('QUANT1')
                        .AsString);
                      if (i <> (oTable.RecordCount - 1)) then
                        Selection.MoveRight(Unit_, Count, emptyParam);
                      // if i = oldPoint then BMark := oTable.GetBookMark;
                      oTable.Next;
                      inc(i, 1);
                    end;
                finally
                  // PointRecord := oldPoint;
                  if BMark <> nil then
                    begin
                      oTable.GotoBookMark(BMark);
                      oTable.FreeBookMark(BMark);
                    end;
                  oTable.EnableControls;
                end;
              end;
          end;
        With Selection.Find do
          begin
            Text := '[FIM_CONTRATO]';
            Replacement.Text :=
              DataExtendida(frmSelPar.DsCto.Dataset.FieldbyName('FIM')
              .AsDateTime);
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
            Text := '[INICIO_CONTRATO]';
            Replacement.Text :=
              DataExtendida(frmSelPar.DsCto.Dataset.FieldbyName('INICIO')
              .AsDateTime);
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
        What := wdGoToTable;
        Which := wdGoToFirst;
        Count := 3;
        Selection.GoTo_(What, Which, Count, emptyParam);

        with frmSelPar.oFiltro4 do
        // TFiltro(TTable1(FrmSelPar.DsFamilia.Dataset).oWner) do
          begin
            if oTable.RecordCount > 0 then
              begin
                // oldpoint := PointRecord;
                oTable.DisableControls;
                BMark := oTable.GetBookMark;
                try
                  Unit_ := wdCell;
                  // unit_:= wdLine;
                  Count := 1;
                  i := 0;
                  oTable.First;
                  while not oTable.Eof do
                    begin
                      tfaz := oTable.FieldbyName('NOME').AsString;
                      Selection.TypeText(tfaz);
                      Selection.MoveRight(Unit_, Count, emptyParam);
                      Selection.TypeText('');
                      if (i <> (oTable.RecordCount - 1)) then
                        Selection.MoveRight(Unit_, Count, emptyParam);
                      inc(i, 1);
                      oTable.Next;
                    end;
                finally
                  if BMark <> nil then
                    begin
                      oTable.GotoBookMark(BMark);
                      oTable.FreeBookMark(BMark);
                    end;
                  oTable.EnableControls;
                end;
              end;
          end;
        SaveChanges := true;
        ActiveDocument.close(SaveChanges, emptyParam, emptyParam);

        Quit;

        disconnect;
        Screen.Cursor := velhoCursor;
        if ListPlant <> nil then
          ListPlant.Destroy;
        if Literais <> nil then
          Literais.Destroy;

      except
        Screen.Cursor := velhoCursor;
        disconnect;
        if ListPlant <> nil then
          ListPlant.Destroy;
        if Literais <> nil then
          Literais.Destroy;
      end;

    end;

end;

{ procedure TFrm2Parc_Cto.DBGrid3KeyUp(Sender: TObject; var Key: Word;
  Shift: TShiftState);
  var
  rect : TRect;
  pt : Tpoint;
  begin
  if (char(Key) in [#32..#254]) then
  begin
  rect := DBGRID3.CellRect(DBGRid3.COL,DBGRid3.ROW);
  // col := THackDBGrid(DBGRid3).ROW;

  // DBGrid3.MouseDown(mbleft,ssLeft, 4, 5);
  pt := DbGrid3.ClientToScreen(rect.BottomRight);
  setcursorpos(pt.x,pt.y);
  Mouse_event(MOUSEEVENTF_LEFTDOWN,0,0,0,0);
  Mouse_event(MOUSEEVENTF_LEFTUP,0,0,0,0);
  //          end;
  //     end;
  end;

  end; }

procedure TFrm2Parc_Cto.DBGrid1Enter(Sender: TObject);
begin
  DBNavigator1.DataSource := frmSelPar.DsParc;
  // DbNavigator1.Enabled := true;

  btnImpWord.Enabled := false;
end;

procedure TFrm2Parc_Cto.DBGrid3KeyPress(Sender: TObject; var Key: Char);
var
  rect: TRect;
  pt: Tpoint;
  velhopt: Tpoint;
begin
  if (Char(Key) in [#32 .. #254]) then
    begin
      if (DBGrid3.Columns[(DBGrid3.COL - 1)].Field.ReadOnly = false) and
        ((DBGrid3.Columns[(DBGrid3.COL - 1)].PickList.Count > 0) or
        (DBGrid3.Columns[(DBGrid3.COL - 1)].buttonStyle in [cbsEllipsis]) or
        (DBGrid3.Columns[(DBGrid3.COL - 1)].Field.FieldKind in [fkLookUp])) then
        begin
          rect := DBGrid3.CellRect(DBGrid3.COL, DBGrid3.ROW);
          Dec(rect.BottomRight.x, 3);
          Dec(rect.BottomRight.y, 3);
          pt := DBGrid3.ClientToScreen(rect.BottomRight);
          getcursorpos(velhopt);
          setcursorpos(pt.x, pt.y);
          Mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, 0);
          Mouse_event(MOUSEEVENTF_LEFTUP, 0, 0, 0, 0);
          setcursorpos(velhopt.x, velhopt.y);
        end
      else
        inherited;
    end;
end;

procedure TFrm2Parc_Cto.FormDestroy(Sender: TObject);
begin
  FrmCAdParceiro.Destroy;
  FrmFamilia.Destroy;
end;

end.
