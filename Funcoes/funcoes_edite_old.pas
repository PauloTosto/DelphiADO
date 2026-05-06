unit funcoes_edite_old;

Interface

uses
  Windows, Graphics, Forms, Buttons, ExtCtrls, Messages, SysUtils, Classes,
  Controls, stdctrls, Checklst, comctrls, mask,
  Dialogs, formdlg, funcoes_class, dbgrids, dbCtrls, NUMeDIT, fframe1,
  F_ListBoxF2,
  DB, funcoes_conversao; // dbfuncoes ;//DBTables;  funcoes,

type

  TEditPanel = class(TFrame1)
    private
      RetornoWin: TwinControl;
      Tab_list: TList;
      FOnConfirma: TNotifyEvent;
      FOnAposConfirme: TNotifyEvent;
      FCombo_Estilo: string;
      function UltimoAtivo(const CurControl: TwinControl): boolean;
    public
      Ds: TDataSource;
      procedure GKeyDown(Sender: TObject; var key: Word; Shift: TShiftState);
      procedure GEscKeyDown(Sender: TObject; var key: Word; Shift: TShiftState);
      procedure resetacombos(opanel: TPanel);
      procedure PanelExit(Sender: TObject);
      procedure PanelEnter(Sender: TObject);
      constructor Create(AOwner: TComponent);
      destructor Destroy; override;
    published
      property OnConfirma: TNotifyEvent read FOnConfirma write FOnConfirma;
      property OnAposConfirme: TNotifyEvent read FOnAposConfirme
        write FOnAposConfirme;
      property Combo_Estilo: string read FCombo_Estilo write FCombo_Estilo;

  end;

  TArmeEdicao = class(TwinControl)
    private
      FDBGrid: TDBGrid;
      FOnConfirma: TNotifyEvent;
      FOnAposConfirme: TNotifyEvent;
      FCombo_Estilo: string;
      LinhasEdicao: TStringLinhas1;
      TodosCampos: TStrings;
      function GetCabecalho(index, index2: Integer): string;
      procedure PutCabecalho(index, index2: Integer; S: string);
      function GetoEdite(index, index2: Integer): TwinControl;
      procedure PutoEdite(index, index2: Integer; W: TwinControl);
      procedure ponhadbgrid(odbgrid: TDBGrid);

      function DesArmeEdicao: boolean;

      procedure ComportamentoAdoGetText(Sender: TField; var Text: string;
        DisplayText: boolean);

    public
      EPanel: TEditPanel;

      Top, Left: Integer;
      Top_Pad, Left_Pad: Integer;
      SempreVisivel: boolean;
      function Add(const S: string): Integer; overload;

      function ArmeEdicao: boolean;

      procedure Clear;
      procedure Show;
      constructor Create(AOwner: TComponent; TDBGrid: TDBGrid);
      destructor Destroy; override;
      function Edite: boolean;
      function Inserte: boolean;
      property Cabecalho[Index, index2: Integer]: string read GetCabecalho
        write PutCabecalho;
      property OEdite[Index, index2: Integer]: TwinControl read GetoEdite
        write PutoEdite;

      function Count: Integer;
      function CrieDbEdit(ocoluna: TColumn): TDBEdit;
      procedure Close;
      procedure PegAnteriores;
      function AtiveString(CurControl: TwinControl): boolean;
      function focused: boolean;

    published
      property OnConfirma: TNotifyEvent read FOnConfirma write FOnConfirma;
      property OnAposConfirme: TNotifyEvent read FOnAposConfirme
        write FOnAposConfirme;
      property Combo_Estilo: string read FCombo_Estilo write FCombo_Estilo;
      property DBGrid: TDBGrid read FDBGrid write ponhadbgrid;

  end;

  TPosicaoLin = class(TObject)
    cabtop: Integer;
    cableft: Integer;
    cabtam: Integer;
    cabalt: Integer;
    objtop: Integer;
    objleft: Integer;
    objtam: Integer;
    objalt: Integer;
    adc_tam: Integer;
    adc_alt: Integer;
  end;

  TLinEdicao = class(TObject)
    OlistLin: TList;
    maxtam: Integer;
    maxalt: Integer;
  end;

  TGuardaAnt = class(TObject)
    CurControl: TwinControl;
    Anterior: TStrings;
  end;

implementation

uses funcoes_hist;

constructor TArmeEdicao.Create(AOwner: TComponent; TDBGrid: TDBGrid);
begin
  inherited Create(AOwner);
  if TDBGrid <> nil then
    Parent := TDBGrid
  else
    Parent := AOwner as TwinControl;
  DBGrid := TDBGrid;

  FCombo_Estilo := '';

  LinhasEdicao := TStringLinhas1.Create;
  TodosCampos := TSTringList.Create;

  EPanel := TEditPanel.Create(self);
  if DBGrid <> nil then
    begin
      EPanel.Name := 'Fr' + DBGrid.Name;
      EPanel.Parent := DBGrid.Parent;
    end
  else
    begin
      EPanel.Name := 'Fr' + self.Name;
      EPanel.Parent := self.Parent;
    end;
  EPanel.Visible := false;
  // DBGrid := nil;
  Top := -1;
  Left := -1;
  width := 0;
  height := 0;
  Top_Pad := -1;
  Left_Pad := -1;
  SempreVisivel := false;
end;

destructor TArmeEdicao.Destroy;

begin
  DesArmeEdicao;
  if LinhasEdicao <> nil then
     LinhasEdicao.Free;

  TodosCampos.Free;
  EPanel.Destroy;

  inherited Destroy;
end;

function TArmeEdicao.Add(const S: string): Integer;
begin
  LinhasEdicao.Add(S);
end;

procedure TArmeEdicao.ComportamentoAdoGetText(Sender: TField; var Text: string;
  DisplayText: boolean);
begin
  Text := trimright((Sender as TStringField).value);
end;

function TArmeEdicao.Count: Integer;
begin
  result := LinhasEdicao.Count;
end;

function TArmeEdicao.GetCabecalho(index, index2: Integer): string;
begin
  result := LinhasEdicao.Cabecalho[index, index2];
end;

procedure TArmeEdicao.Clear;
var
  i: Integer;
begin
  DesArmeEdicao;
  for i := 0 to TodosCampos.Count - 1 do
    begin
      TGuardaAnt(TodosCampos.Objects[i]).Anterior.Clear;
      // TGuardaAnt(TodosCampos.Objects[i]).Anterior.Free;
      // TguardaAnt(TodosCampos.Objects[i]).Free;
    end;

  LinhasEdicao.Clear;
end;

procedure TArmeEdicao.PutCabecalho(index, index2: Integer; S: string);
begin
  LinhasEdicao.Cabecalho[index, index2] := S;
end;

function TArmeEdicao.GetoEdite(index, index2: Integer): TwinControl;
begin
  result := LinhasEdicao.OEdite[Index, index2];
end;

procedure TArmeEdicao.PutoEdite(index, index2: Integer; W: TwinControl);
begin
  LinhasEdicao.OEdite[Index, index2] := W;
end;

function TArmeEdicao.CrieDbEdit(ocoluna: TColumn): TDBEdit;
begin
  result := TDBEdit.Create(self);
  with result as TDBEdit do
    begin
      Visible := false;
      // autoselect := false;
      // autosize := false;
      if (ocoluna.Field = nil) then
        exit;
      DataSource := ocoluna.Grid.DataSource;
      DataField := ocoluna.Field.FieldName;
      width := ocoluna.width;
      if ocoluna.Field.DataType = ftstring then
        begin
          charcase := ecUpperCase;
          if ocoluna.Field.Size > 10 then
            begin
              if not Assigned(ocoluna.Field.OnGetText) then
                ocoluna.Field.OnGetText := ComportamentoAdoGetText;
            end;
        end;
      { if oColuna.Field.DataType = ftBCD then
        begin
        oColuna.Field.EditMask := '###.##9,99;1; ';
        // oColuna.Field.DisplayText := '99/99/9999;1; ';
        // width := width + (2 * 6);
        end;
      }
      if ocoluna.Field.DataType = ftDate then
        begin
          ocoluna.Field.EditMask := '99/99/9999;1; ';
          // oColuna.Field.DisplayText := '99/99/9999;1; ';
          width := width + (2 * 6);
        end;
      if ocoluna.Field.DataType = ftDateTime then
        begin
          ocoluna.Field.EditMask := '99/99/9999;1; ';
          // oColuna.Field.DisplayText := '99/99/9999;1; ';
          width := width + (2 * 6);
        end;
    end;
end;

function TArmeEdicao.ArmeEdicao: boolean;
var
  j, i, ttaborder: Integer;
  altura, tamanho, maxtam, linha_maior: Integer;
  oPosicao: TPosicaoLin;
  oListPos: TList;
  Olinha: TLinEdicao;
  ponto, ponto2: TPoint;
  margem_left, intervalo, inter_min, ttop, tleft, num_objs: Integer;
  form: TForm;
  fontform: Tfont;
  Panel_EPanel: TPanel;
  objGroup: TGroupBox;
  objGuarde: TGuardaAnt;
begin

  Panel_EPanel := nil;
  for i := 0 to EPanel.ControlCount - 1 do
    begin
      if (EPanel.Controls[i] as TwinControl) is TPanel then
        begin
          Panel_EPanel := EPanel.Controls[i] as TPanel;
          break;
        end;
    end;

  form := TForm(GetParentForm(self));
  ponto2 := getavecharsize(form.Canvas);
  fontform := Tfont.Create;

  fontform.Assign(form.Font);

  // Form.Font.Assign(epanel.Font);

  ponto := getavecharsize(form.Canvas);

  result := false;
  if LinhasEdicao.Count = 0 then
    exit;
  begin
    oListPos := TList.Create;
    maxtam := 0;

    margem_left := 4 * 4;
    inter_min := (2 * ponto.x);

    for i := 0 to LinhasEdicao.Count - 1 do
      begin
        Olinha := TLinEdicao.Create;
        Olinha.OlistLin := TList.Create;
        Olinha.maxtam := 0; // margem_left;
        Olinha.maxalt := 0;
        for j := 0 to LinhasEdicao.Maxindex do
          begin
            if (LinhasEdicao.OEdite[i, j] <> nil) and
              (TControl(LinhasEdicao.OEdite[i, j]) is TwinControl) then
              begin
                with LinhasEdicao.OEdite[i, j] as TwinControl do
                  begin
                    objGuarde := TGuardaAnt.Create;
                    objGuarde.CurControl := LinhasEdicao.OEdite[i, j]
                      as TwinControl;
                    objGuarde.Anterior := TSTringList.Create;
                    TodosCampos.AddObject(objGuarde.CurControl.Name, objGuarde);
                    if Parent <> nil then
                      LinhasEdicao.OParent[i, j] := Parent;
                    // guarda o Parent para nào destruir o Controle
                    oPosicao := TPosicaoLin.Create;
                    oPosicao.cabtam := length(LinhasEdicao.Cabecalho[i, j]) *
                      ponto.x + inter_min;
                    // width := (width div ponto2.x) * ponto.x;
                    // height := height; //div ponto2.y) * ponto.y;
                    oPosicao.cabalt := ponto.y + 4; // padrao
                    oPosicao.objalt := height + 2;
                    oPosicao.objtam := width + inter_min;
                    // if ((LinhasEdicao.OEdite[i,j] as TwinControl) is TDBcOMBObOX) then
                    // oposicao.objalt := oposicao.objAlt + 6;
                    if ((LinhasEdicao.OEdite[i, j] as TwinControl) is TDBEdit)
                    then
                      oPosicao.objalt := oPosicao.objalt + 6;

                    if (i = LinhasEdicao.Count - 1) and
                      ((LinhasEdicao.OEdite[i, j] as TwinControl)
                      is TDBEditCheckList) then
                      oPosicao.adc_tam := width + inter_min;

                    if ((oPosicao.objtam + oPosicao.adc_tam) > oPosicao.cabtam)
                    then
                      Olinha.maxtam := Olinha.maxtam + oPosicao.objtam +
                        oPosicao.adc_tam
                    else
                      Olinha.maxtam := Olinha.maxtam + oPosicao.cabtam;

                    if (oPosicao.cabalt + oPosicao.objalt) > Olinha.maxalt then
                      Olinha.maxalt := (oPosicao.cabalt + oPosicao.objalt);

                    Olinha.maxtam := Olinha.maxtam + inter_min;
                    // dist. horiz entre objetos

                    Olinha.OlistLin.Add(oPosicao);
                  end;
              end
            else
              Olinha.OlistLin.Add(nil);
          end;
        if Olinha.maxtam > maxtam then
          begin
            maxtam := Olinha.maxtam;

          end;

        oListPos.Add(Olinha);
      end;

    altura := 8;

    ttop := altura;

    // margem_left :=
    for i := 0 to oListPos.Count - 1 do
      begin
        Olinha := oListPos[i];
        intervalo := 0;
        if maxtam > Olinha.maxtam then
          intervalo := (maxtam - Olinha.maxtam);
        num_objs := 0;
        for j := 0 to Olinha.OlistLin.Count - 1 do
          if Olinha.OlistLin[j] <> nil then
            INC(num_objs, 1);
        if (intervalo <> 0) and (num_objs > 2) then
          intervalo := intervalo div num_objs;
        if intervalo < inter_min then
          intervalo := inter_min;
        tleft := margem_left;
        for j := 0 to Olinha.OlistLin.Count - 1 do
          begin
            if Olinha.OlistLin[j] <> nil then
              begin
                oPosicao := Olinha.OlistLin[j];
                oPosicao.cableft := tleft;
                oPosicao.objleft := tleft;
                oPosicao.cabtop := ttop;
                oPosicao.objtop := (ttop + oPosicao.cabalt);
                if oPosicao.objtam > oPosicao.cabtam then
                  tleft := tleft + oPosicao.objtam + intervalo
                else
                  tleft := tleft + oPosicao.cabtam + intervalo;
                Olinha.OlistLin[j] := oPosicao;

              end;
          end;
        ttop := ttop + Olinha.maxalt + 8;
        altura := altura + Olinha.maxalt + 8;
        oListPos[i] := Olinha;
      end;

    altura := altura + 16;
    tamanho := maxtam + margem_left + margem_left;

    // centralizar os controles em funçao da linhade maior tamanho

    with EPanel do
      try
        Align := alnone;
        Borderwidth := 2;
        tabstop := false;

        onExit := PanelExit;
        onEnter := PanelEnter;
        // Parent :=  DBGrid.Parent;

        width := tamanho;
        height := altura;

        ttaborder := 0;
        for i := 0 to LinhasEdicao.Count - 1 do
          begin
            Olinha := oListPos[i];
            for j := 0 to LinhasEdicao.Maxindex do
              begin
                if (LinhasEdicao.OEdite[i, j] <> nil) and
                  (TControl(LinhasEdicao.OEdite[i, j]) is TwinControl) then
                  begin
                    oPosicao := Olinha.OlistLin[j];
                    objGroup := TGroupBox.Create(EPanel);
                    with objGroup do
                      begin
                        if Panel_EPanel <> nil then
                          Parent := Panel_EPanel
                        else
                          Parent := EPanel;
                        Visible := true;
                        tabstop := false;
                        Left := oPosicao.cableft - 6;
                        Top := oPosicao.cabtop;
                        // width  := //oposicao.cabtam;
                        width := oPosicao.objtam + 4 + 4;
                        height := oPosicao.objalt + oPosicao.cabalt + 8;
                        caption := LinhasEdicao.Cabecalho[i, j];
                      end;

                    with LinhasEdicao.OEdite[i, j] as TwinControl do
                      begin
                        if Panel_EPanel <> nil then
                          Parent := Panel_EPanel
                        else
                          Parent := EPanel;

                        enabled := true;
                        Visible := true;
                        taborder := ttaborder;
                        tabstop := true;
                        Left := oPosicao.objleft;
                        Top := oPosicao.objtop;
                        INC(ttaborder, 1);
                      end;
                    if (LinhasEdicao.OEdite[i, j] as TwinControl) is TDBEdit
                    then
                      with LinhasEdicao.OEdite[i, j] as TDBEdit do
                        begin
                          if not Assigned(onkeydown) then
                            onkeydown := GKeyDown;
                        end;
                    if (LinhasEdicao.OEdite[i, j] as TwinControl) is TDBComboBox
                    then
                      with LinhasEdicao.OEdite[i, j] as TDBComboBox do
                        begin
                          if not Assigned(onkeydown) then
                            onkeydown := GKeyDown;
                          // if trim(Text) = '' then
                          // Itemindex := -1;
                        end;
                    if (LinhasEdicao.OEdite[i, j] as TwinControl) is TDBListBox
                    then
                      with LinhasEdicao.OEdite[i, j] as TDBListBox do
                        begin
                          if not Assigned(onkeydown) then
                            onkeydown := GKeyDown;
                        end;
                    if (LinhasEdicao.OEdite[i, j] as TwinControl) is TDBLookUpComboBox
                    then
                      with LinhasEdicao.OEdite[i, j] as TDBLookUpComboBox do
                        begin
                          if not Assigned(onkeydown) then
                            onkeydown := GKeyDown;
                        end;
                    if (LinhasEdicao.OEdite[i, j] as TwinControl) is TDateTimePicker
                    then
                      with LinhasEdicao.OEdite[i, j] as TDateTimePicker do
                        begin
                          if not Assigned(onkeydown) then
                            onkeydown := GEscKeyDown;
                        end;
                  end;
              end;
          end;

      finally

        for i := 0 to oListPos.Count - 1 do
          begin
            Olinha := oListPos[i];
            Olinha.OlistLin.Free;
          end;
        oListPos.Free;
      end;
    EPanel.Visible := false;
  end;

  // Form.Font.Assign(FontForm);

  fontform.Free;

end;

function TArmeEdicao.DesArmeEdicao: boolean;
var
  j, i: Integer;
begin
  for i := 0 to LinhasEdicao.Count - 1 do
    begin
      for j := 0 to LinhasEdicao.Maxindex do
        begin
          if (LinhasEdicao.OEdite[i, j] <> nil) and
            (TComponent(LinhasEdicao.OEdite[i, j]) is TControl) and
            (TControl(LinhasEdicao.OEdite[i, j]) is TwinControl) then
            with TwinControl(LinhasEdicao.OEdite[i, j]) do
              begin
                Visible := false;
                if LinhasEdicao.OParent[i, j] <> nil then
                  begin
                    if Assigned(LinhasEdicao.OParent[i, j]) then
                      begin
                        Parent := LinhasEdicao.OParent[i, j];
                        LinhasEdicao.OParent[i, j] := nil;
                      end;
                  end
                else
                  begin
                    Parent := nil;
                    Free;
                  end;
              end;
        end;
    end;

end;

procedure TArmeEdicao.Show;
var
  i, j: Integer;
  inicio, some: TPoint;
  rect: TRect;
  form: TForm;
  CurControl: TwinControl;

begin
  if EPanel = nil then
    exit;
  form := TForm(GetParentForm(EPanel.Parent));
  EPanel.RetornoWin := form.ActiveControl;
  // self.FCombo_Estilo
  if (self.Top = -1) or (self.Left = -1) then
    begin // se o top_pad e left_pad nao estiverem definidos
      CurControl := DBGrid.Parent;
      some.x := 0;
      some.y := 0;
      while not((CurControl as TwinControl) is TTabSheet) do // TForm) do
        begin
          some.x := some.x + CurControl.Left;
          some.y := some.y + CurControl.Top;
          CurControl := CurControl.Parent;
        end;
      rect := form.ClientRect;

      EPanel.Left := some.x + DBGrid.Left;
      EPanel.Top := some.y + DBGrid.Top + (DBGrid.height) + 30;

      while (EPanel.Left + EPanel.width) + 2 > rect.Right do
        EPanel.Left := EPanel.Left - 1;
      while (EPanel.Top + EPanel.height) + 2 > rect.Bottom do
        EPanel.Top := EPanel.Top - 1;
    end
  else
    begin
      EPanel.Top := self.Top;
      EPanel.Left := self.Left;
    end;
  if self.width <> 0 then
    EPanel.width := self.width;
  if self.height <> 0 then
    EPanel.height := self.height;

  EPanel.Visible := true;
  EPanel.enabled := false;

  for i := 0 to EPanel.ControlCount - 1 do
    begin
      if (EPanel.Controls[i] is TwinControl) then
        with (EPanel.Controls[i] as TwinControl) do
          begin
            enabled := false;
            Visible := true;
            if ControlCount <> 0 then
              for j := 0 to ControlCount - 1 do
                begin
                  Controls[j].enabled := false;
                  Controls[j].Visible := true;
                end;
          end;
    end;

  EPanel.refresh;
  EPanel.Show;
end;

function TArmeEdicao.Edite: boolean;
var
  i, j: Integer;
  tfieldfoco: string;
  Panel_EPanel: TPanel;
  CurControl, curtab: TwinControl;

begin

  if EPanel = nil then
    exit;

  if Assigned(FOnConfirma) then
    EPanel.OnConfirma := FOnConfirma;
  if Assigned(FOnAposConfirme) then
    EPanel.OnAposConfirme := FOnAposConfirme;
  EPanel.FCombo_Estilo := self.FCombo_Estilo;
  EPanel.enabled := true;

  if EPanel.Visible = false then
    self.Show;
  EPanel.refresh;
  EPanel.enabled := true;

  with EPanel do
    for i := 0 to ControlCount - 1 do
      begin
        if (Controls[i] is TwinControl) then
          begin
            (Controls[i] as TwinControl).enabled := true;
            (Controls[i] as TwinControl).Visible := true;
            if (Controls[i] as TwinControl).ControlCount <> 0 then
              with Controls[i] as TwinControl do
                begin
                  for j := 0 to ControlCount - 1 do
                    begin
                      with Controls[j] as TwinControl do
                        begin
                          enabled := true;
                          Visible := true;
                        end;
                    end;
                end;
          end;
      end;

  EPanel.Show;
  // quando o DS não é o mesmo do DBGrid o Ds deve ser determinado
  // if  (EPanel.Ds = nil) and (DBGRID <> nil) and  (DBGrid.selectedIndex <> -1) then
  if (DBGrid <> nil) and (DBGrid.selectedIndex <> -1) then
    begin

      tfieldfoco := DBGrid.Columns[DBGrid.selectedIndex].FieldName;
      with EPanel do
        begin
          for i := 0 to ControlCount - 1 do
            begin
              if (Controls[i] is TwinControl) then
                begin
                  with Controls[i] as TwinControl do
                    for j := 0 to ControlCount - 1 do
                      begin
                        if (Controls[j] is TDBEdit) and
                          ((Controls[j] as TDBEdit).Field <> nil) and
                          ((Controls[j] as TDBEdit).Field.FieldName = tfieldfoco)
                        then
                          begin
                            if (Controls[j] as TwinControl).canFocus then
                              begin
                                (Controls[j] as TwinControl).SetFocus;
                                exit;
                              end;
                            break;
                          end;
                        if (Controls[j] is TDBComboBox) and
                          ((Controls[j] as TDBComboBox).Field <> nil) and
                          ((Controls[j] as TDBComboBox)
                          .Field.FieldName = tfieldfoco) then
                          begin
                            if (Controls[j] as TwinControl).canFocus then
                              begin
                                (Controls[j] as TwinControl).SetFocus;
                                exit;
                              end;
                            break;
                          end;
                        if (Controls[j] is TDBListBox) and
                          ((Controls[j] as TDBListBox).Field <> nil) and
                          ((Controls[j] as TDBListBox)
                          .Field.FieldName = tfieldfoco) then
                          begin
                            if (Controls[j] as TwinControl).canFocus then
                              begin
                                (Controls[j] as TwinControl).SetFocus;
                                break;
                              end;
                            exit;
                          end;

                      end;
                end;
            end;

        end;

      for i := 0 to LinhasEdicao.Count - 1 do
        for j := 0 to LinhasEdicao.Maxindex - 1 do
          if LinhasEdicao.OEdite[i, j] <> nil then
            with LinhasEdicao.OEdite[i, j] as TwinControl do
              begin
                if canFocus then
                  begin
                    SetFocus;
                    exit;
                  end;
              end;

      if (DBGrid <> nil) and not(DBGrid.DataSource.DataSet.state in [dsEdit])
      then
        begin
          DBGrid.DataSource.DataSet.Edit;
        end;
    end;

end;

function TArmeEdicao.Inserte: boolean;
var
  i, j: Integer;
  tfieldfoco: string;
  Panel_EPanel: TPanel;
  CurControl, curtab: TwinControl;

begin
  if EPanel = nil then
    exit;
  if Assigned(FOnConfirma) then
    EPanel.OnConfirma := FOnConfirma;
  if Assigned(FOnAposConfirme) then
    EPanel.OnAposConfirme := FOnAposConfirme;
  EPanel.FCombo_Estilo := self.FCombo_Estilo;
  EPanel.enabled := true;

  if EPanel.Visible = false then
    self.Show;
  EPanel.refresh;
  EPanel.enabled := true;

  with EPanel do
    for i := 0 to ControlCount - 1 do
      begin
        if (Controls[i] is TwinControl) then
          begin
            (Controls[i] as TwinControl).enabled := true;
            (Controls[i] as TwinControl).Visible := true;
            if (Controls[i] as TwinControl).ControlCount <> 0 then
              with Controls[i] as TwinControl do
                begin
                  for j := 0 to ControlCount - 1 do
                    begin
                      with Controls[j] as TwinControl do
                        begin
                          enabled := true;
                          Visible := true;
                        end;
                    end;
                end;
          end;
      end;

  EPanel.Show;

  for i := 0 to LinhasEdicao.Count - 1 do
    for j := 0 to LinhasEdicao.Maxindex - 1 do
      if LinhasEdicao.OEdite[i, j] <> nil then
        with LinhasEdicao.OEdite[i, j] as TwinControl do
          begin
            if canFocus then
              begin
                SetFocus;
                exit;
              end;
          end;
  if (DBGrid <> nil) and not(DBGrid.DataSource.DataSet.state in [dsInsert]) then
    begin
      DBGrid.DataSource.DataSet.Insert;
    end;
end;

procedure TArmeEdicao.Close;
var
  i: Integer;
  tret: boolean;
begin
  if (EPanel <> nil) then
    begin
      tret := false;
      for i := 0 to EPanel.Tab_list.Count - 1 do
        if TwinControl(EPanel.Tab_list[i]).enabled then
          tret := true;
      EPanel.enabled := false;
      if (tret = true) and (EPanel.RetornoWin <> nil) then
        EPanel.RetornoWin.SetFocus;
    end;
end;

function TArmeEdicao.focused: boolean;
var
  i: Integer;
begin
  result := false;
  if EPanel.Visible = false then
    exit;
  for i := 0 to EPanel.ComponentCount - 1 do
    if EPanel.Components[i] is TwinControl and TwinControl(EPanel.Components[i])
      .enabled then
      result := true;

end;

procedure TArmeEdicao.PegAnteriores;
var
  ttext: string;
  i, j, z: Integer;
begin
  z := 0;
  for i := 0 to LinhasEdicao.Count - 1 do
    begin
      for j := 0 to LinhasEdicao.Maxindex do
        begin
          if (LinhasEdicao.OEdite[i, j] <> nil) and
            (TControl(LinhasEdicao.OEdite[i, j]) is TwinControl) then
            begin
              if (LinhasEdicao.OEdite[i, j] as TwinControl) is TDBEdit then
                with LinhasEdicao.OEdite[i, j] as TDBEdit do
                  ttext := Text;
              if (LinhasEdicao.OEdite[i, j] as TwinControl) is TDBComboBox then
                with LinhasEdicao.OEdite[i, j] as TDBComboBox do
                  ttext := Text;
              if (LinhasEdicao.OEdite[i, j] as TwinControl) is TDBListBox then
                with LinhasEdicao.OEdite[i, j] as TDBListBox do
                  ttext := Text;
              if (LinhasEdicao.OEdite[i, j] as TwinControl) is TDBLookUpComboBox
              then
                with LinhasEdicao.OEdite[i, j] as TDBLookUpComboBox do
                  ttext := Text;
              with TGuardaAnt(TodosCampos.Objects[z]).Anterior do
                begin
                  if Count = 0 then
                    Add(ttext)
                  else if comparestr(ttext, Strings[Count - 1]) <> 0 then
                    begin
                      Insert(0, ttext);
                      if Count > LinhasEdicao.Maxindex then
                        Delete(Count - 1);
                    end;
                end;
              INC(z, 1);
            end;
        end;
    end;
end;

function TArmeEdicao.AtiveString(CurControl: TwinControl): boolean;
var
  ListBox: TListBoxDialog;
  i, j: Integer;
  // TStringValideCombo : TStrings;
begin

  for i := 0 to TodosCampos.Count - 1 do
    if CurControl = TGuardaAnt(TodosCampos.Objects[i]).CurControl then
      break;
  if not(i < TodosCampos.Count) then
    exit;

  result := false;
  ListBox := TListBoxDialog.Create(CurControl.Parent);

  if (CurControl is TCustomComboBox) and
    (TGuardaAnt(TodosCampos.Objects[i]).Anterior.Count > 0) then
    begin
      j := 0;
      while j < TGuardaAnt(TodosCampos.Objects[i]).Anterior.Count do
        begin
          if (CurControl as TCustomComboBox)
            .Items.IndexOf(TGuardaAnt(TodosCampos.Objects[i]).Anterior[j]) = -1
          then
            TGuardaAnt(TodosCampos.Objects[i]).Anterior.Delete(j)
          else
            INC(j, 1);
        end;

    end;

  ListBox.SetLines(TGuardaAnt(TodosCampos.Objects[i]).Anterior);

  if ListBox.Execute then
    begin
      if CurControl is TDBEdit then
        with CurControl as TDBEdit do
          begin
            if (DataSource.DataSet.state <> dsEdit) or
              (DataSource.DataSet.state <> dsInsert) then
              DataSource.DataSet.Edit;
            Text := ListBox.SelItem;
            Field.value := Text;

          end;

      if CurControl is TDBComboBox then
        with CurControl as TDBComboBox do
          begin
            if (DataSource.DataSet.state <> dsEdit) or
              (DataSource.DataSet.state <> dsInsert) then
              DataSource.DataSet.Edit;
            SelText := ListBox.SelItem;
            // Field.value := text;
            // ItemIndex := Items.IndexOf(Text);
            refresh;
          end
      else if CurControl is TComboBox then
        with CurControl as TComboBox do
          begin
            Text := ListBox.SelItem;
            ItemIndex := Items.IndexOf(Text);
          end;
      if CurControl is TDBListBox then
        with CurControl as TDBListBox do
          begin
            if (DataSource.DataSet.state <> dsEdit) or
              (DataSource.DataSet.state <> dsInsert) then
              DataSource.DataSet.Edit;
            Text := ListBox.SelItem;
            // ItemIndex := Items.IndexOf(Text);
            Field.value := Text;
          end;
      { if CurControl is TDBLookUpComboBox then
        with CurControl as TDBLookUpComboBox do
        begin
        if (DataSource.DataSet.State <> dsEdit) or
        (DataSource.DataSet.State <> dsInsert) then
        DataSource.DataSet.Edit;
        Text := ListBox.SelItem;
        end; }

      result := true;
    end;
  ListBox.Free;

end;


// está funçao verifica dentro do Panel se o controle é o último
// de uma relação

constructor TEditPanel.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  Tab_list := TList.Create;
  Ds := nil;
end;

destructor TEditPanel.Destroy;
begin
  Tab_list.Free;
  inherited Destroy;
end;

procedure TEditPanel.PanelEnter(Sender: TObject);
var
  form: TForm;
  List: TList;
  i: Integer;

  Panel_EPanel: TPanel;
begin

  Panel_EPanel := nil;
  for i := 0 to ControlCount - 1 do
    begin
      if (Controls[i] as TwinControl) is TPanel then
        begin
          Panel_EPanel := Controls[i] as TPanel;
          break;
        end;
    end;

  Tab_list.Clear;
  List := TList.Create;
  form := TForm(GetParentForm(self));
  form.GetTabOrderList(List);

  for i := 0 to List.Count - 1 do
    begin
      if (TwinControl(List[i]).tabstop) and (TwinControl(List[i]).canFocus) and
        (TwinControl(List[i]).Parent <> (self as TwinControl)) and
        (TwinControl(List[i]) <> (self as TwinControl)) and
        ((TwinControl(List[i]).Parent <> Panel_EPanel)) then
        begin
          Tab_list.Add(List[i]);
          TwinControl(List[i]).tabstop := false;
        end;
    end;
  { for i := 0 to self.ControlCount - 1 do
    (self.ControlS[i] as TControl).enabled := true; }

  if (form.Menu = nil) and (Application.MainForm.Menu <> nil) then
    for i := 0 to Application.MainForm.Menu.Items.Count - 1 do
      Application.MainForm.Menu.Items[i].enabled := false;

end;

procedure TEditPanel.PanelExit(Sender: TObject);

var
  form: TForm;
  i, j: Integer;
begin

  form := TForm(GetParentForm(self));
  // Ds := nil;

  if (Ds = nil) then
    begin

      if ((Owner as TArmeEdicao).DBGrid <> nil) and
        ((Owner as TArmeEdicao).DBGrid.DataSource <> nil) then
        begin
          Ds := (Owner as TArmeEdicao).DBGrid.DataSource;

        end
      else
        begin
          for i := 0 to ControlCount - 1 do
            if (Controls[i] is TwinControl) then
              begin
                if (Controls[i] as TwinControl) is TDBEdit then
                  begin
                    Ds := (Controls[i] as TDBEdit).Field.DataSet.DataSource;

                    break;
                  end;
                if (Controls[i] as TwinControl) is TDBComboBox then
                  begin
                    Ds := (Controls[i] as TDBComboBox).Field.DataSet.DataSource;
                    break;
                  end;
              end;
        end;
    end;
  if (Ds <> nil) and (Ds.DataSet.state in [dsEdit, dsInsert]) then
    if (Ds.DataSet.modified = true) then
      begin
        try
          Ds.DataSet.Post;
        except
          Ds.DataSet.Cancel;
          for i := 0 to ControlCount - 1 do
            begin
              if (Controls[i] is TwinControl) then
                begin
                  (Controls[i] as TwinControl).enabled := false;
                  if (Controls[i] as TwinControl).ControlCount <> 0 then
                    with Controls[i] as TwinControl do
                      begin
                        for j := 0 to ControlCount - 1 do
                          begin
                            Controls[j].enabled := false;

                          end;
                      end;
                end;
            end;
          for i := 0 to Tab_list.Count - 1 do
            TwinControl(Tab_list[i]).tabstop := true;
          if (form.Menu = nil) and (Application.MainForm.Menu <> nil) then
            for i := 0 to Application.MainForm.Menu.Items.Count - 1 do
              Application.MainForm.Menu.Items[i].enabled := true;
          self.enabled := false;
          self.Visible := (Owner as TArmeEdicao).SempreVisivel;
          abort;
          exit;
        end;
      end
    else
      begin
        if (Ds <> nil) then
          begin
            Ds.DataSet.Cancel;
          end;
      end;
  if (Ds <> nil) and (Ds.DataSet.state in [dsEdit, dsInsert]) and
    (Ds.DataSet.modified = true) then
    try
      Ds.DataSet.Post;
    except
      Ds.DataSet.Cancel;
      for i := 0 to ControlCount - 1 do
        begin
          if (Controls[i] is TwinControl) then
            begin
              (Controls[i] as TwinControl).enabled := false;
              if (Controls[i] as TwinControl).ControlCount <> 0 then
                with Controls[i] as TwinControl do
                  begin
                    for j := 0 to ControlCount - 1 do
                      begin
                        Controls[j].enabled := false;
                      end;
                  end;
            end;
        end;

      for i := 0 to Tab_list.Count - 1 do
        TwinControl(Tab_list[i]).tabstop := true;
      if (form.Menu = nil) and (Application.MainForm.Menu <> nil) then
        for i := 0 to Application.MainForm.Menu.Items.Count - 1 do
          Application.MainForm.Menu.Items[i].enabled := true;
      self.enabled := false;
      self.Visible := (Owner as TArmeEdicao).SempreVisivel;
      abort;
      exit;
    end;

  self.enabled := false;

  for i := 0 to ControlCount - 1 do
    begin
      if (Controls[i] is TwinControl) then
        begin
          (Controls[i] as TwinControl).enabled := false;
          if (Controls[i] as TwinControl).ControlCount <> 0 then
            with Controls[i] as TwinControl do
              begin
                for j := 0 to ControlCount - 1 do
                  begin
                    Controls[j].enabled := false;
                  end;
              end;
        end;
    end;
  for i := 0 to Tab_list.Count - 1 do
    TwinControl(Tab_list[i]).tabstop := true;

  if (form.Menu = nil) and (Application.MainForm.Menu <> nil) then
    for i := 0 to Application.MainForm.Menu.Items.Count - 1 do
      Application.MainForm.Menu.Items[i].enabled := true;
  self.Visible := (Owner as TArmeEdicao).SempreVisivel;
  // self.visible := false;

  if Assigned(FOnConfirma) then
    FOnConfirma(self);

  if (RetornoWin <> nil) then
    RetornoWin.SetFocus;
end;

// KeyDown generico (para todos)
procedure TEditPanel.GKeyDown(Sender: TObject; var key: Word;
  Shift: TShiftState);
var
  // DS : TDataSource;
  inclui: boolean;
  CurControl: TwinControl;
  bMark: TBookMark;
  ofield: TField;
  key_tab: Word;
begin
  if Ds = nil then
    begin
      if ((Owner) as TwinControl is TArmeEdicao) then
        if ((self.Owner as TArmeEdicao).DBGrid <> nil) and
          ((self.Owner as TArmeEdicao).DBGrid.DataSource <> nil) then
          Ds := (self.Owner as TArmeEdicao).DBGrid.DataSource
    end;
  if (Sender as TwinControl) is TDBEdit then
    begin
      CurControl := Sender as TDBEdit;
      if Ds = nil then
        Ds := (Sender as TDBEdit).Field.DataSet.DataSource;
    end;
  if (Sender as TwinControl) is TDBComboBox then
    begin
      CurControl := Sender as TDBComboBox;
      if Ds = Nil then
        Ds := (Sender as TDBComboBox).Field.DataSet.DataSource;
    end;
  if (Sender as TwinControl) is TDBListBox then
    begin
      CurControl := Sender as TDBListBox;
      if Ds = Nil then
        Ds := (Sender as TDBListBox).Field.DataSet.DataSource;
    end;

  if (Sender as TwinControl) is TCustomComboBox then
    with Sender as TCustomComboBox do
      if DroppedDown then
        begin
          inherited KeyDown(key, Shift);
          exit;
        end
      else
        DroppedDown;

  if ((key = vk_tab) or ((key = vk_down) and not(ssAlt in Shift))) then
    begin
      SelectNext(CurControl, true, true);
      key := 0;
      Shift := [];
    end
  else if (key = 13) then
    begin
      if not((Sender as TwinControl) is TCustomComboBox) then
        begin
          // key := vk_tab;
          // inherited KeyDown(key, Shift);
          key := 0;
          Shift := [];
        end
      else
        begin
          inherited KeyDown(key, Shift); // ACRESCENTEI
          key := 0;
          Shift := [];
        end;
      if UltimoAtivo(CurControl) = true then
        begin

          if (CurControl is TDBEdit) then
            if (CurControl as TDBEdit).modified then
            begin
              if ((CurControl as TDBEdit).Field.DataType = ftBCD) and
                  ((CurControl as TDBEdit).EditText = '') then
                  (CurControl as TDBEdit).Field.value := 0
              else
              (CurControl as TDBEdit).Field.value :=
                (CurControl as TDBEdit).EditText;
            end;
          if (CurControl is TDbComboBox) then
          begin
               SelectNext(CurControl,True,false);
               SelectNext(CurControl,false,false);
          end;
          if (Ds <> nil) then
            begin
              if (Ds.DataSet.state in [dsInsert, dsEdit]) and
                (Ds.DataSet.modified = true) then
                begin
                  (Owner as TArmeEdicao).PegAnteriores;
                  try

                    if (Ds.DataSet.state in [dsInsert]) then
                      inclui := true
                    else
                      inclui := false;
                    Ds.DataSet.Post;
                    if inclui then
                      begin
                        bMark := Ds.DataSet.GetBookMark;
                        Ds.DataSet.Next;
                        if Ds.DataSet.Eof then
                          // if not Assigned(Ds.DataSet.OnNewRecord) then
                          // begin
                          Ds.DataSet.append;

                      end;
                    if Assigned(FOnAposConfirme) then
                      FOnAposConfirme((self.Owner as TArmeEdicao).EPanel);
                    if ((self.Owner as TArmeEdicao).EPanel.Combo_Estilo = 'C')
                    then
                      begin
                        if ((self.Owner as TArmeEdicao).EPanel.ControlCount > 0)
                          and ((self.Owner as TArmeEdicao).EPanel.Controls[0]
                          is TPanel) then
                          resetacombos((self.Owner as TArmeEdicao)
                            .EPanel.Controls[0] as TPanel);
                      end;
                  finally
                    if CurControl <> nil then
                      CurControl.SetFocus;
                    key := 0;
                  end;
                end
              else
                begin
                  if (Ds.DataSet.modified = false) then
                    key := vk_escape;
                end;
            end;
        end;
      SelectNext(CurControl, true, true);

    end
    // (Sender as TwinControl) is TDBEdit and
  else if ((key = vk_up)) then
    begin
      FindNextControl(CurControl, false, true, false);
      if CurControl <> nil then
        CurControl.SetFocus;
      key := 0;
      Shift := [];
    end
    // (Sender as TwinControl) is TDBEdit and
  else if (key = vk_escape) then
    begin
      inherited KeyDown(key, Shift);
      if (RetornoWin <> nil) then
        begin
          if (RetornoWin.canFocus) then
            RetornoWin.SetFocus
          else
            begin
              CurControl := RetornoWin.Parent;
              while (CurControl <> nil) do
                begin
                  if (CurControl.canFocus) then
                    begin
                      CurControl.SetFocus;
                      break;
                    end
                  else
                    CurControl := CurControl.Parent;
                end;
            end;

        end
      else if ((Owner) as TwinControl is TArmeEdicao) and
        ((self.Owner as TArmeEdicao).DBGrid <> nil) then
        begin
          if (self.Owner as TArmeEdicao).DBGrid.canFocus then
            begin
              (self.Owner as TArmeEdicao).DBGrid.SetFocus;
            end
          else if ((self.Owner as TArmeEdicao).DBGrid.Parent as TwinControl) is TTabSheet
          then
            begin
              with (self.Owner as TArmeEdicao).DBGrid.Parent as TTabSheet do
                begin
                  PageControl.ActivePageIndex := TabIndex;
                end;
              if (self.Owner as TArmeEdicao).DBGrid.canFocus then
                (self.Owner as TArmeEdicao).DBGrid.SetFocus
            end;

        end;
      exit;
    end
  else if (key = 34) then // pg_down
    begin
      key := 0;
      Shift := [];
      if (Ds <> nil) and (Ds.DataSet <> nil) and (Ds.DataSet.RecordCount > 0)
      then
        begin
          (Owner as TArmeEdicao).PegAnteriores;
          // coloquei esta rotina

          if not Ds.DataSet.Eof then
            begin

              Ds.DataSet.Next;
              if CurControl <> nil then
                CurControl.SetFocus;

            end
          else
            begin
              Ds.DataSet.append;
              if CurControl <> nil then
                CurControl.SetFocus;

            end;

        end;
    end
  else if (key = 33) then // pg_up
    begin
      if (Ds <> nil) and (Ds.DataSet <> nil) and (Ds.DataSet.RecordCount > 0)
      then
        begin
          (self.Owner as TArmeEdicao).PegAnteriores;
          if not Ds.DataSet.Bof then
            try
              Ds.DataSet.Prior;
            except
              Ds.DataSet.First;
            end;
        end;
      key := 0;
      Shift := [];
    end
  else if (key = 113) then // and  (GetKeyState(vk_shift) < 0)  then // tecla F2
    begin
      (self.Owner as TArmeEdicao).AtiveString(Sender as TwinControl)
    end;

  inherited KeyDown(key, Shift);
end;

procedure GComboKeyDown(Sender: TObject; var key: Word; Shift: TShiftState);

var
  // DS : TDataSource;
  inclui: boolean;
  CurControl: TwinControl;
  bMark: TBookMark;
begin
  // inherited KeyDown(Key, Shift);
  { if Ds = nil then
    begin
    if ((Owner) as TwinControl  is TArmeEdicao) then
    if ((self.Owner as TArmeEdicao).DBGrid <> nil) and ((self.Owner as TArmeEdicao).DBGrid.DataSource <> nil) then
    Ds := (self.Owner as TArmeEdicao).DBGrid.DataSource
    end;

    if (Sender as TwinControl) is TDBComboBox then
    begin
    CurControl := Sender as TDBComboBox;
    if Ds = Nil then
    Ds := (Sender as TDBComboBox).Field.DataSet.DataSource;
    end;
    if (Sender as TwinControl) is TCustomComboBox then
    with Sender  as TCustomComboBox do
    if DroppedDown then
    begin
    inherited KeyDown(Key, Shift);
    exit;
    end
    else
    DroppedDown;

    if  ((key = vk_tab) or ((key = vk_down) and  not (ssAlt in Shift))) then
    begin
    SelectNext(curControl,true,true);
    key := 0;
    shift := [];
    end
    else if (key = 13) then
    begin
    key := 0;
    shift := [];
    if  UltimoAtivo(CurControl) = true then
    begin
    if (Ds <> nil) then
    begin
    if (Ds.DataSet.State in [dsInsert,dsEdit])
    and (Ds.DataSet.Modified = true) then
    begin
    (Owner as TArmeEdicao).PegAnteriores;
    try

    if (Ds.DataSet.State in [dsInsert]) then
    inclui := true
    else
    inclui := false;


    DS.DataSet.Post;

    if inclui then
    begin
    bMark := ds.DataSet.GetBookMark;
    ds.DataSet.Next;
    if ds.DataSet.Eof then
    if not assigned(ds.DataSet.OnNewRecord)  then
    DS.DataSet.append
    else
    begin
    ds.DataSet.GotoBookmark(bMark);
    ds.DataSet.FreeBookMark(bMark);
    end
    else
    begin
    ds.DataSet.GotoBookmark(bMark);
    ds.DataSet.FreeBookMark(bMark);
    end;
    end;
    finally
    key := 0;
    end;
    end
    else
    begin
    if (Ds.DataSet.Modified = false) then
    key := vk_escape;
    end;
    end;
    end;
    SelectNext(curControl,true,true);

    end
    //(Sender as TwinControl) is TDBEdit and
    else if ( (key = vk_up)) then
    begin
    FindNextControl(curControl,false,true,false);
    if CurControl <> nil then
    CurControl.SetFocus;
    key := 0;
    shift := [];
    end
    //(Sender as TwinControl) is TDBEdit and
    else if (key = vk_escape) then
    begin
    inherited KeyDown(Key, Shift);
    if (RetornoWin <> nil) then
    begin
    if (RetornoWin.CanFocus) then RetornoWin.SetFocus
    else
    begin
    curControl := RetornoWin.Parent;
    while (CurControl <> nil) do
    begin
    if (CurControl.CanFocus) then
    begin
    CurControl.SetFocus;
    break;
    end
    else
    curControl := CurControl.Parent;
    end;
    end;

    end
    else
    if ((Owner) as TwinControl  is TArmeEdicao) and
    ((self.Owner as TArmeEdicao).DBGrid <> nil)    then
    begin
    if (self.Owner as TArmeEdicao).DBGrid.CanFocus then
    begin
    (self.Owner as TArmeEdicao).DBGrid.SetFocus;
    end
    else if ((self.Owner as TArmeEdicao).DBGrid.Parent as TwinControl) is TTabSheet then
    begin
    with (self.Owner as TArmeEdicao).DBGrid.Parent as TTabSheet do
    begin
    PageControl.ActivePageIndex := TabIndex;
    end;
    if (self.Owner as TArmeEdicao).DBGrid.CanFocus then (self.Owner as TArmeEdicao).DBGrid.SetFocus
    end;

    end;
    exit;
    end
    else if (key = 34) then  //pg_down
    begin
    key := 0;
    shift := [];
    if (Ds <> nil) and (Ds.DataSet <> nil) and not(Ds.DataSet.Bof and Ds.DataSet.Eof) then
    begin  //if not DS.DataSet.Eof then
    (Owner as TArmeEdicao).PegAnteriores;
    if not ds.DataSet.Eof then
    DS.DataSet.Next
    else
    DS.DataSet.Append;
    end;
    end
    else if (key = 33) then  //pg_up
    begin
    if (Ds <> nil) and (Ds.DataSet <> nil) and not(Ds.DataSet.Bof and Ds.DataSet.Eof) then
    begin
    (self.Owner as TArmeEdicao).PegAnteriores;
    if not DS.DataSet.Bof then
    try
    DS.DataSet.Prior;
    except
    DS.DataSet.First;
    end;
    end;
    key := 0;
    shift := [];
    end
    else if (key = 113) then         //and  (GetKeyState(vk_shift) < 0)  then // tecla F2
    begin
    (Self.Owner as TArmeEdicao).AtiveString(Sender as TWinControl)
    end;


  }

end;

procedure TEditPanel.GEscKeyDown(Sender: TObject; var key: Word;
  Shift: TShiftState);
var
  // DS : TDataSource;
  CurControl: TwinControl;
begin
  CurControl := Sender as TwinControl;
  if ((key = vk_tab) or ((key = vk_down) and not(ssAlt in Shift))) then
    begin
      SelectNext(CurControl, true, true);
      key := 0;
      Shift := [];
    end
  else if (key = 13) then
    begin
      if (key = 13) and UltimoAtivo(CurControl) = true then
        SelectNext(CurControl, true, true);
      key := 0;
      Shift := [];
    end
    // (Sender as TwinControl) is TDBEdit and
  else if ((key = vk_up)) then
    begin
      FindNextControl(CurControl, false, true, false);
      if CurControl <> nil then
        CurControl.SetFocus;
      key := 0;
      Shift := [];
    end
    // (Sender as TwinControl) is TDBEdit and
  else if (key = vk_escape) then
    begin
      if (RetornoWin <> nil) then
        if (RetornoWin.canFocus) then
          RetornoWin.SetFocus
        else
          begin
            CurControl := RetornoWin.Parent;
            while (CurControl <> nil) do
              begin
                if (CurControl.canFocus) then
                  begin
                    CurControl.SetFocus;
                    break;
                  end
                else
                  CurControl := CurControl.Parent;
              end;
          end;

    end
  else if (key = 34) then // pg_down
    begin

    end
  else if (key = 33) then // pg_up
    begin

    end
  else if (key = 113) then // and  (GetKeyState(vk_shift) < 0)  then // tecla F2
    begin
      (Owner as TArmeEdicao).AtiveString(Sender as TwinControl)
    end;

  inherited KeyDown(key, Shift);
end;

Function TEditPanel.UltimoAtivo(const CurControl: TwinControl): boolean;
var
  i, StartIndex: Integer;
  List: TList;
begin
  result := true;
  List := TList.Create;
  try
    CurControl.Parent.GetTabOrderList(List);
    if List.Count > 0 then
      begin
        StartIndex := List.IndexOf(CurControl);
        if StartIndex = -1 then
          StartIndex := 0;
        i := StartIndex;
        repeat
          begin
            INC(i);
            if i = List.Count then
              exit;
          end;

          if (TwinControl(List[i]).tabstop) and (TwinControl(List[i]).canFocus)
          then // and          (not CheckParent or (CurControl.Parent = Self)) then
            result := false;
        until (result = false) or (i = StartIndex);
      end;
  finally
    List.Destroy;
  end;
end;

{ procedure Register;
  begin
  RegisterComponents('Papo', [TArmeEdicao]);
  end; }

procedure TEditPanel.resetacombos(opanel: TPanel);
var
  i: Integer;
begin
  with opanel do
    begin
      for i := 0 to opanel.ControlCount - 1 do

        if (Controls[i] is TwinControl) then
          begin
            if (Controls[i] as TwinControl) is TDBComboBox then
              begin
                with Controls[i] as TDBComboBox do
                  begin
                    // i := ItemIndex;
                    ItemIndex := -1;
                  end;
              end;

          end;
    end;

end;

procedure TArmeEdicao.ponhadbgrid(odbgrid: TDBGrid);
var
  Ds: TDataSource;
  ofield: TBCDField;
  bookmark: TBytes;
begin
  if (odbgrid = nil) then
    exit;
  FDBGrid := odbgrid;
  if (odbgrid.DataSource = nil) then
    exit;
  Ds := odbgrid.DataSource;
  { if  (DS.DataSet.Fields.FindField('ID') <> nil) then exit;
    bookmark := nil;
    if (DS.DataSet.Active) then
    begin
    bookmark := DS.DataSet.GetBookmark;
    DS.DataSet.Active := false;
    end;
    ofield := TBCDField.Create(DS.DataSet);
    ofield.FieldName := 'ID';
    ofield.DataSet :=DS.DataSet;

    if (bookmark <> nil) then
    begin
    DS.DataSet.Active := true;
    DS.DataSet.GotoBookmark(bookmark);

    end; }
  // end;

end;

end.

{
  SOBRE LOCKS
  Return a list of locks acquired on a specific table.

  This example uses the following input:

  fDbiOpenLockList(Table1, LockList);

  The procedure is: }
