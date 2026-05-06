unit funcoes_check;

interface

uses
  Windows, Graphics, Forms, Buttons, ExtCtrls, Messages, SysUtils, Classes,
  Controls, stdctrls, Checklst, comctrls, mask,
   funcoes_conversao,  criteriaClass, funcoesfiltro, DB,
  funcoes_class,funcoes_server,formdlg;
                      //
type

  arrayTFilter = array of TFilter;

  TCheckListBox1 = class(TCheckListBox)
    private
    protected
      procedure KeyDown(var key: Word; Shift: TShiftState); override;
      procedure MouseDown(Button: TMouseButton; Shift: TShiftState;
        X, Y: Integer); override;
      function Peg_Dado: Boolean;
      procedure PonhaDefault;
    public
      constructor Create(AOwner: TComponent); override;
      destructor Destroy; override;
    published
  end;

  TTabSheet1 = class(TTabSheet)
    private
      Teste: TStringLinhas1; // TPTList; (origem testeclasse
      Solucao: TStringLinhas1; // TPTArgList; (origem filtro4
      oList: TCheckListBox1;
    protected
      function GetVariavel(index1, index2: Integer): string;
      procedure SetVariavel(index1, index2: Integer; campo: string);
      function GetOEdite(index1, index2: Integer): TWinControl;
      procedure SetoEdite(index1, index2: Integer; campo: TWinControl);

      function GetoListCheck(index: Integer): Boolean;
      Function GetCampo(index1: Integer): string;
      Function GetCabecalho(index1: Integer): string;
      Function GetFuncao(index1: Integer): pointer;
      Function GetCount: Integer;
    public
      Modificado: Boolean;
      constructor Create(AOwner: TComponent); override;
      destructor Destroy; override;
      property Variavel[index1, index2: Integer]: String read GetVariavel
        write SetVariavel;
      property oEdite[index1, index2: Integer]: TWinControl read GetOEdite
        write SetoEdite;
      property Checked[Index: Integer]: Boolean read GetoListCheck;
      property campo[Index: Integer]: string read GetCampo;
      property Cabecalho[Index: Integer]: string read GetCabecalho;
      property Funcao[Index: Integer]: pointer read GetFuncao;

      property NumLinhas: Integer read GetCount;
  end;

  TPesquisa = class(TPageControl)
    private
      FOnExit: TNotifyEvent;

      procedure CrieCheckList;
      procedure AjusteAltura;
      procedure TransfValores(direcao: Integer);
      procedure PageControl1Change(Sender: TObject);
      function GetPagina(tnome: string): TTabSheet1;
      function GetCriterio(tnome: string): TCriterio;

    public
      Linhas: TStringLinhas1;

      Linguagem: String;

      constructor Create(AOwner: TComponent); override;
      destructor Destroy; override;

      Procedure NovaPagina; overload;
      Procedure NovaPagina(tnome: string); overload;
      Procedure LimpaPaginas;
      property Pagina[tnome: string]: TTabSheet1 read GetPagina;
      property Criterio[tnome: string]: TCriterio read GetCriterio;

    published
      property OnExit: TNotifyEvent read FOnExit write FOnExit;

  end;

  // ffuncao_Filtro = function(Pagina_Pesq:TTabSheet1; linha : integer):string;

  ffuncao_Filtro = function(Pagina_Pesq: TTabSheet1; linha: Integer;
    tipo: string = ''): TList;

function TextoResposta(obj: TWinControl): string;
procedure PosicioneControle(obj: TWinControl; tcampo: string);

function GetAveCharSize(Canvas: TCanvas): TPoint;

// funcoes auxiliares
function TesteIgualdade(tsubvalor, tcampo: string): TList;
function TesteCondicao(tsubvalor, tcampo: string): TList;

function AdoCompareValor(Pagina_Pesq: TTabSheet1; linha: Integer): TList;
function fPassa_Contab_Fin(Pagina_Pesq: TTabSheet1; linha: Integer): TList;
function fPassa_Aprop_Fin(Pagina_Pesq: TTabSheet1; linha: Integer): TList;
function ExameTransf_Fin(Pagina_Pesq: TTabSheet1; linha: Integer): TList;

function CompareTipoMov(Pagina_Pesq: TTabSheet1; linha: Integer): TList;
function CompareModelo(Pagina_Pesq: TTabSheet1; linha: Integer): TList;

function CompareComboBox(Pagina_Pesq: TTabSheet1; linha: Integer): TList;

function ComparePeriodoDemi(Pagina_Pesq: TTabSheet1; linha: Integer;
  Linguagem: string): TList;
function CompareDescClassMat(Pagina_Pesq: TTabSheet1; linha: Integer): TList;

function ComparePeriodoLote(Pagina_Pesq: TTabSheet1; linha: Integer;Linguagem: string): TList;
function CondicaoValida(tsubvalor, tvalor: string): Boolean;

function CompareIgualdade(Pagina_Pesq: TTabSheet1; linha: Integer): TList;

implementation

{ constructor TStringLinhas1.Create;
  begin
  inherited create;

  end; }

constructor TCheckListBox1.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  self.TabOrder := 0;
end;

destructor TCheckListBox1.Destroy;
begin
  inherited Destroy;
end;

function Empty(buffer: string): Boolean;
begin
  result := false;
  if trim(buffer) = '' then
    result := true
  else if buffer = '  /  /  ' then
    result := true;
end;

procedure TCheckListBox1.KeyDown(var key: Word; Shift: TShiftState);
begin
  if ((key = 13) or (char(key) = ' ')) then
    begin
      if (ItemIndex > -1) then
        Peg_Dado;
      key := 0
    end;
  inherited KeyDown(key, Shift);
end;

procedure TCheckListBox1.MouseDown(Button: TMouseButton; Shift: TShiftState;
  X, Y: Integer);
begin
  inherited;
  if ItemIndex <> -1 then
    begin
      if Checked[ItemIndex] then
        Peg_Dado
      else
        PonhaDefault;

    end;
end;

procedure TCheckListBox1.PonhaDefault;
var
  j: Integer;
  selecao: Boolean;
begin
  selecao := false;
  with TPesquisa(self.Parent.Parent) do
    begin
      for j := 0 to 2 do
        if TTabSheet1(ActivePage).Teste.oEdite[ItemIndex, j] <> nil then
          begin
            if TControl(TTabSheet1(ActivePage).Teste.oEdite[ItemIndex, j]) is TWinControl
            then
              begin
                PosicioneControle
                  (TWinControl(TTabSheet1(ActivePage).Teste.oEdite[ItemIndex, j]
                  ), TTabSheet1(ActivePage).Teste.VDado[ItemIndex, j]);
                if not Empty(TTabSheet1(ActivePage).Teste.VDado[ItemIndex, j])
                then
                  selecao := true
                else
                  TWinControl(TTabSheet1(ActivePage).Teste.oEdite[ItemIndex, j])
                    .visible := false;
              end;
          end;
    end;
  Checked[ItemIndex] := selecao;

  if Assigned((self.Parent.Parent as TPesquisa).FOnExit) then
    (self.Parent.Parent as TPesquisa).FOnExit(self.Parent.Parent as TPesquisa);

end;

Function TCheckListBox1.Peg_Dado: Boolean;

var
  i, j, ttaborder: Integer;
  Form: TFormDlgForm;
  DialogUnits: TPoint;
  old_left: array [0 .. 2] of Integer;
  old_top: array [0 .. 2] of Integer;
  col: Integer;
  selecao: Boolean;
  Inicio: TPoint;
  altura, tamanho, tamanhomax: Integer;
  Inicio_Linha: TRect;
  inicio_check, left_check: Integer;
  tparent: TWinControl;
  esquerda, cima: Integer;
begin
  result := false;
  selecao := false;

  Inicio_Linha := ItemRect(ItemIndex);

  inicio_check := top + Inicio_Linha.top;
  left_check := left + Inicio_Linha.left +
    (Inicio_Linha.Right - Inicio_Linha.left) + 6;

  altura := Inicio_Linha.Bottom - Inicio_Linha.top + 1;

  left_check := left_check + 6;

  Inicio := self.Parent.ClientOrigin; // o parent é tabshet

  // y é top e x é left

  cima := Inicio.Y + inicio_check;
  // inicio_check; // + inicio_check + Inicio_linha.Top;
  esquerda := Inicio.X + left_check; // left_check; //  + inicio_linha.left +

  Inicio_Linha := self.Parent.ClientRect;
  tamanhomax := Inicio_Linha.Right - left_check - 6;

  tamanho := 0;
  altura := 0;

  with TPesquisa(self.Parent.Parent) do
    begin

      for j := 0 to 2 do
        if TTabSheet1(ActivePage).Teste.oEdite[ItemIndex, j] <> nil then
          begin
            result := true;
            if ItemIndex = (TTabSheet1(ActivePage).Teste.count - 1) then
              TComboBox(TTabSheet1(ActivePage).Teste.oEdite[ItemIndex, j])
                .ItemIndex := 0;

            if TControl(TTabSheet1(ActivePage).Teste.oEdite[ItemIndex, j]) is TWinControl
            then
              begin
                tparent := Parent;
                altura := TWinControl(TTabSheet1(ActivePage).Teste.oEdite
                  [ItemIndex, j]).Height;
                tamanho := tamanho +
                  TWinControl(TTabSheet1(ActivePage).Teste.oEdite[ItemIndex, j])
                  .width + 2 * 6;
              end;
          end;

      if result = false then
        exit;

      Form := TFormDlgForm.Create(Application);
      with Form do
        try
          begin
            // parent := self.Parent.Parent.Parent;

            Align := alnone;
            Canvas.Font := self.Canvas.Font;
            DialogUnits := GetAveCharSize(Canvas);
            BorderStyle := bsNone;

            // Tamanho da área cliente do Form
            // width := tamanho;
            if tamanhomax < tamanho then
              ClientWidth := tamanhomax
            else
              ClientWidth := tamanho; // tamanho + MulDiv(2, DialogUnits.X, 4);
            ClientHeight := altura + MulDiv(1, DialogUnits.Y, 8);
            // ClientHeight := altura;
            left := esquerda; // esquerda+left_check; // inicio.Y;
            top := cima;
            // cima+inicio_check; //inicio.X + inicio_linha.top + inicio_check;

            col := MulDiv(0, DialogUnits.X, 4); // posicao esquer da inicial
            ttaborder := 0;
            for j := 0 to 2 do
              if TTabSheet1(ActivePage).Teste.oEdite[ItemIndex, j] <> nil then
                begin
                  with TWinControl(TTabSheet1(ActivePage).Teste.oEdite
                    [ItemIndex, j]) do
                    begin
                      enabled := true;
                      visible := true;
                      Parent := Form;
                      TabOrder := ttaborder;
                      tabstop := true;
                      left := col;
                      top := MulDiv(0, DialogUnits.Y, 8);
                      col := col + width + 3 * 6;
                      // MulDiv(6, DialogUnits.X, 4);
                      inc(ttaborder, 1);
                    end;
                end;

            if ShowModal = mrOk then
              result := true
            else
              result := false;
          end
        finally

          for j := 0 to 2 do
            if TTabSheet1(ActivePage).Teste.oEdite[ItemIndex, j] <> nil then
              begin
                if TControl(TTabSheet1(ActivePage).Teste.oEdite[ItemIndex, j])
                  is TWinControl then
                  begin
                    with TWinControl(TTabSheet1(ActivePage).Teste.oEdite
                      [ItemIndex, j]) do
                      begin
                        Parent := self.Parent;
                        visible := false;
                      end;
                  end;
              end;
          Form.Free;
        end;

      if (result = true) then
        begin
          // Limpeza dos Filtros
          if (ItemIndex = (TTabSheet1(ActivePage).Teste.count - 1)) then
            begin
              if TComboBox(TTabSheet1(ActivePage).Teste.oEdite[ItemIndex, 0])
                .ItemIndex = 0 then
                begin
                  for i := 0 to (TTabSheet1(ActivePage).Teste.count - 2) do
                    begin
                      ItemIndex := i;
                      PonhaDefault;
                      for j := 0 to 2 do
                        if TTabSheet1(ActivePage).Teste.oEdite[ItemIndex, j] <> nil
                        then
                          with TWinControl(TTabSheet1(ActivePage).Teste.oEdite
                            [ItemIndex, j]) do
                            begin
                              enabled := false;
                              if self.Checked[ItemIndex] then
                                visible := true
                              else
                                visible := false;
                              refresh;

                            end;
                    end;
                  ItemIndex := (TTabSheet1(ActivePage).Teste.count - 1);

                end;
            end
          else
            begin
              // se confirmar
              for j := 0 to 2 do
                if (TTabSheet1(ActivePage).Teste.oEdite[ItemIndex, j] <> nil)
                  and (TControl(TTabSheet1(ActivePage).Teste.oEdite[ItemIndex,
                  j]) is TWinControl) then
                  begin
                    if TTabSheet1(ActivePage).Teste.Dado[ItemIndex, j] <>
                      TextoResposta(TTabSheet1(ActivePage).Teste.oEdite
                      [ItemIndex, j]) then
                      begin
                        TTabSheet1(ActivePage).Modificado := true;
                        TTabSheet1(ActivePage).Teste.Dado[ItemIndex, j] :=
                          TextoResposta(TTabSheet1(ActivePage).Teste.oEdite
                          [ItemIndex, j]);
                      end;
                    if not Empty(TTabSheet1(ActivePage).Teste.Dado[ItemIndex, j])
                    then
                      selecao := true;

                  end;

            end;
        end
      else
        begin
          // se  Não confirmar
          for j := 0 to 2 do
            if (TTabSheet1(ActivePage).Teste.oEdite[ItemIndex, j] <> nil) and
              (TControl(TTabSheet1(ActivePage).Teste.oEdite[ItemIndex, j])
              is TWinControl) then
              begin
                TTabSheet1(ActivePage).Modificado := false;
                PosicioneControle
                  (TWinControl(TTabSheet1(ActivePage).Teste.oEdite[ItemIndex, j]
                  ), TTabSheet1(ActivePage).Teste.Dado[ItemIndex, j]);
                if not Empty(TTabSheet1(ActivePage).Teste.Dado[ItemIndex, j])
                then
                  selecao := true;
              end;
        end;

      self.Checked[ItemIndex] := selecao;
      if (selecao = true) then
        begin
          col := left_check; // MulDiv(0, DialogUnits.X, 4);
          for j := 0 to 2 do
            if TTabSheet1(ActivePage).Teste.oEdite[ItemIndex, j] <> nil then
              with TWinControl(TTabSheet1(ActivePage).Teste.oEdite
                [ItemIndex, j]) do
                begin
                  enabled := false;
                  visible := true;
                  left := col;
                  top := inicio_check; // MulDiv(0, DialogUnits.Y, 8) + cima;
                  col := col + width + MulDiv(2, DialogUnits.X, 4);
                  show;
                end;
        end;
      if Assigned((self.Parent.Parent as TPesquisa).FOnExit) then
        (self.Parent.Parent as TPesquisa)
          .FOnExit(self.Parent.Parent as TPesquisa);
    end;
end;

function TextoResposta(obj: TWinControl): string;
begin
  result := '';
  if obj.classtype = TMaskEdit then
    begin
      with obj as TMaskEdit do
        result := text;
      exit;
    end;
  if obj is TCustomEdit then
    begin
      with obj as TCustomEdit do
        result := text;
      exit;
    end;

  if obj is TCustomComBoBox then
    begin
      with obj as TCustomComBoBox do
        begin
          if ItemIndex > -1 then
            result := Items[ItemIndex]
          else
            result := '';
        end;
      exit;
    end;
  if obj is TCustomListBox then
    begin
      with obj as TCustomListBox do
        begin
          if ItemIndex > -1 then
            result := Items[ItemIndex]
          else
            result := '';
        end;
      exit;
    end;

end;

procedure PosicioneControle(obj: TWinControl; tcampo: string);
begin
  if obj is TCustomEdit then
    begin
      with obj as TCustomEdit do
        text := tcampo;
      exit;
    end;

  if obj.classtype = TMaskEdit then
    begin
      with obj as TMaskEdit do
        text := tcampo;
      exit;
    end;

  if obj is TCustomComBoBox then
    begin
      with obj as TCustomComBoBox do
        begin
          ItemIndex := Items.Indexof(tcampo);

        end;
      exit;
    end;
  if obj is TCustomListBox then
    begin
      with obj as TCustomListBox do
        begin
          ItemIndex := Items.Indexof(tcampo);
        end;
      exit;
    end;

end;

constructor TTabSheet1.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  self.TabOrder := 0;
  Teste := TStringLinhas1.Create;
  Solucao := TStringLinhas1.Create; // TPTArgList.Create;
  oList := TCheckListBox1.Create(self);
  oList.Parent := self;
end;

destructor TTabSheet1.Destroy;
begin
  Teste.Free;
  oList.Free;
  Solucao.Free;
  inherited Destroy;
end;

Function TTabSheet1.GetVariavel(index1, index2: Integer): string;
begin
  result := Teste.Dado[index1, index2];
end;

Procedure TTabSheet1.SetVariavel(index1, index2: Integer; campo: string);
begin
  Teste.Dado[index1, index2] := campo;
end;

Function TTabSheet1.GetOEdite(index1, index2: Integer): TWinControl;
begin
  result := Teste.oEdite[index1, index2];
end;

Procedure TTabSheet1.SetoEdite(index1, index2: Integer; campo: TWinControl);
begin
  Teste.oEdite[index1, index2] := campo;
end;

function TTabSheet1.GetoListCheck(index: Integer): Boolean;
begin
  result := oList.Checked[index];
end;

Function TTabSheet1.GetCampo(index1: Integer): string;
begin
  result := Teste[index1];
end;

Function TTabSheet1.GetCabecalho(index1: Integer): string;
begin
  result := Teste.Cabecalho[index1, 0];
end;

Function TTabSheet1.GetFuncao(index1: Integer): pointer;
begin
  result := Teste.Funcao[index1, 0];
end;

Function TTabSheet1.GetCount: Integer;
begin
  result := Teste.count - 1;
end;

constructor TPesquisa.Create(AOwner: TComponent);
var
  i, j: Integer;
begin
  // Linguagem := ''; // a linguagem default.... (vfp) pesquisa sql
  // 'F' -> filter do adodataset...
  inherited Create(AOwner);
  Linhas := TStringLinhas1.Create;
  onChange := PageControl1Change;
end;

destructor TPesquisa.Destroy;
begin
  Linhas.Free;
  // Arg.Free;
  inherited Destroy;
end;

procedure TPesquisa.PageControl1Change(Sender: TObject);
var
  i, j: Integer;
begin
  with TTabSheet1(ActivePage) do
    begin
      for i := 0 to Teste.count - 1 do
        begin
          for j := 0 to 2 do
            begin
              if Teste.oEdite[i, j] <> nil then
                begin
                  TControl(Teste.oEdite[i, j]).Parent := TTabSheet1(ActivePage);
                  if TControl(Teste.oEdite[i, j]) is TWinControl then
                    PosicioneControle(TWinControl(Teste.oEdite[i, j]),
                      TTabSheet1(ActivePage).Teste.Dado[i, j]);
                end;
            end;
        end;
    end;
end;

function TPesquisa.GetPagina(tnome: string): TTabSheet1;
var
  i: Integer;
begin
  result := nil;
  for i := 0 to PageCount - 1 do
    if uppercase(tnome) = uppercase(Pages[i].Name) then
      result := TTabSheet1(Pages[i]);

end;

procedure TPesquisa.LimpaPaginas;
var
  i: Integer;
begin

  i := 0;
  while PageCount > 0 do
    begin
      TTabSheet1(Pages[i]).Destroy;
    end;
  Linhas.Clear;

end;

procedure TPesquisa.NovaPagina(tnome: String);
begin
  NovaPagina;
  ActivePage.Name := tnome;
end;

procedure TPesquisa.NovaPagina;
var
  i, index: Integer;
  oTab: TTabSheet1;
begin

  oTab := TTabSheet1.Create(self.Parent);
  oTab.PageControl := self;
  oTab.Parent := self;
  /// otab.name := Nome;
  // otab.caption := Nome;
  ActivePage := oTab;
  CrieCheckList;
end;

procedure TPesquisa.CrieCheckList;
var
  i, j: Integer;
  tamlinha: Integer;
  DialogUnits: TPoint;
begin
  with TTabSheet1(ActivePage) do
    begin
      Modificado := false;
      Teste.Clear; // limpa
      oList.Clear;
      oList.Parent := TTabSheet1(ActivePage);
      oList.left := 8;
      oList.top := 12;
      oList.width := 120;
      oList.Style := lbOwnerDrawFixed;
      oList.ItemHeight := 22;
      oList.IntegralHeight := true;
      oList.TabOrder := 0;
      // Passa Todas as Informações da Linha para o Teste
      for i := 0 to Linhas.count - 1 do
        begin
          Teste.Add(Linhas[i]);
          for j := 0 to 2 do
            begin
              Teste.Cabecalho[i, 0] := Linhas.Cabecalho[i, 0];
              Teste.oEdite[i, j] := Linhas.oEdite[i, j];
              Teste.Dado[i, j] := Linhas.Dado[i, j];
              Teste.VDado[i, j] := Linhas.VDado[i, j];
              Teste.Funcao[i, j] := Linhas.Funcao[i, j];
            end;
        end;
      i := Teste.Add('');
      // veficar se os objetos criados precisam dar o free, mesmo depois da cestruicao do Parent
      Teste.oEdite[i, 0] := TComboBox.Create(self);
      TComboBox(Teste.oEdite[i, 0]).Parent := self;
      TComboBox(Teste.oEdite[i, 0]).Items.Add('Limpa Filtro');
      TComboBox(Teste.oEdite[i, 0]).Items.Add('Retorne     ');
      // TComboBox(Teste.OEdite[index,0]).Top := (TControl(Teste.OEdite[index-1,0]).Top) + (TControl(Teste.OEdite[index-1,0]).Height) + 5;
      // TComboBox(Teste.OEdite[index,0]).Left := TControl(Teste.OEdite[index-1,0]).Left;
      TComboBox(Teste.oEdite[i, 0]).Style := csDropDownList;
      TComboBox(Teste.oEdite[i, 0]).selstart := 0;
      TComboBox(Teste.oEdite[i, 0]).hide;

      Teste.VDado[i, 0] := '';
      Teste.Dado[i, 0] := '';

      Teste.Cabecalho[i, 0] := 'Funcoes Filtro:';

      tamlinha := 0;
      for i := 0 to Teste.count - 1 do
        begin
          if length(Teste.Cabecalho[i, 0]) > tamlinha then
            tamlinha := length(Teste.Cabecalho[i, 0]);
          oList.Items.Add(Teste.Cabecalho[i, 0]);
          for j := 0 to 2 do
            begin
              // Alinhou
              if Teste.oEdite[i, j] <> nil then
                begin
                  TWinControl(Teste.oEdite[i, j]).visible := false;
                end;
            end;
        end;
      DialogUnits := GetAveCharSize(Canvas);
      oList.width := (tamlinha + 4) * DialogUnits.X;
      AjusteAltura;
      TransfValores(0); // 1- pega do geral para  o tabsheet,
    end;
end;

procedure TPesquisa.AjusteAltura;
var
  i, j: Integer;
begin
  with TTabSheet1(ActivePage) do
    begin
      with oList do
        begin
          if Items.count > 0 then
            begin
              Height := ((Items.count + 1) * ItemHeight);
              for i := 0 to Items.count - 1 do
                for j := 0 to 2 do
                  if not Empty(Teste.Dado[i, j]) then
                    Checked[i] := true;
            end;
        end;
    end;
end;

procedure TPesquisa.TransfValores(direcao: Integer);
var
  i, j: Integer;
begin
  with TTabSheet1(ActivePage) do
    begin
      with oList do
        begin
          if Items.count > 0 then
            begin
              for i := 0 to Items.count - 1 do
                for j := 0 to 2 do
                  if Teste.oEdite[i, j] <> nil then
                    begin
                      if TControl(Teste.oEdite[i, j]) is TWinControl then
                        begin
                          if direcao > 0 then
                            Teste.Dado[i, j] :=
                              TextoResposta(TWinControl(Teste.oEdite[i, j]))
                          else
                            PosicioneControle(TWinControl(Teste.oEdite[i, j]),
                              Teste.Dado[i, j]);
                        end;
                    end;

            end;
        end;
    end;
end;

function GetAveCharSize(Canvas: TCanvas): TPoint;
var
  i: Integer;
  buffer: array [0 .. 51] of char;
begin
  for i := 0 to 25 do
    buffer[i] := Chr(i + Ord('A'));
  for i := 0 to 25 do
    buffer[i + 26] := Chr(i + Ord('a'));
  GetTextExtentPoint(Canvas.Handle, buffer, 52, TSize(result));
  result.X := result.X div 52;
end;

function TPesquisa.GetCriterio(tnome: string): TCriterio;
var
  ofiltro: TFilter;
  i, j: Integer;
  arrayTFilter: TList;
 // expresoes: array of TFilter;
  CriterioOR: TCriterio;
begin
  result := TCriterio.Create;
  if self.Pagina[tnome] <> nil then
    begin
      with self.Pagina[tnome] do
        begin
          for i := 0 to NumLinhas - 1 do
            begin
              arrayTFilter := nil;
              if Checked[i] and (Variavel[i, 0] <> '') then
                begin
                  if Funcao[i] <> nil then
                    begin
                      if Linguagem <> '' then
                        arrayTFilter := ffuncao_Filtro(Funcao[i])
                          (self.Pagina[tnome], i, Linguagem)
                      else
                        arrayTFilter := ffuncao_Filtro(Funcao[i])
                          (self.Pagina[tnome], i);
                      for j := 0 to arrayTFilter.count - 1 do
                        result.Add(TFilter(arrayTFilter[j]));
                    end
                  else
                    begin
                      // arrayTFilter :=  TesteIgualdade(variavel[i,0],Campo[i]) ;
                      arrayTFilter := TesteCondicao(Variavel[i, 0], campo[i]);
                      if (arrayTFilter <> nil) then
                        begin
                          if (arrayTFilter.count > 1) then
                            begin
                              CriterioOR := TCriterio.Create;
                              for j := 0 to arrayTFilter.count - 1 do
                                CriterioOR.Add
                                  (TFilter(arrayTFilter[j]), ' OR ');
                              result.Add(CriterioOR);
                            end
                          else
                            result.Add(arrayTFilter[0]);
                      end;
                    end;
                end;

            end;
        end;
    end;
end;

function TesteIgualdade(tsubvalor, tcampo: string): TList;
var
  Campos, vetSub: TStrings;
  ind, i: Integer;
  oFilter: TFilter;
begin
  result := TList.Create;
  Campos := TStringList.Create;
  vetSub := TStringList.Create;

  ind := pos('/', tcampo);
  while (ind <> 0) do
    begin
      Campos.Add(copy(tcampo, 1, (ind - 1)));
      delete(tcampo, 1, ind);
      ind := pos('/', tcampo);
    end;
  if tcampo <> '' then
    Campos.Add(tcampo);

  ind := pos('/', tsubvalor);
  while (ind <> 0) do
    begin
      vetSub.Add(copy(tsubvalor, 1, (ind - 1)));
      delete(tsubvalor, 1, ind);
      ind := pos('/', tsubvalor);
    end;
  if tsubvalor <> '' then
    vetSub.Add(tsubvalor);

  for i := 0 to (Campos.count - 1) do
    begin
      for ind := 0 to (vetSub.count - 1) do
        begin
          result.Add(TFilter.Create(Campos[i], ' = ',
            '''' + vetSub[ind] + ''''));
        end;
    end;
end;
//

function TesteCondicao(tsubvalor, tcampo: string): TList;
var
  Campos, vetSub: TStrings;
  ind, i: Integer;
  tcompare: string;
  _NOT: string;
begin
  if tcampo = 'CTAFIN' then
    begin
      tcampo := 'substr(DEBITO,1,2)/substr(CREDITO,1,2)';
    end;
  result := TList.Create;
  Campos := TStringList.Create;
  vetSub := TStringList.Create;

  ind := pos('/', tcampo);
  while (ind <> 0) do
    begin
      Campos.Add(copy(tcampo, 1, (ind - 1)));
      delete(tcampo, 1, ind);
      ind := pos('/', tcampo);
    end;
  if tcampo <> '' then
    Campos.Add(tcampo);

  ind := pos('/', tsubvalor);
  while (ind <> 0) do
    begin
      vetSub.Add(copy(tsubvalor, 1, (ind - 1)));
      delete(tsubvalor, 1, ind);
      ind := pos('/', tsubvalor);
    end;
  if tsubvalor <> '' then
    vetSub.Add(tsubvalor);
  _NOT := '';
  for i := 0 to (Campos.count - 1) do
    begin
      for ind := 0 to (vetSub.count - 1) do
        begin
          tcompare := vetSub[ind];
          if copy(vetSub[ind], 1, 3) = '(-)' then
            begin
              delete(tcompare, 1, 3);
              _NOT := ' NOT LIKE ';
            end
          else
            _NOT := ' LIKE ';
            // Colocado em 2022 setembro 2
          if ((length(trim(tcompare)) > 0) and (Enumerico(copy(tcompare,1,1)) = true))   then
             result.Add(TFilter.Create(Campos[i], _NOT,  ''''+tcompare + '%'''))
          else result.Add(TFilter.Create(Campos[i], _NOT, '''%' + tcompare + '%'''));
        end;
    end;
  vetSub.Free;
  Campos.Free;
end;

// usado no ffiltroestmov
function AdoCompareValor(Pagina_Pesq: TTabSheet1; linha: Integer): TList;
var
  i: Integer;
  tnumero: double;
  ofiltro: TFilter;
  tvalor: string;
  // tigual : string;
begin
  result := TList.Create;
  with Pagina_Pesq do
    begin
      if Variavel[linha, 0] = '' then
        exit;
      if Variavel[linha, 1] = '' then
        exit;
      tnumero := checkstrtofloat(Variavel[linha, 1]);
      // troquevirgulaporponto(variavel[linha,1]);
      tvalor := TroqueVirgulaporPonto(Variavel[linha, 1]);
      // tigual := copy(variavel[linha,0],1,1);
      // if (tigual = '=') then
      // tigual := 'like';
      ofiltro := TFilter.Create(campo[linha], ' ' + copy(Variavel[linha, 0], 1,
        1) + ' ', tvalor);
    end;
  result.Add(ofiltro);
end;

function fPassa_Contab_Fin(Pagina_Pesq: TTabSheet1; linha: Integer): TList;
var
  i, ind: Integer;
  ofiltro: TFilter;
  strReceberFin, strPagarFin: string;
  strReceber, strPagar: string;
  Campos: TStrings;
  tcampo: string;
begin
  result := TList.Create;
  with Pagina_Pesq do
    begin

      if (Variavel[linha, 0] = '') or (Variavel[linha, 0] = '*') then
        exit;

      tcampo := campo[linha];
      Campos := TStringList.Create;
      ind := pos('/', tcampo);
      while (ind <> 0) do
        begin
          Campos.Add(copy(tcampo, 1, (ind - 1)));
          delete(tcampo, 1, ind);
          ind := pos('/', tcampo);
        end;
      if tcampo <> '' then
        Campos.Add(tcampo);

      strReceberFin :=
        ' Exists (select desc2, numconta  from placon where (mov_fin.credito = desc2) and (substr(numconta,6,3)<>''000'')) '
        + ' and (  (substr(mov_fin.Debito,1,2) = ''00'')   or  ( ( LEN(ALLTRIM(mov_fin.debito)) = 2)  and  '
        + ' Exists ( select nbanco,contab  from bancos where ' +
        ' ( mov_fin.debito = IIF( LEN(ALLTRIM(str(bancos.nbanco,2) )  )  =2, str(bancos.nbanco,2)+''                       '', '
        + ' ''0''+str(bancos.nbanco,1)+''                       '') ) ' +
        ' and  (ALLTRIM(CONTAB) <> '''') ) )  ) ';

      strPagarFin :=
        ' Exists (select desc2, numconta  from placon where (mov_fin.debito = desc2) and (substr(numconta,6,3)<>''000'')) '
        + ' and (  (substr(mov_fin.credito,1,2) = ''00'')   or  ( ( LEN(ALLTRIM(mov_fin.credito)) = 2)  and  '
        + ' Exists ( select nbanco,contab  from bancos where ' +
        ' ( mov_fin.credito = IIF( LEN(ALLTRIM(str(bancos.nbanco,2) )  )  =2, str(bancos.nbanco,2)+''                       '', '
        + ' ''0''+str(bancos.nbanco,1)+''                       '') ) ' +
        ' and  (ALLTRIM(CONTAB) <> '''') ) ) ) ';

      if (copy(Variavel[linha, 0], 1, 1) = 'N') then
        begin
          strReceberFin := ' not ( ' + strReceberFin + ' ) ';
          strPagarFin := ' not ( ' + strPagarFin + ' ) ';
        end;

      result.Clear();
      for i := 0 to (Campos.count - 1) do
        begin
          if (uppercase(trim(Campos[i])) = 'DEBITO') then
            result.Add(TFilter.Create(Campos[i], 'strsql_usuario',
              strReceberFin))
          else if (uppercase(trim(Campos[i])) = 'CREDITO') then
            result.Add(TFilter.Create(Campos[i], 'strsql_usuario',
              strPagarFin));
        end;

    end;
end;

function fPassa_Aprop_Fin(Pagina_Pesq: TTabSheet1; linha: Integer): TList;
var
  ostrsql: string;
begin
  result := TList.Create;
  with Pagina_Pesq do
    begin
      if (Variavel[linha, 0] = '') or (copy(Variavel[linha, 0], 1, 1) = '*')
      then
        exit;
      ostrsql := '((outro_id <> 0) and ' +
        '( Exists(select mov_id from ctacentr where (mov_fin.outro_id = ctacentr.mov_id) ) '
        + ' OR Exists(select mov_id from movest where (mov_fin.outro_id = movest.mov_id) )) ) ';
      if copy(Variavel[linha, 0], 1, 1) = 'N' then
        ostrsql := ' not ( ' + ostrsql + ') ';

      result.Add(TFilter.Create('', 'strsql_usuario', ostrsql));
    end;
end;

function ExameTransf_Fin(Pagina_Pesq: TTabSheet1; linha: Integer): TList;
var
  ostrsql: string;
begin
  result := TList.Create;
  with Pagina_Pesq do
    begin
      if Variavel[linha, 0] = '' then
        exit;
      if copy(Variavel[linha, 0], 1, 1) = '*' then
        exit;

      ostrsql :=
        ' ((ALLTRIM(doc) <> ''SIST_RURAL'') AND (ALLTRIM(debito) <> '''') AND EXISTS '
        + '(SELECT desc2 FROM BANCOS WHERE MOV_FIN.debito = desc2) OR ' +
        '(ALLTRIM(doc) <> ''SIST_RURAL'') AND (ALLTRIM(debito) <> '''') AND EXISTS '
        + '(SELECT desc2 FROM BANCOS B1 WHERE MOV_FIN.debito = ''*'' + SUBSTR(desc2, 1, 24)) OR '
        + '(ALLTRIM(doc) <> ''SIST_RURAL'') AND (ALLTRIM(credito) <> '''') AND EXISTS '
        + '(SELECT desc2 FROM BANCOS B2 WHERE MOV_FIN.credito = desc2) OR ' +
        '(ALLTRIM(doc) <> ''SIST_RURAL'') AND (ALLTRIM(credito) <> '''') AND EXISTS '
        + '(SELECT desc2 FROM BANCOS B3 WHERE MOV_FIN.credito = ''*'' + SUBSTR(desc2, 1, 24)) ) ';

      if (copy(Variavel[linha, 0], 1, 1) = '-') then
        ostrsql := ' not ( ' + ostrsql + ') ';

      result.Add(TFilter.Create('', 'strsql_usuario', ostrsql));
    end;

end;

// Filtro Do Detalhe Centro
function CompareTipoMov(Pagina_Pesq: TTabSheet1; linha: Integer): TList;
var
  i: Integer;
  tnumero: Integer;
begin
  result := TList.Create;
  with Pagina_Pesq do
    begin
      if (Variavel[linha, 0] = '') or (trim(copy(Variavel[linha, 0], 1, 3)) = '')
      then
        exit;

      try
        tnumero := strtoint(trim(copy(Variavel[linha, 0], 1, 3)));
      except

        exit;
      end;
      result.Add(TFilter.Create(campo[linha], ' = ', tnumero));
    end;

end;

function CompareModelo(Pagina_Pesq: TTabSheet1; linha: Integer): TList;
var
  i: Integer;
  tnummod: string;
begin
  result := TList.Create;
  with Pagina_Pesq do
    begin
      if (Variavel[linha, 0] = '') then
        exit;

      with oEdite[linha, 0] as TComboBox do
        begin
          if text = '' then
            exit;
          i := Items.Indexof(text);

          if i <> -1 then
            tnummod := TObjDoc(Items.Objects[i]).tdoc;

        end;
      result.Add(TFilter.Create(campo[linha], ' = ', '''' + tnummod + ''''));
    end;
end;

function CompareComboBox(Pagina_Pesq: TTabSheet1; linha: Integer): TList;
var
  i: Integer;
  tnummod: string;
begin
  result := TList.Create;
  with Pagina_Pesq do
    begin
      if (Variavel[linha, 0] = '') then
        exit;

      with oEdite[linha, 0] as TComboBox do
        begin
          if text = '' then
            exit;
          i := Items.Indexof(text);

          if i <> -1 then
            tnummod := TObjDoc(Items.Objects[i]).tdoc;

        end;
      result.Add(TFilter.Create(campo[linha], ' = ', '''' + tnummod + ''''));
    end;
end;

// Do fcltcad
function ComparePeriodoDemi(Pagina_Pesq: TTabSheet1; linha: Integer;
  Linguagem: string): TList;
var
  i: Integer;
  tnumero: double;
  ostrsql: string;
begin
  result := TList.Create;
  with Pagina_Pesq do
    begin
      if (Variavel[linha, 0] = '') or (trim(copy(Variavel[linha, 0], 1, 1)) = '')
      then
        exit;
      if Linguagem = '' then
        begin
          if copy(Variavel[linha, 0], 1, 1) = '1' then
            begin
              ostrsql := '( SUBS(DTOS(ADMI),1,8) >= ''' +
                formatdatetime('yyyymmdd', TDateTimePicker(oEdite[linha, 1])
                .Date) + ''') ' + ' AND ( SUBS(DTOS(ADMI),1,8) <= ''' +
                formatdatetime('yyyymmdd', TDateTimePicker(oEdite[linha, 2])
                .Date) + ''') ';
            end
          else if copy(Variavel[linha, 0], 1, 1) = '2' then
            begin
              ostrsql := '( SUBS(DTOS(DEMI),1,8) >= ''' +
                formatdatetime('yyyymmdd', TDateTimePicker(oEdite[linha, 1])
                .Date) + ''') ' + ' AND ( SUBS(DTOS(DEMI),1,8) <= ''' +
                formatdatetime('yyyymmdd', TDateTimePicker(oEdite[linha, 2])
                .Date) + ''') ';
            end;
        end
      else if Linguagem = 'F' then // linaguagem do adodataset filter
        begin

          if copy(Variavel[linha, 0], 1, 1) = '1' then
            begin
              ostrsql := '( ADMI >= #' + formatdatetime('dd/mm/yyyy',
                TDateTimePicker(oEdite[linha, 1]).Date) + '#) ' +
                ' AND ( ADMI <= #' + formatdatetime('dd/mm/yyyy',
                TDateTimePicker(oEdite[linha, 2]).Date) + '#) ';
            end
          else if copy(Variavel[linha, 0], 1, 1) = '2' then
            begin
              ostrsql := '( DEMI >= #' + formatdatetime('dd/mm/yyyy',
                TDateTimePicker(oEdite[linha, 1]).Date) + '#) ' +
                ' AND ( DEMI <= #' + formatdatetime('dd/mm/yyyy',
                TDateTimePicker(oEdite[linha, 2]).Date) + '#) ';

            end;

        end;
      result.Add(TFilter.Create('', 'strsql_usuario', ostrsql));
    end;

end;

function ComparePeriodoLote(Pagina_Pesq: TTabSheet1; linha: Integer;
  Linguagem: string): TList;
var
  i: Integer;
  tnumero: double;
  ostrsql: string;
begin
  result := TList.Create;
  with Pagina_Pesq do
    begin
      if (Variavel[linha, 0] = '') or (trim(copy(Variavel[linha, 0], 1, 1)) = '')
      then
        exit;
      if Linguagem = '' then
        begin

          if copy(Variavel[linha, 0], 1, 1) = '1' then
            begin
              ostrsql := '( SUBS(DTOS(APRONTE),1,8) >= ''' +
                formatdatetime('yyyymmdd', TDateTimePicker(oEdite[linha, 1])
                .Date) + ''') ' + ' AND ( SUBS(DTOS(APRONTE),1,8) <= ''' +
                formatdatetime('yyyymmdd', TDateTimePicker(oEdite[linha, 2])
                .Date) + ''') ';
            end
          else if copy(Variavel[linha, 0], 1, 1) = '2' then
            begin
              ostrsql := '( SUBS(DTOS(TRANSP),1,8) >= ''' +
                formatdatetime('yyyymmdd', TDateTimePicker(oEdite[linha, 1])
                .Date) + ''') ' + ' AND ( SUBS(DTOS(TRANSP),1,8) <= ''' +
                formatdatetime('yyyymmdd', TDateTimePicker(oEdite[linha, 2])
                .Date) + ''') ';
            end;
        end  else if Linguagem = 'F' then // linaguagem do adodataset filter
        begin

          if copy(Variavel[linha, 0], 1, 1) = '1' then
            begin
              ostrsql := '( APRONTE >= #' + formatdatetime('dd/mm/yyyy',
                TDateTimePicker(oEdite[linha, 1]).Date) + '#) ' +
                ' AND ( APRONTE <= #' + formatdatetime('dd/mm/yyyy',
                TDateTimePicker(oEdite[linha, 2]).Date) + '#) ';
            end
          else if copy(Variavel[linha, 0], 1, 1) = '2' then
            begin
              ostrsql := '( TRANSP >= #' + formatdatetime('dd/mm/yyyy',
                TDateTimePicker(oEdite[linha, 1]).Date) + '#) ' +
                ' AND ( TRANSP <= #' + formatdatetime('dd/mm/yyyy',
                TDateTimePicker(oEdite[linha, 2]).Date) + '#) ';

            end;

        end;
      result.Add(TFilter.Create('', 'strsql_usuario', ostrsql));
    end;

end;


// decodificar esta funcão para atuar no cadest ....
// funcoes do tipo ffuncao_Filtro

function CompareDescClassMat(Pagina_Pesq: TTabSheet1; linha: Integer): TList;
var
  Campos, vetSub: TStrings;
  ind, i: Integer;
  oFilter: TFilter;
  tcampo, tsubvalor, tvalor: string;
begin
  result := TList.Create;
  with Pagina_Pesq do
    begin

      if (Variavel[linha, 0] = '') or (Variavel[linha, 0] = '*') then
        exit;

      tcampo := campo[linha];
      Campos := TStringList.Create;
      ind := pos('/', tcampo);
      while (ind <> 0) do
        begin
          Campos.Add(copy(tcampo, 1, (ind - 1)));
          delete(tcampo, 1, ind);
          ind := pos('/', tcampo);
        end;
      if tcampo <> '' then
        Campos.Add(tcampo);

      Campos := TStringList.Create;
      vetSub := TStringList.Create;

      ind := pos('/', tcampo);
      while (ind <> 0) do
        begin
          Campos.Add(copy(tcampo, 1, (ind - 1)));
          delete(tcampo, 1, ind);
          ind := pos('/', tcampo);
        end;
      if tcampo <> '' then
        Campos.Add(tcampo);
      tsubvalor := Variavel[linha, 0];
      ind := pos('/', tsubvalor);
      while (ind <> 0) do
        begin
          vetSub.Add(copy(tsubvalor, 1, (ind - 1)));
          delete(tsubvalor, 1, ind);
          ind := pos('/', tsubvalor);
        end;
      if tsubvalor <> '' then
        vetSub.Add(tsubvalor);

      for i := 0 to (Campos.count - 1) do
        begin
          for ind := 0 to (vetSub.count - 1) do
            begin
              tvalor := CodClassMat(vetSub[ind]);
              if (tvalor = '') then
                continue;
              result.Add(TFilter.Create(Campos[i], ' = ',
                '''' + tvalor + ''''));
            end;
        end;
    end;
end;

function CompareIgualdade(Pagina_Pesq: TTabSheet1; linha: Integer): TList;
var
  Campos, vetSub: TStrings;
  ind, i: Integer;
  oFilter: TFilter;
  tcampo, tsubvalor, tvalor: string;
begin
  result := TList.Create;
  with Pagina_Pesq do
    begin

      if (Variavel[linha, 0] = '') or (Variavel[linha, 0] = '*') then
        exit;

      tcampo := campo[linha];
      Campos := TStringList.Create;
      ind := pos('/', tcampo);
      while (ind <> 0) do
        begin
          Campos.Add(copy(tcampo, 1, (ind - 1)));
          delete(tcampo, 1, ind);
          ind := pos('/', tcampo);
        end;
      if tcampo <> '' then
        Campos.Add(tcampo);

      Campos := TStringList.Create;
      vetSub := TStringList.Create;

      ind := pos('/', tcampo);
      while (ind <> 0) do
        begin
          Campos.Add(copy(tcampo, 1, (ind - 1)));
          delete(tcampo, 1, ind);
          ind := pos('/', tcampo);
        end;
      if tcampo <> '' then
        Campos.Add(tcampo);
      tsubvalor := Variavel[linha, 0];
      ind := pos('/', tsubvalor);
      while (ind <> 0) do
        begin
          vetSub.Add(copy(tsubvalor, 1, (ind - 1)));
          delete(tsubvalor, 1, ind);
          ind := pos('/', tsubvalor);
        end;
      if tsubvalor <> '' then
        vetSub.Add(tsubvalor);

      for i := 0 to (Campos.count - 1) do
        begin
          for ind := 0 to (vetSub.count - 1) do
            begin
              tvalor := vetSub[ind];
              if (tvalor = '') then
                continue;
              result.Add(TFilter.Create(Campos[i], ' = ',
                '''' + tvalor + ''''));
            end;
        end;
    end;
end;

function CondicaoValida(tsubvalor, tvalor: string): Boolean;
var
  vetSub: TStrings;
  ind: Integer;
begin
  result := false;
  vetSub := TStringList.Create;
  ind := pos('/', tsubvalor);
  while (ind <> 0) do
    begin
      vetSub.Add(copy(tsubvalor, 1, (ind - 1)));
      delete(tsubvalor, 1, ind);
      ind := pos('/', tsubvalor);
    end;
  if tsubvalor <> '' then
    vetSub.Add(tsubvalor);
  for ind := 0 to (vetSub.count - 1) do
    if pos(vetSub.Strings[ind], tvalor) <> 0 then
      begin
        result := true;
        break;
      end;
  vetSub.Free;
end;

end.
