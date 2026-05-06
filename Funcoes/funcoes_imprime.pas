unit Funcoes_imprime;

interface

uses

  Windows, Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  Db, AdoDb, Dialogs, DBCtrls, ExtCtrls, Mask // , funcoes
    , Grids, DBGrids, Printers, ComCtrls, ufuncoes,
  funcoes_conversao,QuickRpt, QRCtrls, QRextra,
  ExcelXP, System.Variants, DBXJSON, Math,System.JSON; //
               //
type

  TObjLinha = class(TObject)
    pos: integer;
    campo: string;
    tammax: integer;
    oList: TList;
  end;

  TObjImpTree = class(TObject)
    oString: TList;
  end;

  TObjColuna = class(TObject)
    tam: integer;
  end;

  TObjImprime = class(TObject)
    private
      function ColunaValida(A: array of integer; numero: integer): boolean;
    public
      TipoRelatorio: string;
      cabecalho: string;
      empresa: string;
      inicio, fim: TDateTime;
      subcabecalho: string;
      dbGrid: TDBGrid;
      sgGrid: TStringGrid;
      objTree: TObjImpTree;
      // TreeGrid : TTreeView;
      ColunasDouble: Array [0 .. 15] of integer;
      TotalImp: double;
      constructor Create;
      destructor Destroy; override;
      procedure Imprime;
      procedure ImprimeString;
      procedure ImprimeDBGrid;
      procedure ImprimeTree;

  end;

  TObjExcel = class(TObject)
    private
      save1: TSaveDialog;
      excel1: TExcelApplication;

      function ColunaValida(A: array of integer; numero: integer): boolean;
    public
      TipoRelatorio: string;
      taxa_variedade: double;
      cabecalho: string;
      empresa: string;
      inicio, fim: TDateTime;
      subcabecalho: string;
      dbGrid: TDBGrid;
      sgGrid: TStringGrid;
      objTree: TJsonArray;
      // TreeGrid : TTreeView;
      ColunasDouble: Array [0 .. 15] of integer;
      TotalImp: double;
      constructor Create(SaveDialog1: TSaveDialog;
        ExcelApplication1: TExcelApplication);
      destructor Destroy; override;
      procedure Excel;
      procedure ExcelString;
      procedure ExcelDBGrid;
      procedure ExcelTree;

  end;

implementation

uses fQrGeral, fqrdbImp;

constructor TObjImprime.Create;
var
  i: integer;
begin
  inherited Create;
  for i := 0 to 15 do
    ColunasDouble[i] := -2;
  sgGrid := nil;
  dbGrid := nil;
  TotalImp := 0;
  objTree := TObjImpTree.Create;
  objTree.oString := nil;
end;

destructor TObjImprime.Destroy;
var
  i, j: integer;
begin
  if objTree.oString <> nil then
    begin
      for i := 0 to objTree.oString.Count - 1 do
        begin
          if objTree.oString[i] <> nil then
            begin
              if (TObjLinha(objTree.oString[i]).oList <> nil) then
                begin
                  for j := 0 to TObjLinha(objTree.oString[i]).oList.Count - 1 do
                    begin
                      if (TObjLinha(objTree.oString[i]).oList[j] <> nil) then
                        begin
                          TObjLinha(TObjLinha(objTree.oString[i])
                            .oList[j]).Free;
                        end;
                    end;
                end;
              TObjLinha(objTree.oString[i]).Free;

            end;
        end;
      objTree.oString.Free;
    end;
  objTree.Free;
  inherited;
end;

function TObjImprime.ColunaValida(A: array of integer; numero: integer)
  : boolean;
var
  i: integer;
begin
  result := false;
  for i := 0 to High(A) do
    if A[i] = numero then
      begin
        result := true;
        break;
      end;

end;

procedure TObjImprime.Imprime;
begin

  if (TipoRelatorio = 'S') and (sgGrid <> nil) then
    ImprimeString
  else if (TipoRelatorio <> 'T') then
    ImprimeDBGrid
  else
    ImprimeTree;
end;

procedure TObjImprime.ImprimeString;

var
  i, j, z, g, y: integer;
  tlinha, tcampo, tempresa: string;

  posicao, tamanholabel, posicao_inicial, tamanho: integer;
  ponto: Tpoint;

begin
  tempresa := empresa;
  posicao := 0;
  posicao_inicial := sgGrid.Left + 1;
  {$ifndef QR}
  Application.CreateForm(TFrmQrGeral, FrmQrGeral);

  with FrmQrGeral do
    begin
      qrLbEmpresa.Caption := tempresa;
      QrLbRelatorio.Caption := cabecalho;

      ponto := GetAveCharSize(sgGrid.Canvas);
      QuickRep1.Font.Assign(sgGrid.Font);
      for z := 1 TO sgGrid.ColCount - 1 do
        posicao_inicial := (posicao_inicial + sgGrid.ColWidths[z] + 1);

      i := 0;
      while i < QRStrings.ControlCount do
        begin
          if ((copy(QRStrings.Controls[i].Name, 1, 3) = 'Exp') or
            (copy(QRStrings.Controls[i].Name, 1, 3) = 'Lab') or
            (copy(QRStrings.Controls[i].Name, 1, 5) = 'SVert')) then
            TQRExpr(QRStrings.Controls[i]).Free
          else
            INC(i, 1);
        end;
      i := 0;
      while i < QRColuna.ControlCount do
        begin
          if ((copy(QRColuna.Controls[i].Name, 1, 4) = 'CExp') or
            (copy(QRColuna.Controls[i].Name, 1, 4) = 'CLab') or
            (copy(QRColuna.Controls[i].Name, 1, 3) = 'Cab') or
            (copy(QRColuna.Controls[i].Name, 1, 5) = 'CVert')) then
            TQRExpr(QRColuna.Controls[i]).Free
          else
            INC(i, 1);
        end;

      tamanholabel := 17;

      //
      QRColuna.Height := (tamanholabel * 2) + 3;

      i := 1;
      posicao := 0;
      // shape
      j := 0;
      with TQRShape.Create(FrmQrGeral) do
        begin
          name := 'CVert' + inttostr(j);
          Left := posicao;
          top := 2 + tamanholabel;
          Height := tamanholabel;
          width := 1;
          parent := QRColuna;
        end;

      for j := 1 to sgGrid.ColCount - 1 do
        begin
          posicao := posicao + ponto.x;
          with TQRLabel.Create(FrmQrGeral) do
            begin
              name := 'CLab' + inttostr(j);
              Left := posicao;
              top := 2 + tamanholabel;
              Height := tamanholabel;
              width := sgGrid.ColWidths[j];
              parent := QRColuna;
              Caption := trim(sgGrid.Cells[j, 0]);

              if ColunaValida(ColunasDouble, j) then
                alignment := taRightJustify
              else
                alignment := taLeftJustify;
            end;
          posicao := posicao + sgGrid.ColWidths[j];
          // sgGrid.ColWidths[j]; // + (incremento div 2);
          with TQRShape.Create(FrmQrGeral) do
            begin
              name := 'CVert' + inttostr(j);
              Left := posicao;
              top := 2 + tamanholabel;
              Height := tamanholabel;
              width := 1;
              parent := QRColuna;
            end;
        end;

      posicao := posicao + 1;
      // shape  -
      with TQRShape.Create(FrmQrGeral) do
        begin
          name := 'CVert' + inttostr(j + 1);
          Left := 0;
          top := QRColuna.Height - 1;
          Height := 1;
          width := posicao;
          parent := QRColuna;
        end;
      // traço vertical de cima
      with TQRShape.Create(FrmQrGeral) do
        begin
          name := 'CVert' + inttostr(j + 2);
          Left := 0;
          top := 1 + tamanholabel;
          Height := 1;
          width := posicao;
          parent := QRColuna;
        end;

      i := 1;
      posicao := 0;
      j := 0;
      with TQRShape.Create(FrmQrGeral) do
        begin
          name := 'SVert' + inttostr(j);
          Left := posicao;
          top := 0;
          Height := QRStrings.Height - 1;
          width := 1;
          parent := QRStrings;
        end;

      for j := 1 to sgGrid.ColCount - 1 do
        begin
          posicao := posicao + ponto.x;
          with TQRExpr.Create(FrmQrGeral) do
            begin
              name := 'Expr' + inttostr(j);
              Left := posicao;
              top := 0;
              Height := QRStrings.Height - 1;
              width := sgGrid.ColWidths[j];
              Expression := 'copy(QRStrings,' + inttostr(i) + ',' +
                inttostr(sgGrid.ColWidths[j] div ponto.x) + ')';
              // QrCabecalho.Expression := 'copy(QRStrings,'+inttostr(i)+','+inttostr(sgGrid.ColWidths[j] div 6)+ ')';
              i := i + (sgGrid.ColWidths[j] div ponto.x);
              parent := QRStrings;
            end;
          posicao := posicao + sgGrid.ColWidths[j]; // + (incremento div 2);
          with TQRShape.Create(FrmQrGeral) do
            begin
              name := 'SVert' + inttostr(j);
              Left := posicao;
              top := 0;
              Height := QRStrings.Height - 1;
              width := 1;
              parent := QRStrings;
            end;
        end;

      posicao := posicao + 1;

      // horizontal
      with TQRShape.Create(FrmQrGeral) do
        begin
          name := 'SVert' + inttostr(j + 1);
          Left := 0;
          top := QRStrings.Height - 1;
          Height := 1;
          width := posicao;
          parent := QRStrings;
        end;

      // carrega lista
      QRStrings.Items.Clear;

      for i := 1 to sgGrid.RowCount - 1 do
        begin
          tlinha := '';
          for j := 1 to sgGrid.ColCount - 1 do
            begin
              tcampo := trim(sgGrid.Cells[j, i]);
              if not ColunaValida(ColunasDouble, j) then // valores numéricos
                begin
                  if (length(tcampo) > (sgGrid.ColWidths[j] div ponto.x)) then
                    tcampo := copy(tcampo, 1, (sgGrid.ColWidths[j] div ponto.x))
                  else
                    while (length(tcampo) <
                      (sgGrid.ColWidths[j] div ponto.x)) do
                      tcampo := tcampo + ' ';
                end
              else
                while (length(tcampo) < (sgGrid.ColWidths[j] div ponto.x)) do
                  tcampo := ' ' + tcampo;
              tlinha := tlinha + tcampo;
            end;
          if tlinha <> '' then
            QRStrings.Items.add(tlinha);
        end;
      QuickRep1.Page.Orientation := poLandsCAPE;
      QuickRep1.Preview;
    end;
  FrmQrGeral.Destroy;
   {$endif}
end;

procedure TObjImprime.ImprimeTree;
var
  i, j, z, g, y: integer;
  tlinha, tcampo, tempresa: string;
  posicao, tamanholabel, posicao_inicial, tamanho: integer;
  ponto: Tpoint;
  objLinha, objLinha2: TObjLinha;
begin

  tempresa := empresa;
  posicao := 0;
  if (sgGrid <> nil) then
    posicao_inicial := sgGrid.Left + 1
  else
    posicao_inicial := 0;

  {$ifndef QR}
  Application.CreateForm(TFrmQrGeral, FrmQrGeral);

  with FrmQrGeral do
    begin
      qrLbEmpresa.Caption := tempresa;
      QrLbRelatorio.Caption := cabecalho;

      i := 0;
      while i < QRStrings.ControlCount do
        begin
          if ((copy(QRStrings.Controls[i].Name, 1, 3) = 'Exp') or
            (copy(QRStrings.Controls[i].Name, 1, 3) = 'Lab') or
            (copy(QRStrings.Controls[i].Name, 1, 5) = 'SVert')) then
            TQRExpr(QRStrings.Controls[i]).Free
          else
            INC(i, 1);
        end;
      i := 0;
      while i < QRColuna.ControlCount do
        begin
          if ((copy(QRColuna.Controls[i].Name, 1, 4) = 'CExp') or
            (copy(QRColuna.Controls[i].Name, 1, 4) = 'CLab') or
            (copy(QRColuna.Controls[i].Name, 1, 3) = 'Cab') or
            (copy(QRColuna.Controls[i].Name, 1, 5) = 'CVert')) then
            TQRExpr(QRColuna.Controls[i]).Free
          else
            INC(i, 1);
        end;

      tamanholabel := 17;

      //
      QRColuna.Height := (tamanholabel * 2) + 3;

      { i := 1;
        posicao := 0;
        // shape
        j := 0;
        with TQRShape.Create(frmQrGeral) do
        begin
        name := 'CVert'+inttostr(j);
        left := posicao;
        top :=  2 + tamanholabel;
        Height := tamanholabel;
        width := 1;
        parent := QRColuna;
        end;

        for j := 0 to objTree.oColunas.Count - 1 do
        begin
        posicao := posicao + ponto.x;
        with TQRLabel.Create(frmQrGeral) do
        begin
        name := 'CLab'+inttostr(j);
        left := posicao;
        top := 2 + tamanholabel;
        Height := tamanholabel;
        width := TObjColuna(objTree.oColunas.Objects[j]).tam * 6;
        parent := QRColuna;
        caption := trim(objTree.oColunas.Strings[j]);

        if colunaValida(ColunasDouble,j) then
        alignment := taRightJustify
        else
        alignment := taLeftJustify;
        end;
        posicao := posicao + TObjColuna(objTree.oColunas.Objects[j]).tam;     //sgGrid.ColWidths[j]; // + (incremento div 2);
        with TQRShape.Create(frmQrGeral) do
        begin
        name := 'CVert'+inttostr(j);
        left := posicao;
        top := 2 + tamanholabel;
        Height := tamanholabel;
        width := 1;
        parent := QRColuna;
        end;
        end;

        posicao := posicao + 1;
        // shape  -
        with TQRShape.Create(frmQrGeral) do
        begin
        name := 'CVert'+inttostr(j+1);
        left := 0;
        top := QRColuna.Height - 1;
        Height := 1;
        width := posicao;
        parent := QRColuna;
        end;
        // traço vertical de cima
        with TQRShape.Create(frmQrGeral) do
        begin
        name := 'CVert'+inttostr(j+2);
        left := 0;
        top := 1+tamanholabel;
        Height := 1;
        width := posicao;
        parent := QRColuna;
        end;
      }

      { i := 1;
        posicao := 0;
        j := 0;
        with TQRShape.Create(frmQrGeral) do
        begin
        name := 'SVert'+inttostr(j);
        left := posicao;
        top := 0;
        Height := QRStrings.Height - 1;
        width := 1;
        parent := QRStrings;
        end;
      }
      // for j := 0 to objTree.oColunas.Count - 1 do
      // begin
      // posicao := posicao + ponto.x;
      with TQRExpr.Create(FrmQrGeral) do
        begin
          name := 'Expr' + inttostr(j);
          Left := posicao;
          top := 0;
          Height := QRStrings.Height - 1;
          width := 6 * 80; // TObjColuna(objTree.oColunas.Objects[j]).tam * 6;
          Expression := 'QRStrings';
          // i := i + TObjColuna(objTree.oColunas.Objects[j]).tam ;
          parent := QRStrings;
        end;
      { posicao := posicao + (TObjColuna(objTree.oColunas.Objects[j]).tam * 6); // + (incremento div 2);
        with TQRShape.Create(frmQrGeral) do
        begin
        name := 'SVert'+inttostr(j);
        left := posicao;
        top := 0;
        Height := QRStrings.Height - 1;
        width := 1;
        parent := QRStrings;
        end; }
      // end;

      // posicao := posicao + 1;

      // horizontal
      { with TQRShape.Create(frmQrGeral) do
        begin
        name := 'SVert'+inttostr(j+1);
        left := 0;
        top := QRStrings.Height - 1;
        Height := 1;
        width := posicao;
        parent := QRStrings;
        end; }

      // carrega lista
      QRStrings.Items.Clear;

      for i := 0 to objTree.oString.Count - 1 do
        begin
          objLinha := TObjLinha(objTree.oString[i]);
          tlinha := '';
          while length(tlinha) < objLinha.pos do
            tlinha := tlinha + ' ';
          tlinha := tlinha + objLinha.campo;
          if objLinha.oList <> nil then
            begin
              if tlinha <> '' then
                QRStrings.Items.add(tlinha);
              tlinha := '';
              for j := 0 to objLinha.oList.Count - 1 do
                begin
                  objLinha2 := TObjLinha(objLinha.oList[j]);
                  while length(tlinha) < objLinha2.pos do
                    tlinha := tlinha + ' ';
                  tlinha := tlinha + objLinha2.campo;
                  if tlinha <> '' then
                    QRStrings.Items.add(tlinha);
                  tlinha := '';
                end;
            end;
          if tlinha <> '' then
            QRStrings.Items.add(tlinha);
        end;
      // QuickRep1.Page.Orientation := poLandsCAPE;
      QuickRep1.Page.Orientation := PoPortrait;
      QuickRep1.Preview;
    end;
  FrmQrGeral.Destroy;
  {$endif}
end;

procedure TObjImprime.ImprimeDBGrid;

var
  i, j, z, g, y: integer;
  tlinha, tcampo, tempresa: string;
  oTable: TDataSet;
  posicao, tamanholabel, posicao_inicial, tamanho: integer;
  ponto: Tpoint;
  multi, TampageOrig: double;
  oPrinter: TPrinter;

begin

  tempresa := empresa;

  if (dbGrid.DataSource = nil) then
    exit;
  if (dbGrid.DataSource.DataSet = nil) then
    exit;
  oTable := dbGrid.DataSource.DataSet;

  posicao := 0;
  posicao_inicial := dbGrid.Left + 1;
 {$ifndef QR}
  Application.CreateForm(TfrmQrDBImp, frmQrDBImp);

  with frmQrDBImp do
    begin

      QuickRep1.DataSet := oTable;
      qrLbEmpresa.Caption := tempresa;

      // if cabecalho <> '' then
      QrLbRelatorio.Caption := cabecalho;

      if TotalImp <> 0 then
        begin
          QrTotal.Enabled := true;
          QrLabel1.Enabled := true;
          QrTotal.Caption := checkfloattostr(TotalImp)
        end
      else
        begin
          QrTotal.Enabled := false;
          QrLabel1.Enabled := false;
        end;

      ponto := GetAveCharSize(dbGrid.Canvas);

      QuickRep1.Font.Assign(dbGrid.Font);
      for z := 0 TO dbGrid.Columns.Count - 1 do
        if dbGrid.Columns[z].visible then
          posicao_inicial :=
            (posicao_inicial + Round(((dbGrid.Columns[z].width * 4) / 4)) + 1);

      // colocar o tamanho do relatorio em funcao do dggrid
      // QuickRep1.Width := posicao_inicial;

      multi := (QuickRep1.width / QuickRep1.Page.width);
      oPrinter := Printer;

      // QuickRep1.Page.Width  := oPrinter.PageWidth;
      // QuickRep1.Page.Length := oPrinter.PageHeight;
      // QuickRep1.Page.Orientation := oPrinter.orientation;

      TampageOrig := QuickRep1.Page.width;

      { if ((posicao_inicial/multi) > QuickRep1.Page.Width) and (QuickRep1.Page.Orientation = poPortrait) then
        begin
        QuickRep1.Page.Orientation := poLandScape;
        QuickRep1.Page.Width := (posicao_inicial/multi)+ QuickRep1.Page.LeftMargin + QuickRep1.Page.RightMargin;
        QuickRep1.width := Posicao_inicial + 60;
        QuickRep1.Page.lENGTH := 210;

        end; }
      // QuickRep1.Page.Units := MM;

      QrLbRelatorio.Left := Round((posicao_inicial - QrLbRelatorio.width) / 2);
      QrExpPagina.Left := (posicao_inicial - QrExpPagina.width) - 8;
      i := 0;
      while i < QRDBStrings.ControlCount do
        begin
          if (copy(QRDBStrings.Controls[i].Name, 1, 8) = 'QRDBText') then
            TQRDBText(QRDBStrings.Controls[i]).Free
          else if ((copy(QRDBStrings.Controls[i].Name, 1, 3) = 'Lab') or
            (copy(QRDBStrings.Controls[i].Name, 1, 5) = 'SVert')) then
            TQRExpr(QRDBStrings.Controls[i]).Free
          else
            INC(i, 1);
        end;
      i := 0;
      while i < QRColuna.ControlCount do
        begin
          if ((copy(QRColuna.Controls[i].Name, 1, 4) = 'CExp') or
            (copy(QRColuna.Controls[i].Name, 1, 4) = 'CLab') or
            (copy(QRColuna.Controls[i].Name, 1, 3) = 'Cab') or
            (copy(QRColuna.Controls[i].Name, 1, 5) = 'CVert')) then
            TQRExpr(QRColuna.Controls[i]).Free
          else
            INC(i, 1);
        end;

      tamanholabel := 17;

      QRColuna.Height := (tamanholabel * 2) + 3;

      i := 1;
      posicao := 0;
      // shape
      j := 0;
      with TQRShape.Create(frmQrDBImp) do
        begin
          name := 'CVert' + inttostr(j);
          Left := posicao;
          top := 2 + tamanholabel;
          Height := tamanholabel;
          width := 1;
          parent := QRColuna;
        end;

      for j := 0 to dbGrid.Columns.Count - 1 do
        begin
          if dbGrid.Columns[j].visible then
            begin
              posicao := posicao + ponto.x;
              with TQRLabel.Create(frmQrDBImp) do
                begin
                  name := 'CLab' + inttostr(j + 1);
                  Left := posicao;
                  top := 2 + tamanholabel;
                  Height := tamanholabel;
                  width := Round(((dbGrid.Columns[j].width * 4) / 4));
                  // dbGrid.Columns[j].width;
                  parent := QRColuna;
                  Caption := dbGrid.Columns[j].Title.Caption;
                  if dbGrid.Columns[j].Field.DataType
                    in [ftFloat, ftcurrency, ftInteger, ftBCD, ftFmtBCD] then
                    // if colunaValida(ColunasDouble,j) then
                    alignment := taRightJustify
                  else
                    alignment := taLeftJustify;
                end;
              posicao := posicao + Round(((dbGrid.Columns[j].width * 4) / 4));
              // dbGrid.Columns[j].width;
              with TQRShape.Create(frmQrDBImp) do
                begin
                  name := 'CVert' + inttostr(j + 1);
                  Left := posicao;
                  top := 2 + tamanholabel;
                  Height := tamanholabel;
                  width := 1;
                  parent := QRColuna;
                end;
            end;
        end;

      posicao := posicao + 1;
      // shape  -
      with TQRShape.Create(frmQrDBImp) do
        begin
          name := 'CVert' + inttostr(j + 1 + 1);
          Left := 0;
          top := QRColuna.Height - 1;
          Height := 1;
          width := posicao;
          parent := QRColuna;
        end;
      // traço vertical de cima
      with TQRShape.Create(frmQrDBImp) do
        begin
          name := 'CVert' + inttostr(j + 2 + 1);
          Left := 0;
          top := 1 + tamanholabel;
          Height := 1;
          width := posicao;
          parent := QRColuna;
        end;

      i := 1;
      posicao := 0;
      j := 0;
      with TQRShape.Create(frmQrDBImp) do
        begin
          name := 'SVert' + inttostr(j);
          Left := posicao;
          top := 0;
          Height := QRDBStrings.Height - 1;
          width := 1;
          parent := QRDBStrings;
        end;

      for j := 0 to dbGrid.Columns.Count - 1 do
        begin
          if dbGrid.Columns[j].visible then
            begin
              posicao := posicao + ponto.x;
              with TQRDBText.Create(frmQrDBImp) do
                begin
                  name := 'QRDBText' + inttostr(j + 1);
                  Left := posicao;
                  top := 0;
                  Height := QRDBStrings.Height - 1;
                  width := Round(((dbGrid.Columns[j].width * 4) / 4));
                  // dbGrid.Columns[j].width;
                  DataField := dbGrid.Columns[j].FieldName;
                  DataSet := oTable;
                  if dbGrid.Columns[j].Field.DataType
                    in [ftFloat, ftcurrency, ftInteger, ftBCD, ftFmtBCD] then

                    alignment := taRightJustify
                  else
                    alignment := taLeftJustify;

                  parent := QRDBStrings;
                end;
              posicao := posicao + Round(((dbGrid.Columns[j].width * 4) / 4));
              // dbGrid.Columns[j].Width; // + (incremento div 2);
              with TQRShape.Create(frmQrDBImp) do
                begin
                  name := 'SVert' + inttostr(j + 1);
                  Left := posicao;
                  top := 0;
                  Height := QRDBStrings.Height - 1;
                  width := 1;
                  parent := QRDBStrings;
                end;
            end;
        end;

      posicao := posicao + 1;

      // horizontal
      with TQRShape.Create(frmQrDBImp) do
        begin
          name := 'SVert' + inttostr(j + 1 + 1);
          Left := 0;
          top := QRDBStrings.Height - 1;
          Height := 1;
          width := posicao;
          parent := QRDBStrings;
        end;

      // carrega lista
      // QuickRep1.Page.Orientation := poLandsCAPE;
      QuickRep1.Preview;
    end;

  frmQrDBImp.Close;
  with frmQrDBImp do
    begin
      while i < QRDBStrings.ControlCount do
        begin
          if (copy(QRDBStrings.Controls[i].Name, 1, 8) = 'QRDBText') then
            TQRDBText(QRDBStrings.Controls[i]).Free
          else if ((copy(QRDBStrings.Controls[i].Name, 1, 3) = 'Lab') or
            (copy(QRDBStrings.Controls[i].Name, 1, 5) = 'SVert')) then
            TQRExpr(QRDBStrings.Controls[i]).Free
          else
            INC(i, 1);
        end;
      i := 0;
      while i < QRColuna.ControlCount do
        begin
          if ((copy(QRColuna.Controls[i].Name, 1, 4) = 'CExp') or
            (copy(QRColuna.Controls[i].Name, 1, 4) = 'CLab') or
            (copy(QRColuna.Controls[i].Name, 1, 3) = 'Cab') or
            (copy(QRColuna.Controls[i].Name, 1, 5) = 'CVert')) then
            TQRExpr(QRColuna.Controls[i]).Free
          else
            INC(i, 1);
        end;
      QuickRep1.Page.width := TampageOrig;
      QuickRep1.Page.Orientation := PoPortrait;
    end;

  frmQrDBImp.Destroy;
 {$endif}
end;

{ TObjExcel }

function TObjExcel.ColunaValida(A: array of integer; numero: integer): boolean;
var
  i: integer;
begin
  result := false;
  for i := 0 to High(A) do
    if A[i] = numero then
      begin
        result := true;
        break;
      end;

end;

constructor TObjExcel.Create(SaveDialog1: TSaveDialog;
  ExcelApplication1: TExcelApplication);
var
  i: integer;
begin
  inherited Create;
  save1 := SaveDialog1;
  excel1 := ExcelApplication1;
  for i := 0 to 15 do
    ColunasDouble[i] := -2;
  sgGrid := nil;
  dbGrid := nil;
  TotalImp := 0;
  taxa_variedade := 0;
end;

destructor TObjExcel.Destroy;
var
  i, j: integer;
begin
  // objTree.Free;
  inherited;
end;

procedure TObjExcel.Excel;
begin
  if (TipoRelatorio = 'S') and (sgGrid <> nil) then
    ExcelString
  else if (TipoRelatorio <> 'T') then
    ExcelDBGrid
  else
    ExcelTree;

end;

procedure TObjExcel.ExcelDBGrid;
begin

end;

procedure TObjExcel.ExcelString;
const
  Letras: array [1 .. 16] of char = ('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H',
    'I', 'J', 'L', 'M', 'N', 'O', 'P', 'Q');

var
  i, j, z, g, y: integer;
  tlinha, tcampo, tempresa: string;

  posicao, tamanholabel, posicao_inicial, tamanho: integer;
  ponto: Tpoint;
  NumLinha, NumCol, ContLinha: integer;
  LinhaStr: String;
  LCID: integer;
  BMark: TBytes;
  adotabela: TadoDataSet;
begin
  tempresa := empresa;
  posicao := 0;
  posicao_inicial := sgGrid.Left + 1;

  adotabela := TadoDataSet.Create(nil);
  tcampo := 'CAMPO';
  for j := 1 to sgGrid.ColCount - 1 do
    begin
      adotabela.FieldDefs.Add( tcampo + inttostr(j),
          ftString,
          sgGrid.ColWidths[j]);
    end;

  adotabela.CreateDataSet;
  // a primeira posição da linha é o cabecalho
  for i := 1 to sgGrid.RowCount - 1 do
    begin
      adotabela.Insert;
      for j := 1 to sgGrid.ColCount - 1 do
        begin
          tcampo := trim(sgGrid.Cells[j, i]);
          adotabela.FieldByName(tcampo + inttostr(j)).AsString := tcampo;
        end;
      adotabela.Post;
    end;
  adotabela.First;

  try

    with save1 do
      begin
        FileName := '';
        Filter := 'Documentos do Excel|*.XLS;Todos Arquivos|*.*';
        DefaultExt := 'XLS';
        Title := 'Exportação para o Excel';
        if Execute then
          begin
            LCID := GetUserDefaultLCID;
            with excel1 do
              begin
                connect;
                try
                  visible[LCID] := true;
                  Workbooks.add(emptyparam, LCID);

                  with adotabela do
                    begin
                      First;

                      ContLinha := 66;
                      NumLinha := 1;
                      while not(Eof) do
                        begin
                          if ContLinha > 65 then
                            begin
                              for NumCol := 1 to sgGrid.ColCount - 1 do
                                begin
                                  LinhaStr := inttostr(NumLinha);
                                  Range[Letras[NumCol] + LinhaStr,
                                    Letras[NumCol] + LinhaStr].Value2 :=
                                    VarArrayOf([trim(sgGrid.Cells[NumCol, 0])]);
                                  //
                                end;
                              ContLinha := 3;
                              INC(NumLinha, 1);
                              continue;
                            end
                          else
                            begin
                              for NumCol := 1 to sgGrid.ColCount - 1 do
                                begin
                                  LinhaStr := inttostr(NumLinha);
                                  tlinha := adotabela.FieldByName
                                    (tcampo + inttostr(NumCol)).AsString;
                                  Range[Letras[NumCol] + LinhaStr,
                                    Letras[NumCol] + LinhaStr].Value2 :=
                                    VarArrayOf([tlinha]);
                                  { if DbGrid.Columns.Items[NumCol]
                                    .Field.DataType
                                    in [ftBCD, ftfloat, ftDate, ftInteger] then
                                    Range[Letras[NumCol + 1] + LinhaStr,
                                    Letras[NumCol + 1] + LinhaStr].Value2 :=
                                    VarArrayOf
                                    ([DbGrid.Columns.Items[NumCol]
                                    .Field.Value])
                                    else
                                    Range[Letras[NumCol + 1] + LinhaStr,
                                    Letras[NumCol + 1] + LinhaStr].Value2 :=
                                    VarArrayOf
                                    ([DbGrid.Columns.Items[NumCol]
                                    .Field.Text]); }
                                end;
                            end;
                          // Inc(Contlinha,1);
                          INC(NumLinha, 1);
                          Next;
                        end;
                      First;
                      for NumCol := 1 to sgGrid.ColCount - 1 do
                        begin
                          { if DbGrid.Columns.Items[NumCol].Field.DataType
                            in [ftInteger, ftfloat, ftBCD] then
                            begin
                            Range[Letras[NumCol + 1] + '1',
                            Letras[NumCol + 1] + LinhaStr].NumberFormat :=
                            '#.##0,00_);(#.##0,00)';
                            end
                            else if DbGrid.Columns.Items[NumCol]
                            .Field.DataType in [ftDateTime, ftDate] then
                            begin
                            Range[Letras[NumCol + 1] + '1',
                            Letras[NumCol + 1] + LinhaStr].NumberFormat :=
                            'dd/mm/aaaa';
                            end; }
                          // else
                          { Range[Letras[NumCol] + '1',
                            Letras[NumCol] + LinhaStr].ColumnWidth :=
                            SgGrid.Col[NumCol] / 6;

                            with Range[Letras[NumCol] + '1',
                            Letras[NumCol] + LinhaStr].Font do
                            begin
                            Name := 'Arial';
                            // FontStyle := 'Itálico';
                            // Bold := true;
                            Size := DbGrid.Columns.Items[NumCol]
                            .Font.Size;
                            end; }

                        end;
                    end;
                  ActiveWorkBook.SaveAs(FileName, OleVAriant(xlNormal), '', '',
                    false, false, xlNochange, xlUserResolution, false,
                    emptyparam, emptyparam, emptyparam, LCID);
                  Quit;
                finally
                  Disconnect;
                end;
              end;
          end;
      end;
  finally
    adotabela.Destroy;
  end;

end;

{

  with frmQrGeral do begin
  qrLbEmpresa.Caption := tempresa;
  QrLbRelatorio.Caption := cabecalho;


  ponto := GetAveCharSize(sgGrid.Canvas);
  QuickRep1.Font.Assign(sgGrid.Font);
  for z := 1 TO sgGrid.ColCount - 1 do
  posicao_inicial := (posicao_inicial + sgGrid.ColWidths[z] + 1);


  i := 0;
  while i < QRStrings.ControlCount do
  begin
  if ((copy(QRStrings.Controls[i].Name,1,3) = 'Exp') or
  (copy(QRStrings.Controls[i].Name,1,3) = 'Lab') or
  (copy(QRStrings.Controls[i].Name,1,5) = 'SVert')) then
  TQRExpr(QRStrings.Controls[i]).Free
  else
  INC(i,1);
  end;
  i := 0;
  while i < QRColuna.ControlCount do
  begin
  if ((copy(QRColuna.Controls[i].Name,1,4) = 'CExp') or
  (copy(QRColuna.Controls[i].Name,1,4) = 'CLab') or
  (copy(QRColuna.Controls[i].Name,1,3) = 'Cab') or
  (copy(QRColuna.Controls[i].Name,1,5) = 'CVert')) then
  TQRExpr(QRColuna.Controls[i]).Free
  else
  INC(i,1);
  end;

  tamanholabel := 17;

  //
  QRColuna.Height := (tamanholabel * 2) + 3;

  i := 1;
  posicao := 0;
  // shape
  j := 0;
  with TQRShape.Create(frmQrGeral) do
  begin
  name := 'CVert'+inttostr(j);
  left := posicao;
  top :=  2 + tamanholabel;
  Height := tamanholabel;
  width := 1;
  parent := QRColuna;
  end;

  for j := 1 to sgGrid.ColCount - 1 do
  begin
  posicao := posicao + ponto.x;
  with TQRLabel.Create(frmQrGeral) do
  begin
  name := 'CLab'+inttostr(j);
  left := posicao;
  top := 2 + tamanholabel;
  Height := tamanholabel;
  width := sgGrid.ColWidths[j];
  parent := QRColuna;
  caption := trim(sgGrid.Cells[j,0]);

  if colunaValida(ColunasDouble,j) then
  alignment := taRightJustify
  else
  alignment := taLeftJustify;
  end;
  posicao := posicao + sgGrid.ColWidths[j];     //sgGrid.ColWidths[j]; // + (incremento div 2);
  with TQRShape.Create(frmQrGeral) do
  begin
  name := 'CVert'+inttostr(j);
  left := posicao;
  top := 2 + tamanholabel;
  Height := tamanholabel;
  width := 1;
  parent := QRColuna;
  end;
  end;

  posicao := posicao + 1;
  // shape  -
  with TQRShape.Create(frmQrGeral) do
  begin
  name := 'CVert'+inttostr(j+1);
  left := 0;
  top := QRColuna.Height - 1;
  Height := 1;
  width := posicao;
  parent := QRColuna;
  end;
  // traço vertical de cima
  with TQRShape.Create(frmQrGeral) do
  begin
  name := 'CVert'+inttostr(j+2);
  left := 0;
  top := 1+tamanholabel;
  Height := 1;
  width := posicao;
  parent := QRColuna;
  end;


  i := 1;
  posicao := 0;
  j := 0;
  with TQRShape.Create(frmQrGeral) do
  begin
  name := 'SVert'+inttostr(j);
  left := posicao;
  top := 0;
  Height := QRStrings.Height - 1;
  width := 1;
  parent := QRStrings;
  end;

  for j := 1 to sgGrid.ColCount - 1 do
  begin
  posicao := posicao + ponto.x;
  with TQRExpr.Create(frmQrGeral) do
  begin
  name := 'Expr'+inttostr(j);
  left := posicao;
  top := 0;
  Height := QRStrings.Height - 1;
  width := sgGrid.ColWidths[j];
  Expression := 'copy(QRStrings,'+inttostr(i)+','+inttostr(sgGrid.ColWidths[j] div ponto.x)+ ')';
  //     QrCabecalho.Expression := 'copy(QRStrings,'+inttostr(i)+','+inttostr(sgGrid.ColWidths[j] div 6)+ ')';
  i := i + (sgGrid.ColWidths[j] div ponto.x);
  parent := QRStrings;
  end;
  posicao := posicao + sgGrid.ColWidths[j]; // + (incremento div 2);
  with TQRShape.Create(frmQrGeral) do
  begin
  name := 'SVert'+inttostr(j);
  left := posicao;
  top := 0;
  Height := QRStrings.Height - 1;
  width := 1;
  parent := QRStrings;
  end;
  end;

  posicao := posicao + 1;

  // horizontal
  with TQRShape.Create(frmQrGeral) do
  begin
  name := 'SVert'+inttostr(j+1);
  left := 0;
  top := QRStrings.Height - 1;
  Height := 1;
  width := posicao;
  parent := QRStrings;
  end;

  // carrega lista
  QRStrings.Items.Clear;

  for i := 1 to sgGrid.RowCount - 1 do
  begin
  tlinha := '';
  for j := 1 to sgGrid.ColCount - 1 do
  begin
  tcampo := trim(sgGrid.Cells[j,i]);
  if   not colunaValida(ColunasDouble,j)   then  // valores numéricos
  begin
  if (length(tcampo) > (sgGrid.ColWidths[j] div ponto.x) ) then
  tcampo := copy(tcampo,1,(sgGrid.ColWidths[j] div ponto.x) )
  else
  while (length(tcampo) < (sgGrid.ColWidths[j] div ponto.x)) do
  tcampo := tcampo + ' ';
  end
  else
  while (length(tcampo) < (sgGrid.ColWidths[j] div ponto.x)) do
  tcampo := ' '+tcampo;
  tlinha := tlinha + tcampo;
  end;
  if tlinha <> '' then  QRStrings.Items.add(tlinha);
  end;
  QuickRep1.Page.Orientation := poLandsCAPE;
  QuickRep1.Preview;
  end;
  FrmQrGeral.Destroy;


}

procedure TObjExcel.ExcelTree;

  Function Letras(numcoluna: integer): string;
  const
    Letras: array [1 .. 26] of char = ('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H',
      'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W',
      'X', 'Y', 'Z');
  var
    resto: word;
    numero: word;
  begin
    result := '';
    if (numcoluna < 1) then
      exit;
    if (numcoluna < 27) then
      begin
        result := Letras[numcoluna];
        exit;
      end;

    divmod(numcoluna, 26, numero, resto);
    if (numero < 27) then
      begin
        if resto = 0 then
          begin
            numero := numero - 1;
            resto := 26;
          end;
        result := Letras[numero] + Letras[resto];
      end;

  end;

var
  adotabela, adovaried: TadoDataSet;
  j, i, numcampo, z, w: integer;
  tcampo, tlinha: string;
  objLinha, objLinha2: TObjLinha;
  arrayfielddef, campos, registros, dados: TJsonArray;
  NumLinha, NumCol, ContLinha: integer;
  LinhaStr: String;
  LCID: integer;
  dadosmultiplos: TJsonArray;
  registrosdadosmultiplos: TJsonArray;
  camposDM, par_array: TJsonArray;
  colunanova: widestring;
  par_array_varied, par_array_cult: TJsonArray;
  quant_cultura, quant_perc: double;
  ListaVariedades, ListaDivs: TStrings;
  taxa: double;
  nome_cult: string;
  ret : boolean;
begin

  adovaried := TadoDataSet.Create(nil);
  adovaried.FieldDefs.Add('NOME_CULT',ftstring,20);

  with adovaried.FieldDefs.AddFieldDef do
    begin
      Name := 'NOME_VARIED';
      DataType := ftString;
      size := 20; // StrToInt(arrayfielddef.Get(2).Value);
    end;
  with adovaried.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT';
      DataType := ftInteger
    end;
  adovaried.CreateDataSet;
  /// / analiza o primeiro registro que deve possuir o nivel 1 = Fazenda
  // para poder determinar quais variedades serão representadas .....
  //
  ListaVariedades := TStringList.Create;
  ListaDivs := TStringList.Create;
  // o primeiro dado coresponte ao totalizador
  registrosdadosmultiplos := TJsonArray(objTree.Get(3));
  dados := TJsonArray(registrosdadosmultiplos.Get(0));

  taxa := taxa_variedade;
  // esta rotina será determinada só para as variedades o cacau
  for z := 0 to dados.size - 1 do
    begin
      if not(dados.Get(z) is TJsonArray) then
        continue;
      if (dados.Get(z) is TJsonNull) then
        continue;
      if (dados.Get(z) = nil) then
        continue;
      par_array := dados.Get(z) as TJsonArray;
      if (par_array.Get(0) = nil) then
        continue;

      if (not(par_array.Get(0) is TJsonArray)) and
        (par_array.Get(0) is TJsonString) then
        begin
          continue; // dados de áre
        end
      else
        begin
          quant_cultura := 0;
          par_array_cult := par_array.Get(0) as TJsonArray;
          if (not(par_array_cult.Get(0) is TJsonArray)) and
            (par_array_cult.Get(0) is TJsonString) then
            begin
              nome_cult := uppercase(trim(par_array_cult.Get(0).Value));
              if (uppercase(trim(par_array_cult.Get(0).Value)) <> 'CACAU') then
                continue;

              quant_cultura := strtofloat(par_array_cult.Get(1).Value);
            end;

          if not(par_array.Get(1) is TJsonArray) then
            continue; // não tem variedades descriminadas
          if quant_cultura = 0 then
            continue;

          par_array_varied := par_array.Get(1) as TJsonArray;
          for w := 0 to (par_array_varied.size - 1) do
            begin
              par_array_cult := par_array_varied.Get(w) as TJsonArray;
              if (not(par_array_cult.Get(0) is TJsonArray)) and
                (par_array_cult.Get(0) is TJsonString) then
                begin
                  quant_perc := strtofloat(par_array_cult.Get(1).Value);
                  if (quant_perc >= ((taxa / 100) * quant_cultura)) then
                    begin
                      adovaried.Append;
                      adovaried.FieldByName('NOME_CULT').AsString := nome_cult;
                      adovaried.FieldByName('NOME_VARIED').AsString :=
                        par_array_cult.Get(0).Value;
                      adovaried.FieldByName('QUANT').Value :=
                        par_array_cult.Get(1).Value;
                      adovaried.Post;
                    end
                  else
                    begin
                      ListaDivs.add(par_array_cult.Get(0).Value);
                    end;

                end;
            end;
        end;
    end;

  // Encher a tabela
  adotabela := TadoDataSet.Create(nil);


  campos := TJsonArray(objTree.Get(0));
  camposDM := TJsonArray(objTree.Get(2));
  for i := 0 to campos.size - 1 do
    begin
      arrayfielddef := TJsonArray(campos.Get(i));
      adotabela.FieldDefs.AddFieldDef;
      adotabela.FieldDefs[adotabela.FieldDefs.Count-1].Name :=arrayfielddef.Get(0).Value;
          if (uppercase(arrayfielddef.Get(1).Value) = 'FTFLOAT') then
            adotabela.FieldDefs[adotabela.FieldDefs.Count-1].DataType := ftFloat
          else if (uppercase(arrayfielddef.Get(1).Value) = 'FTINTEGER') then
            adotabela.FieldDefs[adotabela.FieldDefs.Count-1].DataType := ftInteger
          else if (uppercase(arrayfielddef.Get(1).Value) = 'FTSTRING') then
            adotabela.FieldDefs[adotabela.FieldDefs.Count-1].DataType := ftString
          else
            adotabela.FieldDefs[adotabela.FieldDefs.Count-1].DataType := ftUnknown;
          adotabela.FieldDefs[adotabela.FieldDefs.Count-1].size := StrToInt(arrayfielddef.Get(2).Value);
          adotabela.FieldDefs[adotabela.FieldDefs.Count-1].Precision := StrToInt(arrayfielddef.Get(3).Value);

    end;

  for i := 0 to camposDM.size - 1 do
    begin
      arrayfielddef := TJsonArray(camposDM.Get(i));
      if ListaDivs.IndexOf(arrayfielddef.Get(0).Value) > -1 then
        continue;
      ret := false;
      for z := 0 to adotabela.FieldDefs.Count-1 do
      begin
          if  (uppercase(adotabela.FieldDefs[z].Name) = uppercase(arrayfielddef.Get(0).Value))  then
          begin
            ret := true;
            break;
          end;
      end;

      if ret then continue;

      adovaried.Filtered := false;
      adovaried.Filter := 'NOME_CULT = ''' + arrayfielddef.Get(0).Value + '''';
      adovaried.Filtered := true;
      if (adovaried.RecordCount > 0) then
        begin
          // grave a cultura
          with adotabela.FieldDefs.AddFieldDef do
            begin
              Name := adovaried.FieldByName('NOME_CULT').AsString;
              DataType := ftInteger
            end;
          adovaried.Sort := 'QUANT DESC';
          adovaried.First;
          while not adovaried.Eof do
            begin
              with adotabela.FieldDefs.AddFieldDef do
                begin
                  Name := adovaried.FieldByName('NOME_VARIED').AsString;
                  DataType := ftInteger
                end;
              adovaried.Next;
            end;
          if ListaDivs.Count > 0 then
            begin
              with adotabela.FieldDefs.AddFieldDef do
                begin
                  Name := 'DIVS';
                  DataType := ftInteger
                  // size := 0;

                end;
            end;

        end
      else
      begin
        with adotabela.FieldDefs.AddFieldDef do
          begin
            Name := arrayfielddef.Get(0).Value;

            if (uppercase(arrayfielddef.Get(1).Value) = 'FTFLOAT') then
              DataType := ftFloat
            else if (uppercase(arrayfielddef.Get(1).Value) = 'FTINTEGER') then
              DataType := ftInteger
            else if (uppercase(arrayfielddef.Get(1).Value) = 'FTSTRING') then
              DataType := ftString
            else
              DataType := ftUnknown;
            size := StrToInt(arrayfielddef.Get(2).Value);
            Precision := StrToInt(arrayfielddef.Get(3).Value);
          end;
       end;
    end;

{  if ListaDivs.Count > 0 then
    begin
      with adotabela.FieldDefs.AddFieldDef do
        begin
          Name := 'DIVS';
          DataType := ftInteger
          // size := 0;
          // Precision := StrToInt(arrayfielddef.Get(3).Value);
        end;
    end;
 }
  adotabela.CreateDataSet;

  registros := TJsonArray(objTree.Get(1));

  registrosdadosmultiplos := TJsonArray(objTree.Get(3));

  for i := 0 to registros.size - 1 do
    begin
      adotabela.Insert;
      dados := TJsonArray(registros.Get(i));
      for j := 0 to campos.size - 1 do
        begin
          arrayfielddef := TJsonArray(campos.Get(j));
          tcampo := arrayfielddef.Get(0).Value;
          adotabela.FieldByName(tcampo).Value := dados.Get(j).Value;
        end;

      // formato do registros DadosMultiplos é diferente
      dados := TJsonArray(registrosdadosmultiplos.Get(i));
      for z := 0 to dados.size - 1 do
        begin
          if not(dados.Get(z) is TJsonArray) then
            continue;
          if (dados.Get(z) is TJsonNull) then
            continue;
          if (dados.Get(z) = nil) then
            continue;

          par_array := dados.Get(z) as TJsonArray;

          if (par_array.Get(0) = nil) then
            continue;

          if (not(par_array.Get(0) is TJsonArray)) and
            (par_array.Get(0) is TJsonString) then
            begin
              if (adotabela.FieldDefs.Find
                (trim(uppercase(par_array.Get(0).Value))) <> nil) then
                begin
                  adotabela.FieldByName(par_array.Get(0).Value).Value :=
                    par_array.Get(1).Value;
                  // continue;
                end;
            end
          else
            begin
              par_array_cult := par_array.Get(0) as TJsonArray;
              if (not(par_array_cult.Get(0) is TJsonArray)) and
                (par_array_cult.Get(0) is TJsonString) then
                begin
                  if (adotabela.FieldDefs.Find
                    (trim(uppercase(par_array_cult.Get(0).Value))) <> nil) then
                    begin
                      adotabela.FieldByName(par_array_cult.Get(0).Value).Value
                        := par_array_cult.Get(1).Value;
                      // continue;
                    end;
                end;
              if not(par_array.Get(1) is TJsonArray) then
                continue; // não tem variedades descriminadas

              par_array_varied := par_array.Get(1) as TJsonArray;
              for w := 0 to (par_array_varied.size - 1) do
                begin
                  par_array_cult := par_array_varied.Get(w) as TJsonArray;
                  if (not(par_array_cult.Get(0) is TJsonArray)) and
                    (par_array_cult.Get(0) is TJsonString) then
                    begin
                      if ListaDivs.IndexOf(par_array_cult.Get(0).Value) > -1
                      then
                        begin
                          adotabela.FieldByName('DIVS').asInteger :=
                            adotabela.FieldByName('DIVS').asInteger +
                            StrToInt(par_array_cult.Get(1).Value);
                          continue;
                        end
                      else if (adotabela.FieldDefs.Find
                        (trim(uppercase(par_array_cult.Get(0).Value))) <> nil)
                      then
                        begin
                          adotabela.FieldByName(par_array_cult.Get(0).Value)
                            .Value := par_array_cult.Get(1).Value;

                        end;

                    end;

                end;
            end;
        end;

      adotabela.Post;
    end;

  // a primeira posição da linha é o cabecalho
  try

    with save1 do
      begin
        FileName := '';
        Filter := 'Documentos do Excel|*.XLS;Todos Arquivos|*.*';
        DefaultExt := 'XLS';
        Title := 'Exportação para o Excel';
        if Execute then
          begin
            LCID := GetUserDefaultLCID;

            with excel1 do
              begin
                connect;
                try
                  visible[LCID] := true;
                  Workbooks.add(emptyparam, LCID);
                  // colunanova := Range.AddressLocal[100,45];
                  LinhaStr := '999';
                  for NumCol := 0 to adotabela.FieldDefs.Count - 1 do
                    begin
                      if (adotabela.FieldByName(adotabela.FieldDefs[NumCol]
                        .Name).DataType in [ftFloat, ftBCD]) then
                        begin
                          // if ((adotabela.FieldDefs[NumCol].Precision = 4) or (adotabela.FieldDefs[NumCol].Precision = 0)) then

                          Range[Letras(NumCol + 1) + '1',
                            Letras(NumCol + 1) + LinhaStr].ColumnWidth := 12;
                          // Co.ColumnWidth := 12;

                          if ((adotabela.FieldDefs[NumCol].Precision = 4) or
                            (adotabela.FieldDefs[NumCol].Precision = 0)) then
                            Range[Letras(NumCol + 1) + '1',
                              Letras(NumCol + 1) + LinhaStr].NumberFormat :=
                              '#.##0,0000_);(#.##0,0000)';

                        end
                      else if adotabela.FieldByName
                        (adotabela.FieldDefs[NumCol].Name).DataType
                        in [ftInteger] then
                        begin

                          Range[Letras(NumCol + 1) + '1',
                            Letras(NumCol + 1) + LinhaStr].NumberFormat :=
                            '#.##0_);(#.##0)';
                        end

                      else if adotabela.FieldByName
                        (adotabela.FieldDefs[NumCol].Name).DataType
                        in [ftDateTime, ftDate] then
                        begin
                          Range[Letras(NumCol + 1) + '1',
                            Letras(NumCol + 1) + LinhaStr].NumberFormat :=
                            'dd/mm/aaaa';
                        end
                      else

                        Range[Letras(NumCol + 1) + '1',
                          Letras(NumCol + 1) + LinhaStr].ColumnWidth :=
                          adotabela.FieldByName
                          (adotabela.FieldDefs[NumCol].Name).size;

                      with Range[Letras(NumCol + 1) + '1',
                        Letras(NumCol + 1) + LinhaStr].Font do
                        begin
                          Name := 'Arial';
                          // FontStyle := 'Itálico';
                          // Bold := true;
                          // Size := DbGrid.Columns.Items[NumCol]
                          // .Font.Size;
                        end;

                    end;

                  with adotabela do
                    begin
                      First;
                      ContLinha := 66;
                      NumLinha := 1;
                      while not(Eof) do
                        begin
                          if ContLinha > 65 then
                            begin
                              for NumCol :=
                                0 to adotabela.FieldDefs.Count - 1 do
                                begin
                                  LinhaStr := inttostr(NumLinha);
                                  Range[Letras(NumCol + 1) + LinhaStr,
                                    Letras(NumCol + 1) + LinhaStr].Value2 :=
                                    VarArrayOf
                                    ([trim(adotabela.FieldDefs[NumCol].Name)]);
                                  if adotabela.FieldByName
                                    (adotabela.FieldDefs[NumCol].Name).DataType
                                    in [ftInteger, ftFloat, ftBCD] then
                                    Range[Letras(NumCol + 1) + LinhaStr,
                                      Letras(NumCol + 1) + LinhaStr]
                                      .HorizontalAlignment := xlRight;
                                  {
                                    With Selection
                                    .HorizontalAlignment = xlRight
                                    .VerticalAlignment = xlBottom
                                    .WrapText = False
                                    .Orientation = 0
                                    .AddIndent = False
                                    .IndentLevel = 0
                                    .ShrinkToFit = False
                                    .ReadingOrder = xlContext
                                    .MergeCells = False

                                  }
                                  // Range[Letras(NumCol+1) + LinhaStr,
                                  // Letras(NumCol+1) + LinhaStr].
                                  //
                                end;
                              ContLinha := 3;
                              INC(NumLinha, 1);
                              continue;
                            end
                          else
                            begin
                              for NumCol :=
                                0 to adotabela.FieldDefs.Count - 1 do
                                begin
                                  LinhaStr := inttostr(NumLinha);
                                  tlinha := adotabela.FieldByName
                                    (adotabela.FieldDefs[NumCol].Name).AsString;
                                  Range[Letras(NumCol + 1) + LinhaStr,
                                    Letras(NumCol + 1) + LinhaStr].Value2 :=
                                    VarArrayOf([tlinha]);
                                  if (adotabela.FieldByName(adotabela.FieldDefs
                                    [NumCol].Name).DataType in [ftBCD, ftFloat,
                                    ftDate, ftInteger]) and
                                    (adotabela.FieldByName(adotabela.FieldDefs
                                    [NumCol].Name).Value <> 0) then
                                    Range[Letras(NumCol + 1) + LinhaStr,
                                      Letras(NumCol + 1) + LinhaStr].Value2 :=
                                      VarArrayOf
                                      ([adotabela.FieldByName
                                      (adotabela.FieldDefs[NumCol].Name).Value])
                                  else
                                    Range[Letras(NumCol + 1) + LinhaStr,
                                      Letras(NumCol + 1) + LinhaStr].Value2 :=
                                      VarArrayOf
                                      ([adotabela.FieldByName
                                      (adotabela.FieldDefs[NumCol].Name).Text]);
                                end;
                            end;
                          // Inc(Contlinha,1);
                          INC(NumLinha, 1);
                          Next;
                        end;
                      First;
                      { for NumCol := 0 to adotabela.FieldDefs.Count - 1 do
                        begin
                        if (adotabela.FieldByName
                        (adotabela.FieldDefs[NumCol].Name).DataType
                        in [ftFloat, ftBCD]) then
                        begin
                        if (adotabela.FieldDefs.Find(adotabela.FieldDefs[NumCol].Name).Precision = 4) then
                        Range[Letras(NumCol+1) + '1',
                        Letras(NumCol+1) + LinhaStr].NumberFormat :=
                        '#.##0,0000_);(#.##0,0000)'
                        else if (adotabela.FieldDefs.Find(adotabela.FieldDefs[NumCol].Name).Precision = 2) then
                        Range[Letras(NumCol+1) + '1',
                        Letras(NumCol+1) + LinhaStr].NumberFormat :=
                        '#.##0,00_);(#.##0,00)';

                        end
                        else if adotabela.FieldByName
                        (adotabela.FieldDefs[NumCol].Name).DataType
                        in [ftInteger] then
                        begin
                        Range[Letras(NumCol+1) + '1',
                        Letras(NumCol+1) + LinhaStr].NumberFormat :=
                        '#.##0_);(#.##0)';
                        end

                        else if adotabela.FieldByName
                        (adotabela.FieldDefs[NumCol].Name).DataType
                        in [ftDateTime, ftDate] then
                        begin
                        Range[Letras(NumCol+1) + '1',
                        Letras(NumCol+1) + LinhaStr].NumberFormat :=
                        'dd/mm/aaaa';
                        end
                        else
                        Range[Letras(NumCol+1) + '1',
                        Letras(NumCol+1) + LinhaStr].ColumnWidth :=
                        adotabela.FieldByName
                        (adotabela.FieldDefs[NumCol].Name).size;

                        with Range[Letras(NumCol+1) + '1',
                        Letras(NumCol+1) + LinhaStr].Font do
                        begin
                        Name := 'Arial';
                        // FontStyle := 'Itálico';
                        // Bold := true;
                        // Size := DbGrid.Columns.Items[NumCol]
                        // .Font.Size;
                        end;

                        end; }
                    end;
                  ActiveWorkBook.SaveAs(FileName, OleVAriant(xlNormal), '', '',
                    false, false, xlNochange, xlUserResolution, false,
                    emptyparam, emptyparam, emptyparam, LCID);
                  Quit;
                finally
                  Disconnect;
                end;
              end;
          end;
      end;
  finally
    adotabela.Destroy;
  end;

end;

end.
