unit fFinAprop;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  OleServer, Menus, Grids, StdCtrls, ExtCtrls, // funcoes,  //,funcoespesq;
  Printers, funcoes_aprop, Db, ADODB, variants,
  QRCtrls, QRextra,QuickRpt,funcoes_aprop_extendida,
  funcoes_server, ExcelXP,funcoes_conversao;//

type
  TFrmFinAprop = class(TForm)
    Panel1: TPanel;
    LbPeriodo: TLabel;
    sgFinAprop: TStringGrid;
    MainMenu1: TMainMenu;
    Ferramentas1: TMenuItem;
    Reconstrua1: TMenuItem;
    ImprimeExtrato1: TMenuItem;
    ExportapExcel1: TMenuItem;
    Sair1: TMenuItem;
    ExcelApplication1: TExcelApplication;
    OpenDialog1: TOpenDialog;
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure Reconstrua1Click(Sender: TObject);
    procedure Sair1Click(Sender: TObject);
    procedure FormKeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);
    procedure ExportapExcel1Click(Sender: TObject);
    procedure ImprimeExtrato1Click(Sender: TObject);
    procedure RelatorioSintetico;
    procedure RelatorioGerencial;
   // function PesquiseSintetico : Boolean;
    procedure FormCreate(Sender: TObject);
  private
    Primeira : boolean;
    { Private declarations }
  public
      ListAprop : TStrings;
      Data1Fin, DAta2Fin : TDateTime;
      TipoRelatorio : integer;
      tblRelSint : TAdoDataSet;
//
    { Public declarations }
  end;



TObjSint = Class(TObject)
 Conta : String;
 Tipo :  string;
 Entrada : Currency;
 Saida : Currency;
 SubConta : TStrings;
end;

//Function Relat_sintetico: TStrings;

var
  FrmFinAprop: TFrmFinAprop;






implementation

uses  fqrGeral,u_dmadofinan;// DmTrabalho;

{$R *.DFM}




procedure TFrmFinAprop.Reconstrua1Click(Sender: TObject);
var
saldo, totent,totsai : currency;
diferenca : currency;
i,j : integer;
ind1,linhas,colunas ,z : integer;
ponto :Tpoint;
ObjFinAprop : TObjFin_Aprop;

objReg : TObjREg;
RegCentro : TRegCentro;
RegEstoque : TRegEstoque;
RegMovFin : TRegMovFin;

begin

 if TipoRelatorio = 1 then
 begin
    RelatorioSintetico;
    exit;
 end;

 if TipoRelatorio = 5 then
 begin
    RelatorioGerencial;
    exit;
 end;


 if Data1Fin <> Data2Fin then

    lbPeriodo.Caption := DataExtendida(Data1Fin) + '  a  '+ DataExtendida(Data2Fin)
 else
    lbPeriodo.Caption := DataExtendida(Data1Fin);



   with SgFinAprop do
   begin    // relatorio analitico;
     ponto := GetAveCharSize(Canvas);
     for ind1 := 0 to RowCount - 1 do
           Rows[ind1].Clear;
     for ind1 := 0 to ColCount - 1 do
          Cols[ind1].Clear;

     ColCount := 4+2+3+1+1+1;


     RowCount := 2;
     if RowCOunt < 2 then rowcount := 2;
     FixedRows := 1;
     FixedCols := 1;

      // tam da coluna fixa
     ColWidths[0] := ponto.x;
      // Montagem do cabecário de 2 linhas
      // ind2
     Colunas := 1;
     linhas  := 0;
     Cells[colunas,linhas] :=  'Dta Pag';
     ColWidths[colunas] := 12 * ponto.x;
     INC(Colunas,1);

     Cells[colunas,linhas] :=  'Doc.Fisc';
     ColWidths[colunas] := 12 * ponto.x;

     INC(Colunas,1);

      { Cells[colunas,linhas] := 'Valor Pga(R$)';
       ColWidths[colunas] := 12* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
       Cells[colunas,linhas] := completestring(Canvas,Cells[colunas,0],ColWidths[colunas],false);
       INC(Colunas,1);}
     Cells[colunas,linhas] := '';
     ColWidths[colunas] := 1 * ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
       //Cells[colunas,linhas] := completestring(Canvas,Cells[colunas,0],ColWidths[colunas],false);
     INC(Colunas,1);


     Cells[colunas,linhas] :=  'Dta Apr.';
     ColWidths[colunas] := 12 * ponto.x;
     INC(Colunas,1);



     Cells[colunas,linhas] := 'Conta Apropriada ';
     ColWidths[colunas] := 33* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
     INC(Colunas,1);

     ColWidths[colunas] := 45* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
     Cells[colunas,linhas] := 'Descritivo';
     INC(Colunas,1);


     Cells[colunas,linhas] := 'Entradas';
     ColWidths[colunas] := 10* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
     Cells[colunas,linhas] := completestring(Canvas,Cells[colunas,0],ColWidths[colunas],false);
     INC(Colunas,1);

     Cells[colunas,linhas] := 'Saidas';
     ColWidths[colunas] := 10* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
     Cells[colunas,linhas] := completestring(Canvas,Cells[colunas,0],ColWidths[colunas],false);
     INC(Colunas,1);

     Cells[colunas,linhas] := 'Historico';
     ColWidths[colunas] := 50* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
     INC(Colunas,1);



     ColWidths[colunas] := 30* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
     Cells[colunas,linhas] := 'Obs.';
     INC(Colunas,1);

     Cells[colunas,linhas] := 'Vlr.Contabil';
     ColWidths[colunas] := 10* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
     Cells[colunas,linhas] := completestring(Canvas,Cells[colunas,0],ColWidths[colunas],false);
     INC(Colunas,1);



     (ListAprop as TStringList).sorted := true;

     linhas  := FixedRows;
     colunas := FixedCols;
     Saldo := 0;
     totent := 0;
     totsai := 0;

     for z := 0 to ListAprop.Count - 1 do
     begin
       ObjFinAprop := TObjFin_AProp(ListAprop.Objects[z]);

       if (RowCount-1) < linhas then RowCount := Linhas + 1 ;
       Cells[1,linhas] := datetostr(ObjFinAprop.Data);
       Cells[2,linhas] := ObjFinAprop.RegMovFin.DocFisc;
       if ObjFinAprop.ListObjReg.Count = 0 then
       begin
          Cells[5,linhas] := ObjFinAprop.RegMovFin.Conta;
          Cells[6,linhas] := ObjFinAprop.RegMovFin.Hist;
          if ObjFinAprop.Ent_Sai = 1 then
          begin
             //saldo := saldo + ObjFinAprop.RegMovFin.Valor;
             totEnt := totEnt + ObjFinAprop.RegMovFin.Valor;
             Cells[7,linhas] := CompleteString(Canvas,
                      floattostrf(ObjFinAprop.RegMovFin.Valor,ffnumber,12,2),ColWidths[7],false);
             Cells[8,linhas] := '';

          end
          else
          begin
            // saldo := saldo - ObjFinAprop.RegMovFin.Valor;
             totSai := totSai + ObjFinAprop.RegMovFin.Valor;
             Cells[8,linhas] := CompleteString(Canvas,
             floattostrf(ObjFinAprop.RegMovFin.Valor,ffnumber,12,2),ColWidths[8],false);
             Cells[7,linhas] := '';
           end;
          Cells[10,linhas] := ObjFinAprop.RegMovFin.obs;
          INC(linhas,1);
       end
       else
       begin
         diferenca := objFinAprop.RegMovFin.valor; // controla a diferenca entre (regcentro + regMovest) e regcontabil

         for i := 0 to ObjFinAprop.ListObjReg.Count - 1 do
         begin
           objReg := ObjFinAprop.ListObjReg[i];
           for j := 0 to ObjReg.ListReg.Count - 1 do
           begin
             if ObjReg.Aprop_Est = 1 then
             begin
                REgCentro := ObjReg.ListReg[j];
                if (RowCount-1) < linhas then RowCount := Linhas + 1 ;
                Cells[4,linhas] := datetostr(RegCentro.Data);
                Cells[5,linhas] :=  SetorDesc(RegCentro.Setor);
                if RegCentro.Centro <> '' then
                   Cells[5,linhas] := Cells[5,linhas] + '  Centro:' + RegCentro.Centro;
                Cells[6,linhas] :=  ModeloDesc(RegCentro.NUM) + ' - '+ ServicoDesc(RegCentro.CODSER);
                Cells[6,linhas] := Cells[6,linhas] + '/'+Uppercase(TipoMovDesc(RegCentro.Tipo));
              {  if RegCentro.Tipo = '1' then Cells[6,linhas] := Cells[6,linhas] + '/SERVIÇOS';
                if RegCentro.Tipo = '2' then Cells[6,linhas] := Cells[6,linhas] + '/INSUMOS/MAT.';
                if RegCentro.Tipo = '3' then Cells[6,linhas] := Cells[6,linhas] + 'OUTROS';}

                diferenca := diferenca - RegCentro.ValorCalc;

                if ObjFinAprop.Ent_Sai = 1 then
                begin
                 //  saldo := saldo + RegCentro.ValorCalc;

                   totEnt := totEnt + RegCentro.ValorCalc;
                   Cells[7,linhas] := CompleteString(Canvas,
                      floattostrf(RegCentro.ValorCalc,ffnumber,12,2),ColWidths[7],false);
                   Cells[8,linhas] := '';

                end
                else
                begin
                   //saldo := saldo - RegCentro.ValorCalc;
                   totSai := totSai + RegCentro.ValorCalc;
                   Cells[8,linhas] := CompleteString(Canvas,
                    floattostrf(RegCentro.ValorCalc,ffnumber,12,2),ColWidths[8],false);
                   RegCentro.ValorCalc := RegCentro.ValorCalc ;
                   Cells[7,linhas] := '';
                end;
                Cells[9,linhas] :=  RegCentro.Historico;

                INC(linhas,1);
             end
             else
             if ObjReg.Aprop_Est = 2 then
             begin
                REgEstoque := ObjReg.ListReg[j];

                if (RowCount-1) < linhas then RowCount := Linhas + 1 ;
                Cells[4,linhas] := datetostr(RegEstoque.Data);

                if regEstoque.SETOR <> '' then
                begin
                   Cells[5,linhas] := 'Almox.:'+RegEstoque.DEPOSITO + trim(SetorDesc(RegEstoque.Setor));
                   if RegEstoque.Centro <> '' then
                      Cells[5,linhas] := Cells[5,linhas] + 'Centro:' + RegEstoque.Centro;
                   Cells[6,linhas] :=  ModeloDesc(RegEstoque.NUM_MOD) + ' - '+ ServicoDesc(RegEstoque.CODSER);
                end
                else
                begin
                   Cells[5,linhas] :=  'Almox.:'+RegEstoque.DEPOSITO ;
                    Cells[6,linhas] :=  EstoqueDesc(RegEstoque.Item);
                end;

                diferenca := diferenca - RegEstoque.ValorCalc;

                if ObjFinAprop.Ent_Sai = 1 then
                begin
                // saldo := saldo + RegEstoque.ValorCalc;
                  Cells[7,linhas] := CompleteString(Canvas,
                    floattostrf(RegEstoque.ValorCalc,ffnumber,12,2),ColWidths[7],false);
                  TotEnt := TotEnt + RegEstoque.ValorCalc;
                  Cells[8,linhas] := '';
                end
                else
                begin
                  // saldo := saldo - RegEstoque.ValorCalc;
                   Cells[8,linhas] := CompleteString(Canvas,
                    floattostrf(RegEstoque.ValorCalc,ffnumber,12,2),ColWidths[8],false);
                   TotSai := TotSai + RegEstoque.ValorCalc;
                   Cells[7,linhas] := '';
                end;
                Cells[9,linhas] :=  RegCentro.Historico;
                INC(linhas,1);
             end
           end;
         end;

         if (diferenca <> 0)   then // controla a diferenca entre (regcentro + regMovest) e regcontabil
         begin
           Cells[4,linhas] := '';
           Cells[5,linhas] :=  'Parcela Só Apropriada no Contábil:';
           Cells[6,linhas] :=  '';
           if ObjFinAprop.Ent_Sai = 1 then
           begin
               Cells[7,linhas] := CompleteString(Canvas,
                     floattostrf(Diferenca,ffnumber,12,2),ColWidths[7],false);
               TotEnt := TotEnt + Diferenca;
               Cells[8,linhas] := '';
           end
           else
           begin
             Cells[8,linhas] := CompleteString(Canvas,
                     floattostrf(Diferenca,ffnumber,12,2),ColWidths[8],false);
             TotSai := TotSai + Diferenca;
             Cells[7,linhas] := '';
           end;
           INC(linhas,1);
           if (diferenca > 1) or (diferenca < -1) then
           for i := 0 to ObjFinAprop.ListObjReg.Count - 1 do
           begin
             objReg := ObjFinAprop.ListObjReg[i];
             for j := 0 to ObjReg.ListReg.Count - 1 do
             begin
               if ObjReg.Aprop_Est = 3 then
               begin
                  REgMovFin := ObjReg.ListReg[j];
                  if (RowCount-1) < linhas then RowCount := Linhas + 1 ;
                  Cells[4,linhas] := datetostr(RegMovFin.Data);
                  Cells[5,linhas] :=  'Contabil.:'+RegMovFin.Conta;
                  Cells[6,linhas] :=  RegMovFin.HIST;

                  if ObjFinAprop.Ent_Sai = 1 then
                  begin
                    Cells[11,linhas] := CompleteString(Canvas,
                     floattostrf(RegMovFin.ValorCalc,ffnumber,12,2),ColWidths[7],false);
              //   TotEnt := TotEnt + RegMovFin.ValorCalc;
                    Cells[8,linhas] := '';
                  end
                  else
                  begin
                    Cells[11,linhas] := CompleteString(Canvas,
                     floattostrf(RegMovFin.ValorCalc,ffnumber,12,2),ColWidths[8],false);
                // TotSai := TotSai + RegMovFin.ValorCalc;
                    Cells[7,linhas] := '';
                  end;
                  INC(linhas,1);
               end;
             end;
           end;
         end;
       end;
     end;
     if (totent <> 0) or (totSai <> 0) then
       begin
          INC(linhas,1);
          if (RowCount-1) < linhas then RowCount := Linhas + 1 ;
          Cells[6,linhas] := 'Totais Entradas e Saidas ';
          Cells[7,linhas] := CompleteString(Canvas,
              floattostrf(TotEnt,ffnumber,12,2),ColWidths[7],false);
          Cells[8,linhas] := CompleteString(Canvas,
                     floattostrf(TotSai,ffnumber,12,2),ColWidths[8],false);
       end;
   end;

{   end
   else
   begin  // relatorio Sintetico









   end;}

   SgFinAprop.SetFocus;






end;


Procedure TFrmFinAprop.RelatorioSintetico;

function EUnicoTipoMov(oTable:TAdoDataSet;tsetor,tcentro,tnum,tcodser:string):Boolean;
var
 BMark : TBookMark;
begin
   result := true;
   with oTable do
   begin
     //bMark := GetBookMark;
     next;
     if (not eof and  (tsetor = Fieldbyname('SETOR').asString) and
         (tcentro = Fieldbyname('CENTRO').asString) and
          (tnum = Fieldbyname('NUM_MOD').asString) and
          (tcodser = Fieldbyname('CODSER').asString) and
          (not Fieldbyname('ICODSER').isnull)  ) then
        result := false;

    // GotoBookMark(BMark);
     if eof then
     begin
        prior;
        next;
     end
     else
       prior;

     if (result = false) then
     begin
        exit;
     end;
     // é diferente

     Prior;
     if ( (tsetor = Fieldbyname('SETOR').asString) and
          (tcentro = Fieldbyname('CENTRO').asString) and
          (tnum = Fieldbyname('NUM_MOD').asString) and
          (tcodser = Fieldbyname('CODSER').asString) and
          (not Fieldbyname('ICODSER').isnull) ) then
          result := false;

     next;
   end;
end;

var
saldo, totent,totsai : currency;
diferenca : currency;
i,j : integer;
ind1,linhas,colunas ,z : integer;
ponto :Tpoint;
tsetor, tcentro, tnum , tcodser, ttipomov : string;
obj : TObjSint;

begin

  obj := TObjSint.Create;
  if Data1Fin <> Data2Fin then

    lbPeriodo.Caption := DataExtendida(Data1Fin) + '  a  '+ DataExtendida(Data2Fin)
 else
    lbPeriodo.Caption := DataExtendida(Data1Fin);



with SgFinAprop do
begin    // relatorio analitico;

  ponto := GetAveCharSize(Canvas);
  for ind1 := 0 to RowCount - 1 do
       Rows[ind1].Clear;
  for ind1 := 0 to ColCount - 1 do
       Cols[ind1].Clear;

  ColCount := 4+2;

  RowCount := 2;
  if RowCOunt < 2 then rowcount := 2;
     FixedRows := 1;
   FixedCols := 1;

      // tam da coluna fixa
    ColWidths[0] := ponto.x;
      // Montagem do cabecário de 2 linhas
      // ind2
     Colunas := 1;
     linhas  := 0;
     Cells[colunas,linhas] :=  'Peq.Empresa / Centros';
     ColWidths[colunas] := 35 * ponto.x;



     INC(Colunas,1);
     Cells[colunas,linhas] :=  'Modelos / Eventos';
     ColWidths[colunas] := 45 * ponto.x;

     INC(Colunas,1);
     Cells[colunas,linhas] := 'Entradas';
     ColWidths[colunas] := 10* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
     Cells[colunas,linhas] := completestring(Canvas,Cells[colunas,0],ColWidths[colunas],false);

     INC(Colunas,1);
     Cells[colunas,linhas] := 'Saidas';
     ColWidths[colunas] := 10* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
     Cells[colunas,linhas] := completestring(Canvas,Cells[colunas,0],ColWidths[colunas],false);

     INC(Colunas,1);
     Cells[colunas,linhas] := ' Saldos';
     ColWidths[colunas] := 10* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
     Cells[colunas,linhas] := completestring(Canvas,Cells[colunas,0],ColWidths[colunas],false);


     linhas  := FixedRows;
     colunas := FixedCols;
     Saldo := 0;
     totent := 0;
     totsai := 0;

    // tsetor := '';
     with TblRelSint do
     begin
        Active := true;
        first;
        while not eof do
        begin
          if (RowCount-1) < linhas then RowCount := Linhas + 1;

          if FieldByName('ORIGEM').asInteger = 0 then
          begin
              Cells[1,linhas] := FieldByName('CONTA').asString;
              if FieldbyName('ENTRADA').asFloat <> 0 then
                 Cells[3,linhas] := CompleteString(Canvas,
                      FloattoStrf(FieldbyName('ENTRADA').asFloat,ffnumber,12,2),ColWidths[3],false);
              if FieldbyName('SAIDA').asFloat <> 0 then
                Cells[4,linhas] := CompleteString(Canvas,
                      FloattoStrf(FieldbyName('SAIDA').asFloat,ffnumber,12,2),ColWidths[4],false);

              totent := totEnt + FieldbyName('ENTRADA').asFloat;
              totsai := totsai + FieldbyName('SAIDA').asFloat;
              Inc(Linhas,1);
              next;
          end
          else
          begin
             if (FieldByName('ORIGEM').asInteger = 1) or
                 ( (FieldByName('ORIGEM').asInteger = 2) and
                  (not FieldbyName('SETOR').isnull ) )
                       then
             begin

                 tsetor := FieldByName('SETOR').asString;
                 tcentro := '';
                 tnum := '';
                 tcodser := '';
                 ttipomov := '';
                 while not eof and (tsetor = FieldByName('SETOR').asString) do
                 begin
                    if  FieldByName('SETOR').isNull
                       and FieldByName('CENTRO').isNull
                      and FieldByName('NUM_MOD').isNull
                       and FieldByName('CODSER').isNull
                       and FieldByName('ICODSER').isNull then
                   begin
                     next;
                     continue;
                   end;

                   if not FieldByName('SETOR').isNull
                      and FieldByName('CENTRO').isNull
                      and FieldByName('NUM_MOD').isNull
                       and FieldByName('CODSER').isNull
                       and FieldByName('ICODSER').isNull then
                   begin

                      if (FieldByName('ORIGEM').asInteger = 2)  then
                         Cells[1,linhas] := '   - '+'Almoxarifado/Setor:'+FieldByName('SETOR').asString
                      else
                         Cells[1,linhas] := SetorDesc(FieldByName('SETOR').asString);
                       totent := totEnt + FieldbyName('ENTRADA').asFloat;
                       totsai := totsai + FieldbyName('SAIDA').asFloat;
                       Cells[2,linhas] := '';
                       Cells[3,linhas] := '';
                       Cells[4,linhas] := '';
                       Objects[1,linhas] := obj;
                      if (FieldbyName('ENTRADA').asFloat <> 0) or
                         (FieldbyName('SAIDA').asFloat <> 0) then
                         Cells[5,linhas] := CompleteString(Canvas,
                             FloattoStrf((FieldbyName('SAIDA').asFloat - FieldbyName('ENTRADA').asFloat),ffnumber,12,2),ColWidths[5],false);
                       inc(Linhas,1);
                      next;
                      continue;
                   end;
                   if not FieldByName('SETOR').isNull
                      and (FieldByName('ORIGEM').asInteger = 2)
                      and FieldByName('CENTRO').isNull
                      and FieldByName('NUM_MOD').isNull
                      and FieldByName('CODSER').isNull
                      and not FieldByName('ICODSER').isNull   then
                   begin
                      Cells[1,linhas] :=  '   - '+'Almoxarifado/Setor:'+FieldByName('SETOR').asString;
                      if FieldbyName('ENTRADA').asFloat <> 0 then
                        Cells[3,linhas] := CompleteString(Canvas,
                          FloattoStrf(FieldbyName('ENTRADA').asFloat,ffnumber,12,2),ColWidths[3],false);
                       if FieldbyName('SAIDA').asFloat <> 0 then
                         Cells[4,linhas] := CompleteString(Canvas,
                         FloattoStrf(FieldbyName('SAIDA').asFloat,ffnumber,12,2),ColWidths[4],false);
                      inc(Linhas,1);
                      next;
                      continue;
                   end;
                   if  not FieldByName('CENTRO').isNull
                      and FieldByName('NUM_MOD').isNull
                      and FieldByName('CODSER').isNull
                      and FieldByName('ICODSER').isNull   then
                   begin
                       Cells[1,linhas] := '   - '+GlebaDesc(FieldByName('CENTRO').asString);
                       if (FieldbyName('ENTRADA').asFloat <> 0) or
                         (FieldbyName('SAIDA').asFloat <> 0) then
                         Cells[5,linhas] := CompleteString(Canvas,
                             FloattoStrf((FieldbyName('SAIDA').asFloat - FieldbyName('ENTRADA').asFloat),ffnumber,12,2),ColWidths[7],false);
                       tcentro := FieldByName('CENTRO').asString;
                       inc(Linhas,1);
                       next;
                       continue;

                   end;
                   if not FieldByName('NUM_MOD').isNull
                    and FieldByName('CODSER').isNull  and FieldByName('ICODSER').isNull then
                   begin
                      Cells[2,linhas] :=  ModeloDesc(FieldByName('NUM_MOD').asString);
                      tnum := FieldByName('NUM_MOD').asString;
                      if FieldbyName('ENTRADA').asFloat <> 0 then
                        Cells[3,linhas] := CompleteString(Canvas,
                          FloattoStrf(FieldbyName('ENTRADA').asFloat,ffnumber,12,2),ColWidths[3],false);
                       if FieldbyName('SAIDA').asFloat <> 0 then
                         Cells[4,linhas] := CompleteString(Canvas,
                         FloattoStrf(FieldbyName('SAIDA').asFloat,ffnumber,12,2),ColWidths[4],false);
                      inc(Linhas,1);
                      next;
                      continue;
                   end;
                   if not FieldByName('CODSER').isNull
                     and FieldByName('ICODSER').isNull then
                   begin
                      Cells[2,linhas] :=  '   - '+ServicoDesc(FieldByName('CODSER').asString);
                      tcodser := FieldByName('CODSER').asString;

                      if FieldbyName('ENTRADA').asFloat <> 0 then
                        Cells[3,linhas] := CompleteString(Canvas,
                               FloattoStrf(FieldbyName('ENTRADA').asFloat,ffnumber,12,2),ColWidths[3],false);
                      if FieldbyName('SAIDA').asFloat <> 0 then
                      Cells[4,linhas] := CompleteString(Canvas,
                           FloattoStrf(FieldbyName('SAIDA').asFloat,ffnumber,12,2),ColWidths[4],false);
                      inc(Linhas,1);
                      next;
                      continue;
                   end;
                   if not FieldByName('ICODSER').isNull then
                   begin
                      ttipomov := inttostr(FieldByName('ICODSER').asInteger);
                      if EUnicoTipoMov(TblRelSint,FieldByName('SETOR').asString,FieldByName('CENTRO').asString,
                           FieldByName('NUM_MOD').asString,FieldByName('CODSER').asString) then
                      begin
                         ttipomov := inttostr(FieldByName('ICODSER').asInteger);
                         Dec(linhas,1);
                         Cells[2,linhas] := Cells[2,linhas]+' ('+TipoMovDesc(FieldByName('ICODSER').asInteger)+')';


                      end
                      else
                      begin
                         Cells[2,linhas] := '    ('+TipoMovDesc(FieldByName('ICODSER').asInteger)+')';
                         {if FieldByName('TIPOMOV').asString = '1' then Cells[2,linhas] := '    (Serviços)';
                         if FieldByName('TIPOMOV').asString = '2' then Cells[2,linhas] := '    (Insumos/Mat.)';
                         if FieldByName('TIPOMOV').asString = '3' then Cells[2,linhas] := '    (Outros)';
                         if FieldByName('TIPOMOV').asString = '4' then Cells[2,linhas] := '    (M.O.Rural)';
                         if FieldByName('TIPOMOV').asString = '5' then Cells[2,linhas] := '    (Encargos)';}

                         if FieldbyName('ENTRADA').asFloat <> 0 then
                             Cells[3,linhas] := CompleteString(Canvas,
                                 FloattoStrf(FieldbyName('ENTRADA').asFloat,ffnumber,12,2),ColWidths[3],false);
                         if FieldbyName('SAIDA').asFloat <> 0 then
                         Cells[4,linhas] := CompleteString(Canvas,
                           FloattoStrf(FieldbyName('SAIDA').asFloat,ffnumber,12,2),ColWidths[4],false);
                      end;
                      inc(Linhas,1);
                      next;
                   end;
                 end;


             end
             else
             begin
               Cells[1,linhas] := FieldByName('CONTA').asString;
               if FieldbyName('ENTRADA').asFloat <> 0 then
               Cells[3,linhas] := CompleteString(Canvas,
                  FloattoStrf(FieldbyName('ENTRADA').asFloat,ffnumber,12,2),ColWidths[3],false);
               if FieldbyName('SAIDA').asFloat <> 0 then
                  Cells[4,linhas] := CompleteString(Canvas,
                    FloattoStrf(FieldbyName('SAIDA').asFloat,ffnumber,12,2),ColWidths[4],false);
               totent := totEnt + FieldbyName('ENTRADA').asFloat;
               totsai := totsai + FieldbyName('SAIDA').asFloat;
               Inc(Linhas,1);
               next;
             end;
          end;


        end;
     end;

     if (totent <> 0) or (totSai <> 0) then
       begin
          INC(linhas,1);
          if (RowCount-1) < linhas then RowCount := Linhas + 1 ;
          Cells[1,linhas] := 'Totais Entradas e Saidas ';
          Cells[3,linhas] := CompleteString(Canvas,
              floattostrf(TotEnt,ffnumber,12,2),ColWidths[3],false);
          Cells[4,linhas] := CompleteString(Canvas,
                     floattostrf(TotSai,ffnumber,12,2),ColWidths[4],false);
       end;
end;




end;


Procedure TFrmFinAprop.RelatorioGerencial;

{function EUnicoTipoMov(oTable:TTable;tsetor,tcentro,tnum,tcodser:string):Boolean;
var
 BMark : TBookMark;
begin
   result := true;
   with oTable do
   begin
     //bMark := GetBookMark;
     next;
     if (not eof and  (tsetor = Fieldbyname('SETOR').asString) and
         (tcentro = Fieldbyname('CENTRO').asString) and
          (tnum = Fieldbyname('NUM_MOD').asString) and
          (tcodser = Fieldbyname('CODSER').asString) and
          (not Fieldbyname('ICODSER').isnull)  ) then
        result := false;

    // GotoBookMark(BMark);
     if eof then
     begin
        prior;
        next;
     end
     else
       prior;

     if (result = false) then
     begin
        exit;
     end;
     // é diferente

     Prior;
     if ( (tsetor = Fieldbyname('SETOR').asString) and
          (tcentro = Fieldbyname('CENTRO').asString) and
          (tnum = Fieldbyname('NUM_MOD').asString) and
          (tcodser = Fieldbyname('CODSER').asString) and
          (not Fieldbyname('ICODSER').isnull) ) then
          result := false;

     next;
   end;
end;
 }
var
saldo, totent,totsai : currency;
diferenca : currency;
i,j : integer;
ind1,linhas,colunas ,z : integer;
ponto :Tpoint;
tsetor, tcentro, tnum , tcodser, ttipomov : string;
obj : TObjSint;

begin

 { obj := TObjSint.Create;
  if Data1Fin <> Data2Fin then

    lbPeriodo.Caption := DataExtendida(Data1Fin) + '  a  '+ DataExtendida(Data2Fin)
 else
    lbPeriodo.Caption := DataExtendida(Data1Fin);



with SgFinAprop do
begin    //

  ponto := GetAveCharSize(Canvas);
  for ind1 := 0 to RowCount - 1 do
       Rows[ind1].Clear;
  for ind1 := 0 to ColCount - 1 do
       Cols[ind1].Clear;

  ColCount := 4+2;

  RowCount := 2;
  if RowCOunt < 2 then rowcount := 2;
     FixedRows := 1;
   FixedCols := 1;

      // tam da coluna fixa
    ColWidths[0] := ponto.x;
      // Montagem do cabecário de 2 linhas
      // ind2
     Colunas := 1;
     linhas  := 0;
     Cells[colunas,linhas] :=  'Peq.Empresa / Centros';
     ColWidths[colunas] := 35 * ponto.x;



     INC(Colunas,1);
     Cells[colunas,linhas] :=  'Modelos / Eventos';
     ColWidths[colunas] := 45 * ponto.x;

     INC(Colunas,1);
     Cells[colunas,linhas] := 'Trabalhadores(CLT)';
     ColWidths[colunas] := 20* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
     Cells[colunas,linhas] := completestring(Canvas,Cells[colunas,0],ColWidths[colunas],false);

     INC(Colunas,1);
     Cells[colunas,linhas] := 'Insumos Utilizados';
     ColWidths[colunas] := 20* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
     Cells[colunas,linhas] := completestring(Canvas,Cells[colunas,0],ColWidths[colunas],false);

     INC(Colunas,1);
     Cells[colunas,linhas] := 'Total Custo Direto';
     ColWidths[colunas] := 20* ponto.x; // Canvas.TextWidth(Cells[colunas,linhas])+4;
     Cells[colunas,linhas] := completestring(Canvas,Cells[colunas,0],ColWidths[colunas],false);


     linhas  := FixedRows;
     colunas := FixedCols;
     Saldo := 0;
     totent := 0;
     totsai := 0;

    // tsetor := '';
     with TblRelSint do
     begin
        Active := true;
        first;
        while not eof do
        begin
          if (RowCount-1) < linhas then RowCount := Linhas + 1;
          if (FieldByName('ORIGEM').asInteger = 1) or
              ( (FieldByName('ORIGEM').asInteger = 2) and
                 (not FieldbyName('SETOR').isnull ) )    then
          begin
              tsetor := FieldByName('SETOR').asString;
              tcentro := '';
              tnum := '';
              tcodser := '';
              ttipomov := '';
              while not eof and (tsetor = FieldByName('SETOR').asString) do
              begin
                    if  FieldByName('SETOR').isNull
                       and FieldByName('CENTRO').isNull
                      and FieldByName('NUM_MOD').isNull
                       and FieldByName('CODSER').isNull
                       and FieldByName('ICODSER').isNull then
               begin
                 next;
                 continue;
               end;
               if not FieldByName('SETOR').isNull
                   and FieldByName('CENTRO').isNull
                   and FieldByName('NUM_MOD').isNull
                    and FieldByName('CODSER').isNull
                    and FieldByName('ICODSER').isNull then
               begin
                  if (FieldByName('ORIGEM').asInteger = 2)  then
                      Cells[1,linhas] := '   - '+'Almoxarifado/Setor:'+FieldByName('SETOR').asString
                      else
                         Cells[1,linhas] := SetorDesc(FieldByName('SETOR').asString);
                       totent := totEnt + FieldbyName('ENTRADA').asFloat;
                       totsai := totsai + FieldbyName('SAIDA').asFloat;
                       Cells[2,linhas] := '';
                       Cells[3,linhas] := '';
                       Cells[4,linhas] := '';
                       Objects[1,linhas] := obj;
                      if (FieldbyName('ENTRADA').asFloat <> 0) or
                         (FieldbyName('SAIDA').asFloat <> 0) then
                         Cells[5,linhas] := CompleteString(Canvas,
                             FloattoStrf((FieldbyName('SAIDA').asFloat - FieldbyName('ENTRADA').asFloat),ffnumber,12,2),ColWidths[5],false);
                       inc(Linhas,1);
                      next;
                      continue;
                   end;
                   if not FieldByName('SETOR').isNull
                      and (FieldByName('ORIGEM').asInteger = 2)
                      and FieldByName('CENTRO').isNull
                      and FieldByName('NUM_MOD').isNull
                      and FieldByName('CODSER').isNull
                      and not FieldByName('ICODSER').isNull   then
                   begin
                      Cells[1,linhas] :=  '   - '+'Almoxarifado/Setor:'+FieldByName('SETOR').asString;
                      if FieldbyName('ENTRADA').asFloat <> 0 then
                        Cells[3,linhas] := CompleteString(Canvas,
                          FloattoStrf(FieldbyName('ENTRADA').asFloat,ffnumber,12,2),ColWidths[3],false);
                       if FieldbyName('SAIDA').asFloat <> 0 then
                         Cells[4,linhas] := CompleteString(Canvas,
                         FloattoStrf(FieldbyName('SAIDA').asFloat,ffnumber,12,2),ColWidths[4],false);
                      inc(Linhas,1);
                      next;
                      continue;
                   end;
                   if  not FieldByName('CENTRO').isNull
                      and FieldByName('NUM_MOD').isNull
                      and FieldByName('CODSER').isNull
                      and FieldByName('ICODSER').isNull   then
                   begin
                       Cells[1,linhas] := '   - '+GlebaDesc(FieldByName('CENTRO').asString,dmtrab);
                       if (FieldbyName('ENTRADA').asFloat <> 0) or
                         (FieldbyName('SAIDA').asFloat <> 0) then
                         Cells[5,linhas] := CompleteString(Canvas,
                             FloattoStrf((FieldbyName('SAIDA').asFloat - FieldbyName('ENTRADA').asFloat),ffnumber,12,2),ColWidths[7],false);
                       tcentro := FieldByName('CENTRO').asString;
                       inc(Linhas,1);
                       next;
                       continue;

                   end;
                   if not FieldByName('NUM_MOD').isNull
                    and FieldByName('CODSER').isNull  and FieldByName('ICODSER').isNull then
                   begin
                      Cells[2,linhas] :=  ModeloDesc(FieldByName('NUM_MOD').asString);
                      tnum := FieldByName('NUM_MOD').asString;
                      if FieldbyName('ENTRADA').asFloat <> 0 then
                        Cells[3,linhas] := CompleteString(Canvas,
                          FloattoStrf(FieldbyName('ENTRADA').asFloat,ffnumber,12,2),ColWidths[3],false);
                       if FieldbyName('SAIDA').asFloat <> 0 then
                         Cells[4,linhas] := CompleteString(Canvas,
                         FloattoStrf(FieldbyName('SAIDA').asFloat,ffnumber,12,2),ColWidths[4],false);
                      inc(Linhas,1);
                      next;
                      continue;
                   end;
                   if not FieldByName('CODSER').isNull
                     and FieldByName('ICODSER').isNull then
                   begin
                      Cells[2,linhas] :=  '   - '+ServicoDesc(FieldByName('CODSER').asString);
                      tcodser := FieldByName('CODSER').asString;

                      if FieldbyName('ENTRADA').asFloat <> 0 then
                        Cells[3,linhas] := CompleteString(Canvas,
                               FloattoStrf(FieldbyName('ENTRADA').asFloat,ffnumber,12,2),ColWidths[3],false);
                      if FieldbyName('SAIDA').asFloat <> 0 then
                      Cells[4,linhas] := CompleteString(Canvas,
                           FloattoStrf(FieldbyName('SAIDA').asFloat,ffnumber,12,2),ColWidths[4],false);
                      inc(Linhas,1);
                      next;
                      continue;
                   end;
                   if not FieldByName('ICODSER').isNull then
                   begin
                      ttipomov := inttostr(FieldByName('ICODSER').asInteger);
                      if EUnicoTipoMov(TblRelSint,FieldByName('SETOR').asString,FieldByName('CENTRO').asString,
                           FieldByName('NUM_MOD').asString,FieldByName('CODSER').asString) then
                      begin
                         ttipomov := inttostr(FieldByName('ICODSER').asInteger);
                         Dec(linhas,1);
                         Cells[2,linhas] := Cells[2,linhas]+' ('+TipoMovDesc(FieldByName('ICODSER').asInteger)+')';


                      end
                      else
                      begin
                         Cells[2,linhas] := '    ('+TipoMovDesc(FieldByName('ICODSER').asInteger)+')';
                         //if FieldByName('TIPOMOV').asString = '1' then Cells[2,linhas] := '    (Serviços)';
                        // if FieldByName('TIPOMOV').asString = '2' then Cells[2,linhas] := '    (Insumos/Mat.)';
                        // if FieldByName('TIPOMOV').asString = '3' then Cells[2,linhas] := '    (Outros)';
                        // if FieldByName('TIPOMOV').asString = '4' then Cells[2,linhas] := '    (M.O.Rural)';
                        // if FieldByName('TIPOMOV').asString = '5' then Cells[2,linhas] := '    (Encargos)';

                         if FieldbyName('ENTRADA').asFloat <> 0 then
                             Cells[3,linhas] := CompleteString(Canvas,
                                 FloattoStrf(FieldbyName('ENTRADA').asFloat,ffnumber,12,2),ColWidths[3],false);
                         if FieldbyName('SAIDA').asFloat <> 0 then
                         Cells[4,linhas] := CompleteString(Canvas,
                           FloattoStrf(FieldbyName('SAIDA').asFloat,ffnumber,12,2),ColWidths[4],false);
                      end;
                      inc(Linhas,1);
                      next;
                   end;
                 end;


             end
             else
             begin
               Cells[1,linhas] := FieldByName('CONTA').asString;
               if FieldbyName('ENTRADA').asFloat <> 0 then
               Cells[3,linhas] := CompleteString(Canvas,
                  FloattoStrf(FieldbyName('ENTRADA').asFloat,ffnumber,12,2),ColWidths[3],false);
               if FieldbyName('SAIDA').asFloat <> 0 then
                  Cells[4,linhas] := CompleteString(Canvas,
                    FloattoStrf(FieldbyName('SAIDA').asFloat,ffnumber,12,2),ColWidths[4],false);
               totent := totEnt + FieldbyName('ENTRADA').asFloat;
               totsai := totsai + FieldbyName('SAIDA').asFloat;
               Inc(Linhas,1);
               next;
             end;
          end;


        end;
     end;

     if (totent <> 0) or (totSai <> 0) then
       begin
          INC(linhas,1);
          if (RowCount-1) < linhas then RowCount := Linhas + 1 ;
          Cells[1,linhas] := 'Totais Entradas e Saidas ';
          Cells[3,linhas] := CompleteString(Canvas,
              floattostrf(TotEnt,ffnumber,12,2),ColWidths[3],false);
          Cells[4,linhas] := CompleteString(Canvas,
                     floattostrf(TotSai,ffnumber,12,2),ColWidths[4],false);
       end;
end;}




end;






procedure TFrmFinAprop.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
Action := CaFree;
end;


procedure TFrmFinAprop.Sair1Click(Sender: TObject);
begin
close;
end;

procedure TFrmFinAprop.FormKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
 if key = vk_escape then Close;
end;

procedure TFrmFinAprop.ExportapExcel1Click(Sender: TObject);
const
Letras : array[1..15] of char = ('A','B','C','D','E','F','G','H','I','J',
                                  'K','L','M','N','O');
//ColunasDouble = [7,8,9];

Incremento : integer = 33;
var
NumLinha, NumCol, i,j, inicial_col,inicial_lin : Integer;
LinhaStr,LinhaStr1 : String;
ColunasDouble : Array[7..9] of integer;
data1,data2 : TDateTime;
Ano,Mes,Dia : word;
igleba : integer;
Linhas, ncol : Integer;
Pagina, LocalLinha : Integer;
LCID : Integer;
pFileName,novoFileName : OleVAriant;
txls : string;
velhoCursor : TCursor;
ConteRegistros : Integer;
CanceleProcesso : Boolean;
ponto :Tpoint;
begin
  velhoCursor := Screen.Cursor;
  ConteRegistros := 0;
  Screen.Cursor := crHourGlass;
  for i := 7 to 9 do
     colunasdouble[i] := -2;
  if tiporelatorio = 1 then
  begin
     for i := 7 to 9 do
        colunasdouble[i] := i;
  end
  else
  begin
     for i := 7 to 8 do
        colunasdouble[i] := i;
  end;


  CanceleProcesso := false;
  ponto := GetAveCharSize(sgFinAprop.Canvas);
  inicial_col := 1;
  inicial_lin := 1;
with ExcelApplication1   do
begin
 try
  connect;
  LCID := GetUserDefaultLCID;
  txls :=   ExtractFilePAth(ParamStr(0))+'Aprop_'+  //trim(lbBanco.Caption)+
          DataExtendida(Data1Fin) + '_'+ DataExtendida(Data2Fin)+'.xls';

//  if FileExists(txls) = true then
  //    DeleteFile(txls);

  WorkBooks.Add(EmptyParam,LCID);


  linhas := inicial_lin;
  LinhaStr := IntToStr(linhas);
  numcol := inicial_col;
  for j := 1 to sgFinAprop.ColCount - 1 do
  begin
     Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].ColumnWidth :=
                   (sgFinAprop.ColWidths[j] div ponto.x);
     inc(numCol);
  end;

//  INC(linhas);
  localLinha := 0;

  LinhaStr := IntToStr(linhas);
  for i := 1 to sgFinAprop.RowCount - 1 do
  begin
       // cabeçalho
     if LocalLinha = 0 then
     begin
          // titulo geral
       numcol := 1;
     //  Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Font.Size := 12;
      // INC(Linhas);
       LinhaStr := IntToStr(linhas);
         // numcol := 3;
       Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Font.Size := 12;
       Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
          'Apropriações Periodo '+DataExtendida(Data1Fin) + ' a '+ DataExtendida(Data2Fin);


       INC(Linhas);
       LinhaStr := IntToStr(linhas);
          // Ponha o Cabeçalho que é a linha zero do seu stringGrid
       numcol := inicial_col;
       for j := 1 to sgFinAprop.ColCount - 1 do
       begin
           Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                  sgFinAprop.Cells[j,0];
             Inc(Numcol,1);
       end;
          // formate a linha de cabecalho
       with Range[Letras[inicial_col]+LinhaStr,Letras[numcol]+LinhaStr] do
       begin
              Borders[xlDiagonalDown].LineStyle := xlNone;
              Borders[xlDiagonalUp].LineStyle := xlNone;
              Borders[xlEdgeTop].LineStyle := xlNone;
              Borders[xlEdgeBottom].LineStyle := xlNone;
              With Borders[xlEdgeBottom] do begin
                 LineStyle := xlDouble;
                 Weight := xlThin;
                 ColorIndex := xlAutomatic;
              end;
              With Borders[xlEdgeTop] do begin
                 LineStyle := xlDouble;
                 Weight := xlThin;
                 ColorIndex := xlAutomatic;
              end;
       end;
     end;
     inc(linhas);
     INC(LocalLinha);
     LinhaStr := IntToStr(linhas);
     numcol := Inicial_col;
     for j := 1 to sgFinAprop.ColCount - 1 do
     begin
       if not colunaValida(ColunasDouble,j) then
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                  sgFinAprop.Cells[j,i]
       else
       begin
          if sgFinAprop.Cells[j,i] <> '' then
             Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                   checkstrtofloat(trim(sgFinAprop.Cells[j,i]));
       end;
       Inc(Numcol,1);
     end;
     if ((i+1) <  sgFinAprop.RowCount) and  (sgFinAprop.Objects[1,(i+1)] <> nil   ) then
     begin
        while LocalLinha < (Incremento + 1) do
        begin
           Inc(linhas,1);
           Inc(Locallinha,1);
        end;
     end;
     if   (LocalLinha > Incremento) then
     begin
            // formatar bordas das celulas
          ConteRegistros := 0;
         // inc(linhas);
      {    LinhaStr := IntToStr(linhas);
          for numcol := inicial_col to sgFinAprop.ColCount - 1  do
          with Range[Letras[numcol]+inttostr(Linhas-(LocalLinha+1)),Letras[numcol]+LinhaStr] do
          begin
              Borders[xlDiagonalDown].LineStyle := xlNone;
              Borders[xlDiagonalUp].LineStyle := xlNone;
             With Borders[xlEdgeLeft] do begin
                LineStyle := xlContinuous;
                Weight := xlThin;
                ColorIndex := xlAutomatic;
             end;
          end;

          numcol := inicial_col;
          with Range[Letras[numcol]+LinhaStr,Letras[numcol+(sgFinAprop.ColCount-1)]+LinhaStr] do
          begin
              Borders[xlDiagonalDown].LineStyle := xlNone;
              Borders[xlDiagonalUp].LineStyle := xlNone;
              Borders[xlEdgeTop].LineStyle := xlNone;
              Borders[xlEdgeBottom].LineStyle := xlNone;
             With Borders[xlEdgeBottom] do begin
                LineStyle := xlDouble;
                Weight := xlThin;
                ColorIndex := xlAutomatic;
             end;
             With Borders[xlEdgeTop] do begin
                LineStyle := xlDouble;
                Weight := xlThin;
                ColorIndex := xlAutomatic;
             end;
          end;}
          localLinha := 0;
          // Lançar as impressões digitais

          linhas := linhas + 1;
          LinhaStr := IntToStr(linhas);

     end;

  end;
  // no cabeçalho totais gerais
 { LinhaStr := IntToStr(1);

  numcol := 1;
  Range[Letras[numcol]+'1',Letras[numcol]+'1'].Value :=
        'TOTAIS GERAIS DA FOLHA';
  numcol := 6;
  Range[Letras[numcol]+LinhaStr,Letras[numcol+3]+LinhaStr].NumberFormat := '#.##0,00_);(#.##0,00)';

  numcol := 7;
  Range[Letras[numcol]+'1',Letras[numcol]+'1'].Value :=
               VarArrayOf([totBruto]);

  numcol := 8;
  Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value :=
                    VarArrayOf([(totBruto-totLiq)]);

  numcol := 9;
  Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value :=
                    VarArrayOf([totLiq]);
  }


  pFileNAme := txls;
  oPenDialog1.FileName := txls;
  if OpenDialog1.Execute then
  begin
    txls :=  oPenDialog1.FileName;
    if FileExists(txls) = true then   DeleteFile(txls);
    pFileNAme := txls;

    ActiveWorkBook.SaveAs(PFileName,EmptyParam,EmptyParam,EmptyParam,false,false,xlExclusive,
            EmptyPAram,true,EmptyParam,EmptyParam,EmptyParam,LCID);
  end
  else
     ActiveWorkBook.Close(false,EmptyParam,EmptyParam,LCID);

 // ActiveWorkBook.SaveAs( PFileName,EmptyParam,EmptyParam,EmptyParam,false,false,xlExclusive,
   //         EmptyPAram,true,EmptyParam,EmptyParam,LCID);
  Quit;
  finally

    screen.Cursor := velhoCursor;

 // self.Visible := true;
    Disconnect;
  end;
end;

end;







procedure TFrmFinAprop.ImprimeExtrato1Click(Sender: TObject);
const
ColunasDouble = [7,8];
var
i ,j, z, g, y : integer;
tlinha , tcampo, tempresa: string;

posicao,tamanholabel, posicao_inicial, tamanho  : integer;
ponto :Tpoint;


begin

tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';
{$ifndef MLSA}
  tempresa := 'Fazendas Reunidas Vale do Juliana';
{$endif}

 posicao := 0;
 posicao_inicial := sgFinAprop.Left+ 1;

Application.CreateForm(TFrmQrGeral,FrmQrGeral);

{$ifndef QR}



with frmQrGeral do begin
 qrLbEmpresa.Caption := tempresa;

 QrLbRelatorio.Caption := 'Apropriações '+ ' no Periodo de:'+lbPeriodo.Caption;

 ponto := GetAveCharSize(sgFinAprop.Canvas);
 QuickRep1.Font.Assign(sgFinAprop.Font);
 for z := 1 TO sgFinAprop.ColCount - 3 do
     posicao_inicial := (posicao_inicial + sgFinAprop.ColWidths[z] + 1);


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

 for j := 1 to sgFinAprop.ColCount - 3 do
 begin
   posicao := posicao + ponto.x;
   with TQRLabel.Create(frmQrGeral) do
   begin
     name := 'CLab'+inttostr(j);
     left := posicao;
     top := 2 + tamanholabel;
     Height := tamanholabel;
     width := sgFinAprop.ColWidths[j];
     parent := QRColuna;
     caption := trim(sgFinAprop.Cells[j,0]);
     if (j in ColunasDouble) then
        alignment := taRightJustify
     else
        alignment := taLeftJustify;
   end;
   posicao := posicao + sgFinAprop.ColWidths[j];     //sgFinAprop.ColWidths[j]; // + (incremento div 2);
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

 for j := 1 to sgFinAprop.ColCount - 3 do
 begin
   posicao := posicao + ponto.x;
   with TQRExpr.Create(frmQrGeral) do
   begin
     name := 'Expr'+inttostr(j);
     left := posicao;
     top := 0;
     Height := QRStrings.Height - 1;
     width := sgFinAprop.ColWidths[j];
     Expression := 'copy(QRStrings,'+inttostr(i)+','+inttostr(sgFinAprop.ColWidths[j] div ponto.x)+ ')';
     i := i + (sgFinAprop.ColWidths[j] div ponto.x);
     parent := QRStrings;
   end;
   posicao := posicao + sgFinAprop.ColWidths[j]; // + (incremento div 2);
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

  for i := 1 to sgFinAprop.RowCount - 3 do
  begin
    tlinha := '';
    for j := 1 to sgFinAprop.ColCount - 3 do
       begin
          tcampo := trim(sgFinAprop.Cells[j,i]);
          if   not (j in ColunasDouble)   then  // valores numéricos
          begin
             if (length(tcampo) > (sgFinAprop.ColWidths[j] div ponto.x) ) then
                tcampo := copy(tcampo,1,(sgFinAprop.ColWidths[j] div ponto.x) )
             else
                while (length(tcampo) < (sgFinAprop.ColWidths[j] div ponto.x)) do
                   tcampo := tcampo + ' ';
          end
          else
             while (length(tcampo) < (sgFinAprop.ColWidths[j] div ponto.x)) do
                tcampo := ' '+tcampo;
          tlinha := tlinha + tcampo;
       end;
       if tlinha <> '' then  QRStrings.Items.add(tlinha);
  end;
  QuickRep1.Page.Orientation := poLandsCAPE;
  QuickRep1.Preview;
end;
{$endif}
FrmQrGeral.Destroy;


end;





procedure TFrmFinAprop.FormCreate(Sender: TObject);
begin
windowstate := wsMinimized;
inherited;

end;

end.
