unit ListaPartilha;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, ExtCtrls, OleServer, Buttons, variants,
  Word2000, Excel2000, WordXP, ExcelXP, funcoes_conversao;//,funcoes;

type
  TFrmPartilha = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    Panel3: TPanel;
    StringGrid1: TStringGrid;
    SpeedButton1: TSpeedButton;
    ExcelApplication1: TExcelApplication;
    SaveDialog1: TSaveDialog;
    WordApplication1: TWordApplication;
    SpeedButton2: TSpeedButton;
    sbtnWord: TSpeedButton;
    procedure SpeedButton1Click(Sender: TObject);
    procedure SpeedButton2Click(Sender: TObject);
    procedure sbtnWordClick(Sender: TObject);
    procedure FormKeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);
    procedure FormActivate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
  private
    { Private declarations }
  public
    dataRelatorio : TDate;
    { Public declarations }
  end;
  function Limpe(tcampo:string):string;
var
  FrmPartilha: TFrmPartilha;

implementation

{$R *.DFM}

function Limpe(tcampo:string):string;
var
i : Integer;
begin

 if Pos('COCO',tcampo) <> 0 then
 begin
    result := tcampo;
    exit;
 end;
 i := Pos('(',tcampo);
 result := tcampo;
 if i > 1 then
    result := copy(tcampo,1,(i-1));

end;
procedure TFrmPartilha.SpeedButton1Click(Sender: TObject);
const
Letras : array[1..15] of char = ('A','B','C','D','E','F','G','H','I','J',
                                  'L','M','N','O','P');
var
  NumLinha, NumCol : Integer;
  LinhaStr : String;
  LCID : Integer;

begin
 with SaveDialog1 do begin
    FileName := '';
    Filter   := 'Documentos do Excel|*.XLS;Todos Arquivos|*.*';
    DefaultExt := 'XLS';
    title := 'Exportação para o Excel';
    if Execute then begin
       LCID := GetUserDefaultLCID;
       with ExcelApplication1 do begin
          connect;
          try
            visible[LCID] := true;
            Workbooks.Add(EmptyParam,LCID);

            for NumLinha := 0 To StringGrid1.RowCount -1do begin
               for numcol := StringGrid1.FixedCols to StringGrid1.ColCount-1 do begin
                   LinhaStr := IntToStr(Numlinha+1);
                   Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                                       VarArrayOf([StringGrid1.Cells[numcol,numlinha]]);
               end;
            end;
            //Range[Letras[1]+'1',Letras[StringGrid1.ColCount-1]+LinhaStr].AutoFormat(
                      //  xlRangeAutoFormat3DEffects2,True,true,true,True,true,true);

            ActiveWorkBook.SaveAs(FileName,OleVariant(xlNormal),
                     '','',False,False,xlNochange,xlUserResolution,False,
                     EmptyPAram, EmptyPAram,EmptyPAram,LCID);
            Quit;
          finally
            Disconnect;
          end;
       end;
    end;
  end;
end;

procedure TFrmPartilha.SpeedButton2Click(Sender: TObject);
var
pFileName,ConfirmConversions,ReadOnly : OleVAriant;
AddToRecentFiles, PasswordDocument,PasswordTemplate,Revert : OleVAriant;
WritePasswordDocument,WritePasswordTemplate,Format:OleVariant;
        SaveChanges: OleVariant;
What,Which,Name_, type_ : OleVariant;
RePlace : OleVariant;
DiretorioAtual,tdoc:string;
i, col,nLinhas :Integer;
velhoCursor : TCursor;
ListProd : TStringList;
tliteral : string;
begin

    velhoCursor := Screen.Cursor;
    Screen.Cursor := crHourGlass;
    DiretorioAtual := ExtractFilePAth(ParamStr(0));
    tdoc := DiretorioAtual+'RecibosPartilha'+formatDataArquivo(DataRelatorio)+'.DOC';
    //if Existstdoc
    if FileExists(tDOC) then
    begin
      if MessageDlg('Arquivo '+tdoc +' Existe.Deleta?' ,mtConfirmation,[mbOk],0) = mroK then
         DeleteFile(tDOC);

    end;
    try
      CopiaArquivos(DiretorioAtual +'DC1.DOC',tdoc);
    except
      Screen.cursor := VelhoCursor;
      ShowMessage('Feche o Documento no Word Primeiro');
      exit;
    end;
    begin
       ListProd := TStringList.Create;
       with WordApplication1 do
       begin
         connect;
         try
          pFileName := tdoc;
          ConfirmConversions := false;
          ReadOnly:=false;
          AddToRecentFiles:=False;
          PasswordDocument:='';
          PasswordTemplate:='';
          Revert:=False;
          WritePasswordDocument:='';
          WritePasswordTemplate:='';
          Format:= wdOpenFormatAuto;

          Documents.OpenOld(pFileName,
             ConfirmConversions,ReadOnly, AddToRecentFiles,
             PasswordDocument, PasswordTemplate,
             Revert,WritePasswordDocument,
             WritePasswordTemplate, Format);
          Selection.WholeStory;
          Selection.Cut;
          What := wdGoToPage;
          Which:=wdGoToNext;
          Name_ :='1';
          Selection.GoTo_(what,which,emptyparam,Name_);
          nLinhas := 0;
//          Selection.Paste;
          for i := StringGrid1.FixedRows to StringGrid1.RowCount - 2 do

          if copy(StringGrid1.Cells[2,i],1,8) <> 'Sem Parc' then
          begin
             if Nlinhas <> 0 then
             begin
                Type_:=wdPageBreak;
                Selection.InsertBreak(type_);
             end;
             Inc(nLinhas);
             if (nLinhas mod 2) <> 0  then
                Selection.Paste;

          end;
       What := wdGoToPage;
       Which:=wdGoToNext;
       Name_ :='1';
       Selection.GoTo_(what,which,emptyparam,Name_);
       for nLinhas := StringGrid1.FixedRows to StringGrid1.RowCount - 2 do
       begin
       if copy(StringGrid1.Cells[2,nLinhas],1,8) <> 'Sem Parc' then
       begin
          Replace :=wdReplaceOne;
          Selection.Find.ClearFormatting;
          Selection.Find.Replacement.ClearFormatting;
          With Selection.Find do
          begin
               Text := '[DATA]';
               Replacement.Text := datetostr(DataRelatorio);
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
          With Selection.Find do
          begin
               Text := '[GLEBA]';
               Replacement.Text := StringGrid1.Cells[1,nLinhas];
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
          With Selection.Find do
          begin
               Text := '[OUTORGANTE]';
               Replacement.Text := 'Fazendas Reunidas Vale do Juliana';
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
          With Selection.Find do
          begin
               Text := '[OUTORGADO]';
               Replacement.Text := StringGrid1.Cells[2,nLinhas];
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                    EmptyParam,
                    EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
          With Selection.Find do
          begin
               Text := '[PROD_DE]';
               Replacement.Text := '';
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);

          end;
          ListProd.Clear;
          col := 3;
          tliteral := '';
          while col < StringGrid1.ColCount do
          begin
              if checkstrtofloat(trim(StringGrid1.Cells[col+1,nlinhas])) <> 0 then
              begin
                 ListProd.Add(tliteral+ checkfloattostr((checkstrtofloat(trim(StringGrid1.Cells[col,nLinhas])) +
                   checkstrtofloat(trim(StringGrid1.Cells[col+1,nLinhas]))))
                   + '  '+ LowerCase(trim(StringGrid1.Cells[col,2])) +
                   ' de '+LowerCase(Limpe(StringGrid1.Cells[col,0])) );
                 tliteral := ', ';
              end;
              inc(col,2);
          end;
          for i := 0 to ListProd.Count - 1 do
          begin
              Selection.TypeText(ListProd.Strings[i]);
           //   Selection.TypeParagraph;
          end;

          With Selection.Find do
          begin
               Text := '[PRODUTO]';
               Replacement.Text := '';
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);
          end;
          ListProd.Clear;
          col := 3;
          while col < StringGrid1.ColCount do
          begin
                if checkstrtofloat(trim(StringGrid1.Cells[col+1,nLinhas])) <> 0 then begin
                   ListProd.Add(Limpe(StringGrid1.Cells[col,0]));
                 end;
              inc(col,2);
          end;
          for i := 0 to ListProd.Count - 1 do
          begin
              Selection.TypeText(ListProd.Strings[i]);
              Selection.TypeParagraph;
          end;

          With Selection.Find do
          begin
               Text := '[QUANT_PROP]';
               Replacement.Text := '';
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);
          end;
          ListProd.Clear;
          col := 3;
          while col < StringGrid1.ColCount do
          begin
                if checkstrtofloat(trim(StringGrid1.Cells[col+1,nLinhas])) <> 0 then begin
                   ListProd.Add( StringGrid1.Cells[col,nLinhas]
                      + '  '+ LowerCase(trim(StringGrid1.Cells[col,2])));
                 end;
              inc(col,2);
          end;
          for i := 0 to ListProd.Count - 1 do
          begin
              Selection.TypeText(ListProd.Strings[i]);
              Selection.TypeParagraph;
          end;

          With Selection.Find do
          begin
               Text := '[QUANT_PA]';
               Replacement.Text := '';
               Forward := True;
               Wrap := wdFindContinue; //Continue;
               Format := False;
               MatchCase := False;
               MatchWholeWord := False;
               MatchWildcards := False;
               MatchSoundsLike := False;
               MatchAllWordForms := False;
               ExecuteOld(emptyParam,
                     EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
                    EmptyParam,Replace);
          end;
          ListProd.Clear;
          col := 3;
          while col < StringGrid1.ColCount do
          begin
                if checkstrtofloat(trim(StringGrid1.Cells[col+1,nLinhas])) <> 0 then begin
                   ListProd.Add( StringGrid1.Cells[col+1,nLinhas]
                   + '  '+ LowerCase(trim(StringGrid1.Cells[col,2])));
                 end;
              inc(col,2);
          end;
          for i := 0 to ListProd.Count - 1 do
          begin
              Selection.TypeText(ListProd.Strings[i]);
              Selection.TypeParagraph;
          end;
       end;
       end;
         // PrintOut;
          SaveChanges := true;
          ActiveDocument.Close(SaveChanges,EmptyPAram,EmptyPAram);

          Quit;
          sbtnWord.Enabled := true;
         finally;
           Disconnect;
           Screen.cursor := VelhoCursor;
           if ListProd <> nil then ListProd.Destroy;
         end;
       end;
    end;

end;

procedure TFrmPartilha.sbtnWordClick(Sender: TObject);
var
  DiretorioAtual,tdoc:string;
  pFileName : OleVAriant;
  Format:OleVariant;
  srec : TSearchRec;
begin
DiretorioAtual := ExtractFilePAth(ParamStr(0));

tdoc := DiretorioAtual+'RecibosPartilha'+formatDataArquivo(DataRelatorio)+'.DOC';

if FindFirst(tdoc,0,sRec) <> 0 then exit;
       with WordApplication1 do begin
          visible := true;
          try
          connect;
          pFileName := tdoc;
          Format:= wdOpenFormatAuto;

          Documents.OpenOld(pFileName,
          emptyParam,  EmptyParam,
                     EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam,EmptyParam,
                    EmptyParam, Format);
          Activate;
          finally
          Disconnect;
          end;
       end;

end;



procedure TFrmPartilha.FormKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
  if (key = vk_escape) then
      close;
end;

procedure TFrmPartilha.FormActivate(Sender: TObject);
var
srec : TSearchRec;
begin
if FindFirst(ExtractFilePAth(ParamStr(0))+'RecibosPartilha'+formatDataArquivo(DataRelatorio)+'.DOC',0,sRec) <> 0 then
   sbtnWord.Enabled := false
else
   sbtnWord.Enabled := true;
end;

procedure TFrmPartilha.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
//Action := CAFree;
end;

end.
