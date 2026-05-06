unit fNMC;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.Buttons,class_xml, Vcl.Grids,
  Vcl.DBGrids, Data.DB, Vcl.ExtCtrls,ntableado;

type
  TFrmNMC = class(TForm)
    sbPdf: TSpeedButton;
    Panel1: TPanel;
    DataSource1: TDataSource;
    DBGrid1: TDBGrid;
    procedure sbPdfClick(Sender: TObject);
  private
    { Private declarations }
    ofiltro : TadoFiltroEspecial;
    oClassXml : TClassXml;
  public
    { Public declarations }
  end;

var
  FrmNMC: TFrmNMC;

implementation

{$R *.dfm}


{

procedure TfrmTesteXML.sbPdfClick(Sender: TObject);

function TifToPDF(TIFFilename, PDFFilename: string): boolean;
var
//AcroApp: variant;
//AVDoc: variant;
PDDoc: variant;
IsSuccess: Boolean;
DC: variant;
begin
result:= false;
if not fileexists (TIFFilename) then exit;
try
//AcroApp := CreateOleObject ('AcroExch.App');
//AVDoc:= CreateOleObject ('AcroExch.AVDoc');
AcroAVDoc1.Open(TIFFilename, '');
//AcroAVDoc1.GetPDDoc:= AcroApp1.GetActiveDoc;
if AcroAVDoc1. IsValid then
begin
PDDoc:= AcroAVDoc1.GetPDDoc;
PDDoc.SetInfo (' Title ', '');
PDDoc.SetInfo (' Author ', '');
PDDoc.SetInfo (' Subject ', '');
PDDoc.SetInfo (' Keywords', '');
result:= PDDoc. Save (1 or 4 or 32, PDFFilename);

PDDoc. Close;
end;
AcroAVDoc1.Close(0);
AcroApp1.Exit;
finally
VarClear (PDDoc);
//VarClear (AVDoc);
//VarClear (AcroApp);
end;
end;

var
  Reader: TStreamReader;
  Writer: TStreamWriter;
  line : string;
  Size: Int64;
  Ch: Char;
  Lista:TStrings;
  veja : widestring;
  buffer : PwideChar;
  i : integer;
  interfaceTable : PInterfaceTable;
begin

  TifToPDF('c:\fotos dls\IMG_0645.jFIF','C:\MARIA');

  with OpenDialog1 do
  begin
    // Options  := Options + [ofAllowMultiSelect];
    FileName := '';
    Filter := 'Documentos do PDF|*.PDF;Todos Arquivos|*.*';
    DefaultExt := 'PDF';
    Title := 'Tabela NMC em PDF';
    if not Execute then
      exit;
  end;
//  acroavdoc1.Open(OpenDialog1.FileName,'Maria');

  opdf := TAcroPDF.Create(self);
  opdf.Parent := self;
  opdf.Top := 100;
  opdf.Left := 100;
  opdf.Width := 500;
  opdf.Height := 500;
  opdf.LoadFile(OpenDialog1.FileName);
//  if (opdf.ControlCount > 0) then
  //   opdf.Controls[0].Name;

//opdfopen := TAdobeSPOpenDocuments.Create(self);
//opdfopen.Connect := true;
  opdf.gotoFirstPage;
  Lista := TStringList.Create;
  opdf.GetObjectVerbs(Lista);
  interfacetable := opdf.GetInterfaceTable;
  i := opdf.GetTextLen;
  opdf.GetTextBuf(@buffer,i);
  opdf.Visible := true;


  //opdf.r
  //Reader := TStreamReader.Create(OpenDialog1.FileName, TEncoding.ANSI, False);
//  linha := Reader.ReadLine;
//  while (not Reader.EndOfStream)  do
 // begin
 //     linha := Reader.ReadLine;
 // end;
//
  //Reader := TStreamReader.Create(
  //  TFileStream.Create('local_file.txt', fmOpenRead),
   // TEncoding.UTF8

 { if Reader.EndOfStream then
  begin
    MessageDlg('Nothing to read!', mtInformation, [mbOK], 0);

    Reader.BaseStream.Free();
    Reader.Free();
  end;

  // Peek at each iteration to see whether there are characters
  //  to read from the reader. Peek is identical in its effect as
   // EndOfStream property.
  //
  Line := '';

  while Reader.Peek() >= 0 do
  begin
    // Read the next character. //
    Ch := Char(Reader.Read());

    // Check for line termination (Unix-style). //
    if Ch = #$0A then
    begin
      memo1.Lines.Add(Line);
      Line := '';
    end
    else
      Line := Line + Ch;
  end;

  // Obtain the size of the data. //
  Size := Reader.BaseStream.Size;

  // Free the reader and underlying stream. //
  Reader.Close();
  Reader.BaseStream.Free;
  Reader.Free();

  }




{
procedure TMainForm.btLoadClick(Sender: TObject);
var
  Reader: TStreamReader;
  Size: Int64;
  Line: String;
  Ch: Char;
begin
  // Create a file stream and open a text writer for it. //
  Reader := TStreamReader.Create(
    TFileStream.Create('local_file.txt', fmOpenRead),
    TEncoding.UTF8
  );

  mmText.Clear();

  // Check for the end of the stream and exit if necessary. //
  if Reader.EndOfStream then
  begin
    MessageDlg('Nothing to read!', mtInformation, [mbOK], 0);

    Reader.BaseStream.Free();
    Reader.Free();
  end;

  // Peek at each iteration to see whether there are characters
    to read from the reader. Peek is identical in its effect as
    EndOfStream property.
  //
  Line := '';

  while Reader.Peek() >= 0 do
  begin
    // Read the next character. //
    Ch := Char(Reader.Read());

    // Check for line termination (Unix-style). //
    if Ch = #$0A then
    begin
      mmText.Lines.Add(Line);
      Line := '';
    end
    else
      Line := Line + Ch;
  end;

  // Obtain the size of the data. //
  Size := Reader.BaseStream.Size;

  // Free the reader and underlying stream. //
  Reader.Close();
  Reader.BaseStream.Free;
  Reader.Free();

  MessageDlg(Format('%d bytes read from the stream using the %s encoding!',
    [Size, Reader.CurrentEncoding.ClassName]), mtInformation, [mbOK], 0);
end;

procedure TMainForm.btStoreClick(Sender: TObject);
var
  Writer: TStreamWriter;
  I, J: Integer;
  Size: Int64;
  Line: String;
begin
  // Create a file stream and open a text writer for it. //
  Writer := TStreamWriter.Create(
    TFileStream.Create('local_file.txt', fmCreate),
    TEncoding.UTF8
  );

  // Do not flush after each writing, it is done automatically. //
  Writer.AutoFlush := false;

  // Set the custom new-line to be Unix-compatible. //
  Writer.NewLine := #$0A;

  // Start storing all the lines in the memo. //
  for I := 0 to mmText.Lines.Count - 1 do
  begin
    // Obtain the line. //
    Line := mmText.Lines[I];

    // Write char-by-char. //
    for J := 1 to Length(Line) do
      Writer.Write(Line[J]);

    // Add a line terminator. //
    Writer.WriteLine();
  end;

  // Flush the contents of the writer to the stream. //
  Writer.Flush();

  // Close the writer. //
  Writer.Close();

  // Obtain the size of the data. //
  Size := Writer.BaseStream.Size;

  // Free the writer and underlying stream. //
  Writer.BaseStream.Free;
  Writer.Free();

  MessageDlg(Format('%d bytes written to the stream using the %s encoding!',
    [Size, Writer.Encoding.ClassName]), mtInformation, [mbOK], 0);
end;
}    //



{

down vote
favorite
Here is my code:

procedure TForm1.Button2Click(Sender: TObject);
var
  Reader: TStreamReader;
  Writer: TStreamWriter;
begin
  Reader := TStreamReader.Create('D:\Downloads\cover.pdf', TEncoding.UTF8, False);
  try
    Writer := TStreamWriter.Create('D:\Downloads\coverb.pdf', False, TEncoding.UTF8);
    try
      Writer.Write(Reader.ReadToEnd());
    finally
      Writer.Free;
      ShowMessage('Berhasil');
    end;
  finally
    Reader.Free();
  end;
end;

}






procedure TFrmNMC.sbPdfClick(Sender: TObject);
begin
//
  oClassXml := TClassXml.Create(self);
 try
  oClassXml.TabelaNCM_XmlparaDBf;
 finally
   ofiltro := TadoFiltroEspecial.Create(self);
   ofiltro.oTable := oClassXml.adoNCM;
   DataSource1.DataSet := ofiltro.oTable;
   ofiltro.DbGrid := dbgrid1;
   ofiltro.DbGrid.DataSource :=  DataSource1;
   ofiltro.Campos.Clear;
   ofiltro.Campos.AddValores('ICODSER','ICODSER',6,false,0);
   ofiltro.Campos.AddValores('CODIGO','NMC',20,false,0);
   ofiltro.Campos.AddValores('DESCRICAO','DESCRICAO',150,false,0);
   ofiltro.Campos.AddValores('EXEMPLO','EXEMPLO',150,false,0);
   ofiltro.ConfigureDBGrid;
   ofiltro.oTable.First;
 end;
//  if (oClassXml.vtMov_Pgrc.ReCordCount = 0) then
 //   exit;



end;

end.
