unit frmConfFiscal;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.StdCtrls, Vcl.ExtCtrls;

type
  TfrmConfXml = class(TForm)
    Panel1: TPanel;
    Label1: TLabel;
    Label5: TLabel;
    edCaminhoXML: TEdit;
    EdCNPJ: TEdit;
    Panel3: TPanel;
    Button2: TButton;
    Button3: TButton;
    Label2: TLabel;
    EdCUF: TEdit;
    procedure FormCreate(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure Button2Click(Sender: TObject);
    procedure Button3Click(Sender: TObject);
  private
    { Private declarations }
    fileCaminhoXML: string;


    lista : TStrings;
    CNPJ: String;
    CAMINHOXML: String;
    CUF :string;

   public
    { Public declarations }
  end;

var
  frmConfXml: TfrmConfXml;

implementation

{$R *.dfm}
uses u_dmAdoFinan;

procedure TfrmConfXml.Button2Click(Sender: TObject);
VAR
  sr: TSearchRec;
  FileAttrs: Integer;
  result : integer;

begin
// if FindFirst(PathNFe + '\' + '*.XML',
  //    faAnyFile, SR) = 0 then

  //result :=  FindFirst(edCaminhoXML.text, faAnyFile, sr);
  if (FindFirst(edCaminhoXML.text , faAnyFile, sr) <> 0) then
  begin
    ShowMessage('Caminho Não Existe!!'  );
    exit;
  end;
  FindClose(SR);

  CAMINHOXML := edCaminhoXML.text;
  CNPJ := edCNPJ.Text;
  cUF := edcUF.text;

  Lista.Clear;
  Lista.Add('CNPJ=' + CNPJ + CHR(13) + CHR(10));
  Lista.Add('CAMINHOXML=' + CAMINHOXML + CHR(13) + CHR(10));
  Lista.Add('CUF=' + cUF + CHR(13) + CHR(10));
  dmadofinan.WriteLista(Lista, ExtractFilePath(paramstr(0)) + fileCaminhoXML);
  dmadofinan.cUF_pad := cUF;
  dmadofinan.PATHNFE :=  CAMINHOXML;
  dmadofinan.CNPJ_pad :=  CNPJ;
  inherited;
  close;
end;

procedure TfrmConfXml.Button3Click(Sender: TObject);
begin
inherited;
close;
end;

procedure TfrmConfXml.FormActivate(Sender: TObject);
begin

  edCaminhoXML.text := CAMINHOXML;
  edCNPJ.Text := CNPJ;
  edcUF.text := cUF;
end;

procedure TfrmConfXml.FormCreate(Sender: TObject);
var
i: integer;
begin
lista := TstringList.Create;
fileCaminhoXML := 'ConfigXml.txt';
    cUF := dmadofinan.cUF_pad;
    CAMINHOXML := dmadofinan.PATHNFE;
    CNPJ := dmadofinan.CNPJ_pad;


if FileExists(ExtractFilePath(paramstr(0)) + fileCaminhoXML) then
    Lista := dmadofinan.LeiaLista(ExtractFilePath(paramstr(0)) + fileCaminhoXML, 0)
  else
  begin
    Lista.Add('CNPJ=' + CNPJ + CHR(13) + CHR(10));
    Lista.Add('CAMINHOXML=' + CAMINHOXML + CHR(13) + CHR(10));
    Lista.Add('CUF=' + cUF + CHR(13) + CHR(10));
    dmadofinan.WriteLista(Lista, ExtractFilePath(paramstr(0)) + fileCaminhoXML);

  end;

  for i := 0 to Lista.Count - 1 do
  begin
    if Pos('CNPJ=', Lista[i]) <> 0 then
      CNPJ := Copy(Lista[i], Pos('=', Lista[i]) + 1)
    else if Pos('CAMINHOXML=', Lista[i]) <> 0 then
      CAMINHOXML := Copy(Lista[i], Pos('=', Lista[i]) + 1)
    else if Pos('CUF=', Lista[i]) <> 0 then
      CUF := Copy(Lista[i], Pos('=', Lista[i]) + 1);


  end;

end;

end.
