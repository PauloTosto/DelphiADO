unit TestDM;

interface

uses
  SysUtils, Classes, xmldom, XMLIntf, msxmldom, XMLDoc;

type
  TDMTest = class(TDataModule)
    XMLDoc: TXMLDocument;
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  DMTest: TDMTest;

implementation

{$R *.dfm}

end.
