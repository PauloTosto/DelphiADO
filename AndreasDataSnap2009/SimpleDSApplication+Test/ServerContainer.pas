unit ServerContainer;

interface

uses
  SysUtils, Classes, DSCommonServer, DSTCPServerTransport, DSServer,
  DSCalculator;

type
  TDMServerContainer = class(TDataModule)
    DSServer1: TDSServer;
    DSTCPServerTransport1: TDSTCPServerTransport;
    DSSCCalculator: TDSServerClass;
    procedure DSSCCalculatorGetClass(DSServerClass: TDSServerClass;
      var PersistentClass: TPersistentClass);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  DMServerContainer: TDMServerContainer;

implementation

{$R *.dfm}

procedure TDMServerContainer.DSSCCalculatorGetClass(
  DSServerClass: TDSServerClass; var PersistentClass: TPersistentClass);
begin
  PersistentClass := TCalculator;
end;

end.
