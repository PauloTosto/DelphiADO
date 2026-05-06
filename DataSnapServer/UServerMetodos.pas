unit UServerMetodos;

interface

uses
  System.SysUtils, System.Classes, Datasnap.DSServer, Datasnap.DSAuth,
  Datasnap.DSCommonServer;

type

  TDMServerDb = Class (   TDSServerClass)

     public
      function HelloWord(incoming :widestring):widestring;
      function DevolveTable(ID : integer):

  End;





  TDSServerModule1 = class(TDSServerModule)
    DSServerClass1: TDSServerClass;
    procedure DSServerClass1GetClass(DSServerClass: TDSServerClass;
      var PersistentClass: TPersistentClass);
    procedure DSServerModuleCreate(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

implementation

{$R *.dfm}

procedure TDSServerModule1.DSServerClass1GetClass(DSServerClass: TDSServerClass;
  var PersistentClass: TPersistentClass);
begin
   PersistentClass := TServerMethods;
end;

procedure TDSServerModule1.DSServerModuleCreate(Sender: TObject);
begin

end;

end.

