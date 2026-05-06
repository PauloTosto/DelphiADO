unit UDM;

interface

uses
  SysUtils, Classes, DB, DBClient,Dialogs, MConnect, SConnect, ObjBrkr;

type
  TDataModule1 = class(TDataModule)
    SocketConnection1: TSocketConnection;
    SimpleObjectBroker1: TSimpleObjectBroker;
    procedure DataModuleCreate(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  DataModule1: TDataModule1;

implementation

{$R *.dfm}

procedure TDataModule1.DataModuleCreate(Sender: TObject);
begin

    //MyClass := TComponent.Create(Self);
    try
      SocketConnection1.Connected := true;
    except

      on E: Exception do
      begin
           ShowMessage(Exception.ClassName);
       end;
     // MyClass.Free;
    end;

end;

end.
