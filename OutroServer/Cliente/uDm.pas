unit uDm;

interface

uses
  SysUtils, Dialogs,Classes, DB, DBClient, MConnect, SConnect, ADODB, ObjBrkr,
  Provider;

type
  TDataModule2 = class(TDataModule)
    RDSConnection1: TRDSConnection;
    ADODataSet1: TADODataSet;
    ClientDataSet1: TClientDataSet;
    DataSetProvider1: TDataSetProvider;
    SocketConnection1: TSocketConnection;
    procedure DataModuleCreate(Sender: TObject);
    procedure RDSConnection1BeforeConnect(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  DataModule2: TDataModule2;

implementation

{$R *.dfm}

procedure TDataModule2.DataModuleCreate(Sender: TObject);
begin
   try
      RDSConnection1.Connected := false;
   except

      ShowMessage('Erro');


   end;
end;

procedure TDataModule2.RDSConnection1BeforeConnect(Sender: TObject);
begin

//172.20.10.2
     ShowMessage('Aqui');
end;

end.
