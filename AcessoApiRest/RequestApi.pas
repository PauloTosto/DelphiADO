unit RequestApi;

interface
uses  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls,  Vcl.Dialogs, IPPeerClient, REST.Client,
  Data.Bind.Components, Data.Bind.ObjectScope;

type
  ClassRequestApi = Class(TObject)
  public
     RESTRequest1: TRESTRequest;
     RESTClient1: TRESTClient;
     RESTResponse1: TRESTResponse;
    public

    constructor Create();
    destructor Destroy; override;

  End;


implementation

{ ClassRequestApi }

constructor ClassRequestApi.Create;
begin
   RESTRequest1:= TRESTRequest.Create(nil);
   RESTClient1 := TRESTClient.Create(nil);
   with RESTClient1 do
   begin
     Accept := 'application/json, text/plain; q=0.9, text/html;q=0.8,';
    AcceptCharset := 'UTF-8, *;q=0.8';
    AcceptEncoding := 'identity';
    HandleRedirects := True;

    ContentType := 'application/json';

   end;
   RESTResponse1:= TRESTResponse.Create(nil);
   with RESTResponse1 do
      ContentType := 'application/json';
   with RESTRequest1 do
   begin
     Client := RESTClient1;
     SynchronizedEvents := False;
     Response := RESTResponse1;
   end;
end;

destructor ClassRequestApi.Destroy;
begin
   RESTResponse1.Free;
   RESTClient1.Free;
   RestResponse1.Free;
  inherited;
end;

end.
