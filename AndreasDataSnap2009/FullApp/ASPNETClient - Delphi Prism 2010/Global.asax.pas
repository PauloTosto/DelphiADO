namespace ASPNETClient2010;

interface

uses
  System,
  System.Data,
  System.Configuration,
  System.Collections,
  System.Web;

type
   Global_asax = public class(System.Web.HttpApplication)
   protected
     method Application_Start(sender: object; e: EventArgs);
   end;

implementation

method Global_Asax.Application_Start(sender: object; e: EventArgs);
begin
  
end;

end.