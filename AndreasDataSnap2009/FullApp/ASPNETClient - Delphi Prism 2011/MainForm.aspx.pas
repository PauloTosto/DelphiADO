namespace ASPNETClient2011;

interface

uses
  System,
  System.Configuration,
  System.Data,
  System.Data.Common,
  System.Configuration,
  System.Web,
  System.Web.Security,
  System.Web.SessionState,
  System.Web.UI,
  System.Web.UI.WebControls,
  System.Web.UI.WebControls.WebParts,
  System.Web.UI.HtmlControls,
  Borland.Data.*;

type
  MainForm = public partial class(System.Web.UI.Page)
  protected
    method Button1_Click(sender: System.Object; e: System.EventArgs);
    method ButtonSend_Click(sender: System.Object; e: System.EventArgs);
    method ButtonParams_Click(sender: System.Object; e: System.EventArgs);
    method Button2_Click(sender: System.Object; e: System.EventArgs);
    method Page_Load(sender: Object; e: EventArgs);
  public
    method GetConnection(connName : String) : TAdoDbxConnection; 
    function CreateDataTable(ARowCount: Integer): DataTable;
  end;

implementation

method MainForm.Page_Load(sender: Object; e: EventArgs);
begin

end;

method MainForm.Button2_Click(sender: System.Object; e: System.EventArgs);
var
  cmd : DbCommand;
  conn : TAdoDbxConnection;
begin
    conn := GetConnection('DSClient');
    conn.Open;

    cmd := conn.CreateCommand();
    cmd.CommandType := CommandType.StoredProcedure;
    cmd.CommandText := 'TUser.IsValidUser';
    cmd.Prepare;

    cmd.Parameters[0].Value := tbUsername.Text;
    cmd.Parameters[1].Value := tbPassword.Text;

    try

      cmd.ExecuteNonQuery;

      if Convert.ToBoolean(cmd.Parameters[2].Value) then
      begin
        cvUser.Text := 'User authorized'; 
      end
      else
      begin
         cvUser.Text := 'User/password invalid or not authorized'; 
      end;
    except
       on ee : Exception do begin
         cvUser.Text := ee.Message;
       end;
    finally
      conn.Close;
    end;
  
end;

method MainForm.GetConnection(connName : String) : TAdoDbxConnection;
var
    FMyAdoDbxConnection : TAdoDbxConnection;
    config : String;
begin

  config := ConfigurationManager.ConnectionStrings.Item['AppServerConnectionString'].ConnectionString;
  FMyAdoDbxConnection := TAdoDbxProviderFactory.Instance.CreateConnection as TAdoDbxConnection;
  FMyAdoDbxConnection.ConnectionString := 'DriverName=DataSnap;' + config;

  result := FMyAdoDbxConnection;

end;

function MainForm.CreateDataTable(ARowCount: Integer): DataTable;
var
  LDataTable: DataTable;
begin

  LDataTable := new DataTable;
  LDataTable.Columns.Add('DEPARTMENT', typeof(string));
  LDataTable.Columns.Add('HEAD_DEPT', typeof(string));
  LDataTable.Columns.Add('MNGR_NO', typeof(string));
  LDataTable.Columns.Add('BUDGET', typeof(Int32));
  LDataTable.Columns.Add('LOCATION', typeof(string));
  LDataTable.Columns.Add('PHONE_NO', typeof(string));

  LDataTable.Rows.Add([ 'New .NET Department', '000', '105', 100000, 'Scotts Valley', 'N/A']);

  LDataTable.AcceptChanges;

  Result := LDataTable;

end;

method MainForm.ButtonParams_Click(sender: System.Object; e: System.EventArgs);
var
  cmd : DbCommand;
  conn : TAdoDbxConnection;
  reader : DbDataReader;
  sb : System.Text.StringBuilder;
begin
    conn := GetConnection('DSClient');
    conn.Open;

    sb := new System.Text.StringBuilder();

    cmd := conn.CreateCommand();
    cmd.CommandType := CommandType.StoredProcedure;
    cmd.CommandText := 'TDepartment.GetDepartmentsOrderBy';
    cmd.Prepare;
    reader := cmd.ExecuteReader;

    if reader <> nil then
    begin
      while reader.Read do begin
           sb.Append( reader.GetInt32(0).toString + ' -  ' +
                      reader.GetString(1).toString + '<br/>').AppendLine;
      end;
    end;
    GridPanel.Text := sb.ToString();

    conn.Close;
      
end;

method MainForm.ButtonSend_Click(sender: System.Object; e: System.EventArgs);
var
  cmd : DbCommand;
  conn : TAdoDbxConnection;
  sb : System.Text.StringBuilder;
begin
    conn := GetConnection('DSClient');
    conn.Open;

    sb := new System.Text.StringBuilder();

    cmd := conn.CreateCommand();
    cmd.CommandType := CommandType.StoredProcedure;
    cmd.CommandText := 'TDepartment.Insert';
    cmd.Prepare;
    cmd.Parameters[0].Value := new DataTableReader(CreateDataTable(1));  
    cmd.ExecuteNonQuery;

    conn.Close;
    DataBind;
  end;
  
method MainForm.Button1_Click(sender: System.Object; e: System.EventArgs);
begin
  SqlDataSource1.SelectCommand := 'TDepartment.GetDepartmentsOrderBy'; 
  
end;

end.