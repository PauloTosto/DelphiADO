<%@ Page Language="Oxygene" AutoEventWireup="true" CodeBehind="MainForm.aspx.pas" Inherits="ASPNETClient2011.MainForm" %>
<%@ Register assembly="System.Web.DynamicData, Version=3.5.0.0, Culture=neutral, PublicKeyToken=31bf3856ad364e35" namespace="System.Web.DynamicData" tagprefix="cc1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.1//EN" "http://www.w3.org/TR/xhtml11/DTD/xhtml11.dtd">

<html xmlns="http://www.w3.org/1999/xhtml" >
<head id="Head1" runat="server">
    <title>Delphi Prism - DataSnap Client</title>
    <style type="text/css">
        .style1
        {
            font-family: Arial, Helvetica, sans-serif;
            font-size: xx-large;
            color: #FFFFFF;
        }
        .style2
        {
            width: 100%;
        }
        .style3
        {
            font-family: Verdana;
            font-size: medium;
        }
        </style>
</head>
<body>
    <form id="form1" runat="server">
    <div>

        <table class="style2">
            <tr>
                <td valign="top" bgcolor="#003399" colspan="2" style="text-align: center">

        <h1 class="style1">
            DataSnap .NET Client - Delphi Prism</h1>
                    
                    </td>

            </tr>
            <tr>
                <td valign="top" class="style3" >
                    <p class="style3">
                        ConnectionString defined in Web.Config file</p>
                    <h2 class="style3">
                        Server Method using dbxFramework</h2>
                    <h3 class="style3">
                        TUser.isValidUser</h3>
<asp:Label ID="Label1" runat="server" Text="Username" CssClass="style3"></asp:Label>
                    <span class="style3">&nbsp;&nbsp;
        </span>
        <asp:TextBox ID="tbUsername" runat="server" CssClass="style3"></asp:TextBox>
        <br class="style3" />
        <asp:Label ID="Label2" runat="server" Text="Password" CssClass="style3"></asp:Label>
                    <span class="style3">&nbsp;&nbsp;
        </span>
        <asp:TextBox ID="tbPassword" runat="server" CssClass="style3"></asp:TextBox>                    
                    <br class="style3" />
                    <br class="style3" />

        <asp:Button ID="btLogin" runat="server" Height="30px" onclick="Button2_Click" 
            Text="Login" Width="112px" />
                    <br class="style3" />
        <asp:Label ID="cvUser" runat="server" ForeColor="Red" CssClass="style3"></asp:Label>
                    
                    <br class="style3" />
                </td>
                <td valign="top" ><span class="style3">1 - Keep user/password empty - server validation</span><br 
                        class="style3" />
                    <span class="style3">2 - Use admin/admin - server returns true and client show a message</span><br 
                        class="style3" />
                    <span class="style3">3 - Use wrong user/password - server returns false and client show a message</span></td>

            </tr>
            <tr>
                <td valign="top" class="style3">
                    <h2 class="style3">
                        Server Method using DBX Framework</h2>

                    <asp:Button ID="ButtonParams" runat="server" onclick="ButtonParams_Click" 
                        Text="GetDepartments using DBX Framework" Width="244px" />
                    <asp:Button ID="ButtonSend" runat="server" onclick="ButtonSend_Click" 
                        Text="Send DataSet as Param" Width="151px" />
                    <br class="style3" />

        <br class="style3" />
                    
                    <asp:Literal ID="GridPanel" runat="server" ></asp:Literal>
                </td>

                <td>

                    <h2 class="style3">
                        Server Method using ADO.NET</h2>
&nbsp;<asp:Button ID="Button1" runat="server" Height="32px" onclick="Button1_Click" 
            Text="GetDepartaments using SQLDataSource" Width="295px" />

                    <br class="style3" />

                    <br class="style3" />

        <asp:GridView ID="GridView1" runat="server" AllowSorting="True" 
                        CellPadding="4" DataSourceID="SqlDataSource1" GridLines="None" 
                        ForeColor="#333333" >
            <RowStyle BackColor="#FFFBD6" ForeColor="#333333" />
            <FooterStyle BackColor="#990000" ForeColor="White" Font-Bold="True" />
            <PagerStyle BackColor="#FFCC66" ForeColor="#333333" HorizontalAlign="Center" />
            <SelectedRowStyle BackColor="#FFCC66" Font-Bold="True" ForeColor="Navy" />
            <HeaderStyle BackColor="#990000" Font-Bold="True" ForeColor="White" />
            <AlternatingRowStyle BackColor="White" />
            <SortedAscendingCellStyle BackColor="#FDF5AC" />
            <SortedAscendingHeaderStyle BackColor="#4D0000" />
            <SortedDescendingCellStyle BackColor="#FCF6C0" />
            <SortedDescendingHeaderStyle BackColor="#820000" />
        </asp:GridView>

                    <asp:SqlDataSource ID="SqlDataSource1" runat="server" 
                        ConnectionString="<%$ ConnectionStrings:AppServerConnectionString %>" 
                        ProviderName="<%$ ConnectionStrings:AppServerConnectionString.ProviderName %>" 

                        SelectCommandType="StoredProcedure" 
                        SelectCommand="TDepartment.GetDepartmentsOrderBy"></asp:SqlDataSource>

                    </td>

            </tr>
        </table>
        <br />
        <br />

    </div>
    <br />
        <br />

        <br />
    </form>
</body>
</html>
