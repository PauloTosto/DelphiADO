unit fServidorConfigCompact;

interface

uses
   Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics, System.IOUtils,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.StdCtrls, metodoexposto, DBXJSON,
  Vcl.ExtCtrls, funcoes_server, System.Json, funcoes_ClassApi, Vcl.Buttons;




type
  TFrmServidorCompact = class(TForm)
    pnApi: TPanel;
    cbAPI: TCheckBox;
    btnApi: TBitBtn;
    Panel3: TPanel;
    Label7: TLabel;
    Label8: TLabel;
    Button2: TButton;
    EdUsuario: TEdit;
    EdSenha: TEdit;
    btnTesteUsuario: TButton;
    Panel1: TPanel;
    Label2: TLabel;
    Label1: TLabel;
    Label3: TLabel;
    Label5: TLabel;
    Label6: TLabel;
    edip: TEdit;
    edpathbasico: TEdit;
    EdEmpresa: TEdit;
    btnhelp: TBitBtn;
    EduNID: TEdit;
    eDmAPEADO: TEdit;
    Button4: TButton;
    BtnCancele: TButton;

procedure Button1Click(Sender: TObject);
    procedure Button2Click(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure edipExit(Sender: TObject);
    procedure Button3Click(Sender: TObject);
    procedure cbAPIClick(Sender: TObject);
    procedure btnApiClick(Sender: TObject);
    procedure btnhelpClick(Sender: TObject);
    procedure edipEnter(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure btnTesteUsuarioClick(Sender: TObject);
  private
    LstUsuarios : TStrings;
    function TesteUsuario():Boolean;

    { Private declarations }
  public
    { Public declarations }
    hostname: string;
    unidade: string;
  end;

var
  FrmNomeServidorCompact: TFrmServidorCompact;

implementation

uses U_dmAdoFinan;

{$R *.dfm}

procedure TFrmServidorCompact.btnApiClick(Sender: TObject);
var
  oarray, arrayfields: TJSonArray;
  falha: Variant;
  i: integer;
  ok : Boolean;
begin
  dmAdoFinan.SERVIDOR_IP := trim(edip.Text);
 // dmAdoFinan.UD_SERVER := trim(edunid.Text);
//  dmAdoFinan.PATH_BASICO := trim(edpathbasico.Text);
  dmAdoFinan.UD_NOMEFIRMA := trim(EdEmpresa.Text);
  ok := false;
  if (trim(dmAdoFinan.UD_NOMEFIRMA) = '') then
    dmAdoFinan.UD_NOMEFIRMA := 'M.Libânio Agricola S.A.';
   ok := false;
  label6.Caption := '';
  btnHelp.Visible := false;
  if (uppercase(dmAdoFinan.SERVIDOR_IP) = 'LOCALHOST')   then
    begin
      ok := true;
    end;



  try

   if not ok then
   begin
      ShowMessage('Tente de Novo');
      //cbAPI.Checked := false;
      dmAdoFinan.UD_APIMODO := false;

   end
   else
   begin
    oarray := APIAdoQuery('SELECT * FROM CULTURA WHERE ID = null', 1);
    if (oarray.Count = 1) then
    begin
      falha := oarray.Items[0].Value;
      ShowMessage('Tente de Novo');
      cbAPI.Checked := false;
      dmAdoFinan.UD_APIMODO := false;
    end
    else
    begin
     // ShowMessage('Sucesso');
      //dmAdoFinan.UD_APIMODO := true;


     { if TesteUsuario() then
      begin
         button2.Click();
      end
      else
      begin
        btnTesteUsuario.Enabled := true;
      end;
      }
    end;

   end;
  except

  end;

end;

procedure TFrmServidorCompact.btnhelpClick(Sender: TObject);
begin
ShowMessage('Acesse o ConfigServidor.txt na raiz do aplicativo;'+CHR(13)+CHR(10)+'Para Default: SERVIDOR_IP_NUMERO=<vazio> ')
end;

procedure TFrmServidorCompact.btnTesteUsuarioClick(Sender: TObject);
begin
      if TesteUsuario() then
      begin
         button2.Click();
      end

end;

procedure TFrmServidorCompact.Button1Click(Sender: TObject);
var
  i: integer;
  ClassTeste: TServerMethods1Client;
  // jsonclass : ClassAdoParse;//.Create;
  arrayboolean: TJSonArray;

begin
         // DiretorioExiste
  dmAdoFinan.SERVIDOR_IP := trim(edip.Text);
  //dmAdoFinan.UD_SERVER := trim(edunid.Text);
  dmAdoFinan.PATH_BASICO := trim(edpathbasico.Text);
  dmAdoFinan.UD_NOMEFIRMA := trim(EdEmpresa.Text);
  if (trim(dmAdoFinan.UD_NOMEFIRMA) = '') then
    dmAdoFinan.UD_NOMEFIRMA := 'M.Libânio Agricola S.A.';

  if (dmAdoFinan.UD_APIMODO = false) and (dmAdoFinan.ApiDBF = 1)   then
  begin
    if not TDirectory.Exists(edunid.Text + '\\' + edpathbasico.Text) then
      ShowMessage('Diretorio não Encontrado no Servidor');
  end;

end;

procedure TFrmServidorCompact.Button2Click(Sender: TObject);
var
  i: integer;
begin

  dmAdoFinan.SERVIDOR_IP := trim(edip.Text);
  dmAdoFinan.UD_SERVER := trim(edunid.Text);
  dmAdoFinan.PATH_BASICO := trim(edpathbasico.Text);
  dmAdoFinan.UD_MAPCLIENTE := trim(edMapeado.Text);
  dmAdoFinan.UD_NOMEFIRMA := trim(EdEmpresa.Text);
  if (trim(dmAdoFinan.UD_NOMEFIRMA) = '') then
    dmAdoFinan.UD_NOMEFIRMA := 'M.Libânio Agricola S.A.';

   if not TDirectory.Exists(edunid.Text + '\\' + edpathbasico.Text) then
   begin
      ShowMessage('Diretorio não Encontrado');
      (Sender as TButton).Cancel := True;
   end;
 { if (dmAdoFinan.UD_APIMODO = false) then
  begin

    // colocar aqui o host do servidor
    dmAdoFinan.SQLCOnnection1.Connected := false;
    i := dmAdoFinan.SQLCOnnection1.Params.IndexOfName('HostName');
    dmAdoFinan.SQLCOnnection1.Params[i] := 'HostName=' + dmAdoFinan.SERVIDOR_IP;

    if not TestePathnoServidor(edunid.Text + '\\' + edpathbasico.Text) then
      ShowMessage('Diretorio não Encontrado no Servidor');
    dmAdoFinan.SQLCOnnection1.Connected := false;
    if not DirectoryExists(edMapeado.Text) then
    begin
      ShowMessage('Path Básico Mapeado Não Encontrado');

    end;

  end;}
  // close;
end;

procedure TFrmServidorCompact.Button3Click(Sender: TObject);
begin
  Close;
end;

procedure TFrmServidorCompact.cbAPIClick(Sender: TObject);
begin
  if (Sender as TCheckBox).Checked then
  begin
    btnApi.Enabled := true;
   // button1.Enabled := false;
    button2.Enabled := false;
   // button3.Enabled := false;
    btnTesteUsuario.Enabled := false;
  end
  else
  begin
   // button1.Enabled := true;
    button2.Enabled := true;
   // button3.Enabled := true;
    btnApi.Enabled := false;
   // dmAdoFinan.UD_APIMODO := true;
    btnTesteUsuario.Enabled := true;
  end;
end;

procedure TFrmServidorCompact.edipEnter(Sender: TObject);
begin
label6.Caption := '';
 btnHelp.Visible := false;

end;

procedure TFrmServidorCompact.edipExit(Sender: TObject);
begin
  with Sender as TEdit do
  begin
    if (Uppercase(Text) = 'LOCALHOST') then
      edMapeado.Enabled := false
    else
      edMapeado.Enabled := true;

    label6.Caption := '';
    btnHelp.Visible := false;
    if (Uppercase(Text) = 'SRVDC1') then
    begin
       if (dmAdoFinan.SERVIDOR_IP_NUMERO <> '' ) then
       begin
           label6.Caption := 'IP:'+dmAdoFinan.SERVIDOR_IP_NUMERO;
           btnHelp.Visible := true;
       end
       else
       begin
           dmAdoFinan.SERVIDOR_IP_NUMERO := 'SRVDC1';
           label6.Caption := 'IP:'+dmAdoFinan.SERVIDOR_IP_NUMERO;
           btnHelp.Visible := true;
       end;
    end;

  end;

end;

procedure TFrmServidorCompact.FormActivate(Sender: TObject);
begin


    edip.Text := dmAdoFinan.SERVIDOR_IP;

    edunid.Text := dmAdoFinan.UD_SERVER;
    edpathbasico.Text := dmAdoFinan.PATH_BASICO;
    EdEmpresa.Text := dmAdoFinan.UD_NOMEFIRMA;
    label6.Caption := '';
   btnHelp.Visible := false;

    if (Uppercase(edip.Text) = 'LOCALHOST') then
    begin
      edMapeado.Text := '';
      if (edpathbasico.Text<>'') then
          edMapeado.Text := edunid.Text + '\' + edpathbasico.Text;
      edMapeado.Enabled := false;
    end;




end;

procedure TFrmServidorCompact.FormCreate(Sender: TObject);
var
i:integer;
begin
lstUsuarios := TStringList.Create();
lstUsuarios.Add('PTOST');
lstUsuarios.Add('DIONISIO');
lstUsuarios.Add('REGIVALDO');
lstUsuarios.Add('LINSMAR');
lstUsuarios.Add('AUGUSTO');

i := lstUsuarios.IndexOf(uppercase(dmadoFinan.UsuarioNAME));

edsenha.PasswordChar := '*';
 if (i > -1) then
 begin
   edUsuario.Text := 'AdmGeral';
   edSenha.Text := 'geral456';
 end
 else
 begin
  edUsuario.Text := 'AcessoLivre';
  edSenha.Text := 'Mingo1007';
 end;
 btnTesteUsuario.Enabled := false;


end;

function TFrmServidorCompact.TesteUsuario: Boolean;
var
senha:string;
begin
     result := false;
     dmAdoFinan.QrUsuarios := DEvolveQuery('SELECT USUARIO,SENHA,PRIVILEGIOS '+
      'FROM USUARIOSMLSA WHERE USUARIO = '''+edUsuario.Text+'''' ,
      dmadofinan.PATH_TRABALHO, '', dmAdoFinan.QrUsuarios);
      if (dmAdoFinan.QrUsuarios.RecordCount > 0) then
      begin
          senha := dmAdoFinan.QrUsuarios.FieldByName('SENHA').AsString;
          if (senha <> trim(edSenha.Text)) then
          begin
            ShowMessage('Senha ou Usuário Incorreto');
            exit;
          end;
          //ShowMessage('Usuario Ok');
          result := true;
          dmAdoFinan.Privilegio := dmAdoFinan.QrUsuarios.FieldByName('Privilegios').AsInteger;
      end
      else
      begin
        ShowMessage('Senha ou Usuário Incorreto');
      end;

end;




end.
