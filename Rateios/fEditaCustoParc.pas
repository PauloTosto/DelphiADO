unit fEditaCustoParc;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ExtCtrls, Db, AdoDB, StdCtrls, Mask, DBCtrls, DBEdit1,funcoes_server;

type
  TfrmEditaCustoPArc = class(TForm)
    Panel1: TPanel;
    DBCSetor: TDBComboBox;
    DBCCentro: TDBComboBox;
    DBEHist: TDBEdit1;
    DBEValor: TDBEdit1;
    dbeData: TDBEdit1;
    DBNavigator1: TDBNavigator;
    Label1: TLabel;
    Label2: TLabel;
    Label3: TLabel;
    Label4: TLabel;
    Label5: TLabel;
    QrParc: TADODataSet;
    procedure DBCCentroEnter(Sender: TObject);
    procedure FormDeactivate(Sender: TObject);
    procedure FormKeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  frmEditaCustoPArc: TfrmEditaCustoPArc;

implementation
uses u_dmadofinan;

{$R *.DFM}

procedure TfrmEditaCustoPArc.DBCCentroEnter(Sender: TObject);
begin
 QrParc := DevolveQuery(
     'SELECT GLEBA, PARCEIRO.NOME FROM CONTRATO,PARCEIRO,GLEBAS  '+
    ' WHERE (CONTRATO.COD = PARCEIRO.COD) AND '+
    '  (CONTRATO.GLEBA = GLEBAS.COD) ' +
     'WHERE (CONTRATO.INICIO <= CTOD('''+FormatDateTime('mm/dd/yyyy',DbEData.Field.AsDateTime)+''') ) '+
      ' AND (CONTRATO.FIM >= CTOD('''+FormatDateTime('mm/dd/yyyy',DbEData.Field.AsDateTime)+'''))'+
     ' and  (GLEBAS.SETOR = '''+dbcSetor.Text+''')'+
     ' order by CONTRATO.GLEBA',Dmadofinan.Path_trabalho,'',QrParc);

    with Sender as TDBCombobox do
    begin
      Items.Clear;
      QrParc.First;
      while not (QrParc.eof = true) do
      begin
        Items.Add(QrParc.FieldbyName('Gleba').asString + ' '+QrParc.FieldbyName('Nome').asString);
        QrParc.Next;
      end;
    end;
end;

procedure TfrmEditaCustoPArc.FormDeactivate(Sender: TObject);
begin
 try
  if (DbNavigator1.DataSource.Dataset.State in [dsEdit,dsInsert]) and
      (DbNavigator1.DataSource.Dataset.modified = true)
       then
       DbNavigator1.DataSource.Dataset.post
  else
  begin
   //   Keybd_Event(VK_ESCAPE,0,0,0);
    //  Keybd_Event(VK_ESCAPE,0,KEYEVENTF_KEYUP,0);
  end;

 // Keybd_Event(VK_ESCAPE,0,0,0);
 // Keybd_Event(VK_ESCAPE,0,KEYEVENTF_KEYUP,0);
 except
   begin
  // Keybd_Event(VK_ESCAPE,0,0,0);
  // Keybd_Event(VK_ESCAPE,0,KEYEVENTF_KEYUP,0);
   //Keybd_Event(VK_ESCAPE,0,0,0);
   //Keybd_Event(VK_ESCAPE,0,KEYEVENTF_KEYUP,0);
   end
  end;


end;

procedure TfrmEditaCustoPArc.FormKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
 if (key = vk_escape) then
    if not (DbNavigator1.DataSource.DataSet.State in [dsEdit,dsInsert]) then
       close;
end;

end.
