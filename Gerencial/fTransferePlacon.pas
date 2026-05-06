unit fTransferePlacon;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.StdCtrls, Vcl.Grids, Vcl.DBGrids,
  Vcl.ExtCtrls, NTableADo, funcoes_server,adodb, Data.DB, System.Actions,
  Vcl.ActnList, Vcl.DBActns, Vcl.FileCtrl, funcoes_uti;

type
  TFrmTransferePlacon = class(TForm)
    Panel1: TPanel;
    DBGTransfere: TDBGrid;
    Button1: TButton;
    Button2: TButton;
    dsDados: TDataSource;
    ActionList1: TActionList;
    actTransfere: TDataSetInsert;
    Button3: TButton;
    Label2: TLabel;
    DriveComboBox1: TDriveComboBox;
    DirectoryListBox1: TDirectoryListBox;
    procedure FormCreate(Sender: TObject);
    procedure actTransfereUpdate(Sender: TObject);
    procedure actTransfereExecute(Sender: TObject);
    procedure Button2Click(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure Button3Click(Sender: TObject);

  private
    oFiltro : TAdoFiltroEspecial;
    adoPLacon :TadoDataSet;
    adoPLaconOrig :TadoDataSet;
    adoNovo : TADODATASET;
    diretorio : string;
    procedure Consulta;
    { Private declarations }
  public
    { Public declarations }
  end;

var
  FrmTransferePlacon: TFrmTransferePlacon;

implementation
uses u_dmadofinan, frelprov;
{$R *.dfm}

procedure TFrmTransferePlacon.actTransfereExecute(Sender: TObject);
var
str : string;
velhoCursor: TCursor;
begin

velhoCursor := Screen.cursor;
 Screen.cursor := CRHourGlass;

adoNovo.First;
while not(adoNovo.Eof) do
begin
   str := ConstruaInclusaoLocal(adoNovo, 'PLACON');
   RetornoAdoEditeLocal(str, diretorio);
   adoNovo.Next;
end;

dsdados.DataSet := nil;

adoNovo.Destroy;
 Screen.cursor := VelhoCursor;
 {
str := 'insert into PLACON (numconta, grau, descricao, sdo, ant_sdo, desc2, data, data_ant, val1, val2, val3, val4, indice, taxa) '+
' select  numconta, grau, descricao, sdo, ant_sdo, desc2, data, data_ant, val1, val2, val3, val4, indice, taxa'+
' from '+QuotedStr(diretorio) +'  '+
' where  not EXISTS(SELECT placonCon.numconta from placon as PlaconCon  where placonCon.numconta =  placon.numconta)'+
' and (subs(numconta,6,3) <> ''000'') and (subs(numconta,8,1) <> '' '')';


try
GenericoAdoEdite(str,dmadofinan.PATH_CONTAB);
Consulta;
except
  ShowMessage('Erro de Transferencia');
end;
  }

end;

procedure TFrmTransferePlacon.actTransfereUpdate(Sender: TObject);
begin
if (dsDados <> nil) and (dsdados.DataSet <> nil) and (dsDados.Dataset.RecordCount > 0) then
   (sender as Taction).Enabled := true
else
   (sender as Taction).Enabled := false;
end;

procedure TFrmTransferePlacon.Button2Click(Sender: TObject);
begin
Close;
end;

procedure TFrmTransferePlacon.Button3Click(Sender: TObject);
begin
Consulta;
end;

procedure TFrmTransferePlacon.Consulta;
var
str : string;
lstnovo : TStrings;
maxId : integer;
adoMaxId : TADODATASET;
velhoCursor: TCursor;
begin

 if not DirectoryExists(DirectoryListBox1.Directory) then
  begin
    ShowMessage('Escolha Algum Diretorio Valido');
    Exit;
  end;
 // if UltimaPalavra(DirectoryListBox1.Directory) <> _NOVODIR then

  if not FileExists(DirectoryListBox1.Directory+'\PLACON.DBF') then
  begin
    ShowMessage('Aponte Diretorio onde existe PLACON.DBF');
    Exit;
  end;
 //
 diretorio := DirectoryListBox1.Directory;
 velhoCursor := Screen.cursor;
 Screen.cursor := CRHourGlass;



{
str :=  'select NUMCONTA,DESCRICAO,DESC2 from placon as novopla '+
  'where  not EXISTS(SELECT placon.numconta from '+QuotedStr(diretorio)+
  ' where placon.numconta =  novopla.numconta)'+
' and (subs(numconta,6,3) <> ''000'') and (subs(numconta,8,1) <> '' '')';
 }


lstnovo := TStringList.create;

str :=  'select * FROM placon  '+
  'where  (subs(numconta,6,3) <> ''000'') and (subs(numconta,8,1) <> '' '')';



try
adoPLaconOrig := TadoDataSet.Create(self);
adoNovo :=  TadoDataSet.Create(self);

adoPLaconOrig := DevolveQuery(str,'','',adoPlaconOrig);

   adoMaxId := TADODATASET.Create(nil);
  try

    adoMaxId := DevolveQueryLocal('SELECT MAX(ID) as maxid from PLACON',
      diretorio, '', adoMaxId);
  except
    ShowMessage('PLACON = Movimento da Contabilidade não Encontrado');
    exit;
  end;
  maxid := 0;
  if adoMaxId.RecordCount > 0 then
    maxid := adoMaxId.FieldbyName('MAXID').asInteger + 1;
  adoMaxId.Destroy();



adoplacon := DevolveQueryLocal(str,diretorio,'',adoPlacon);
adoNovo := DevolveQueryLocal('SELECT * FROM PLACON WHERE ID = null',diretorio,'',adoNovo);




while not(adoPLaconOrig.Eof) do begin
   adoplacon.Filtered := false;
   adoplacon.Filter := 'NUMCONTA = '+QuotedStr(adoPLaconOrig.FieldByName('NUMCONTA').asString);
   adoplacon.Filtered := true;
   if (adoPlacon.RecordCount = 0) then
   begin
      adoNovo.Insert;
      adoNovo.fieldbyName('ID').AsInteger := maxId;
//      numconta, grau, descricao, sdo, ant_sdo, desc2, data, data_ant,
//val1, val2, val3, val4, indice, taxa, id
      adoNovo.fieldbyName('numconta').AsString := adoPLaconOrig.FieldByName('NUMCONTA').asString;
      adoNovo.fieldbyName('descricao').AsString := adoPLaconOrig.FieldByName('descricao').asString;
      adoNovo.fieldbyName('desc2').AsString := adoPLaconOrig.FieldByName('desc2').asString;
      adoNovo.fieldbyName('DATA').AsDateTime := adoPLaconOrig.FieldByName('DATA').AsDateTime;
       adoNovo.fieldbyName('DATA_ANT').AsDateTime := adoPLaconOrig.FieldByName('DATA_ANT').AsDateTime;
      adoNovo.fieldbyName('SDO').asFloat := adoPLaconOrig.FieldByName('SDO').asFloat;
      adoNovo.fieldbyName('ANT_SDO').asFloat := adoPLaconOrig.FieldByName('ANT_SDO').asFloat;
      adoNovo.fieldbyName('VAL1').asFloat := adoPLaconOrig.FieldByName('VAL1').asFloat;
      adoNovo.fieldbyName('VAL2').asFloat := adoPLaconOrig.FieldByName('VAL2').asFloat;
      adoNovo.fieldbyName('VAL3').asFloat := adoPLaconOrig.FieldByName('VAL3').asFloat;
      adoNovo.fieldbyName('VAL4').asFloat := adoPLaconOrig.FieldByName('VAL4').asFloat;
      adoNovo.fieldbyName('INDICE').asString := adoPLaconOrig.FieldByName('INDICE').asString;
      adoNovo.fieldbyName('TAXA').asFloat := adoPLaconOrig.FieldByName('TAXA').asFloat;
      INC(maxId,1);
      adoNovo.Post;
      //lstnovo.Add(adoPLaconOrig.FieldByName('NUMCONTA').asString);
   end;
   adoPLaconOrig.Next;
end;






dsDados.DataSet := adoNovo;

dbgTransfere.DataSource := dsdados;

except
 Screen.cursor := velhoCursor;
end;

 Screen.cursor := velhoCursor;


end;

procedure TFrmTransferePlacon.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
action := cafree;
end;

procedure TFrmTransferePlacon.FormCreate(Sender: TObject);

var
str : string;
diretorio : string;
begin

//DmAdoFinan.UD_SERVER + diretorio



adoplacon := TAdoDataSet.Create(self);


{str :=  'select NUMCONTA,DESCRICAO,DESC2 from placon as novopla '+
  'where  not EXISTS(SELECT placon.numconta from '+QuotedStr(diretorio)+' where placon.numconta =  novopla.numconta)'+
' and (subs(numconta,6,3) <> ''000'') and (subs(numconta,8,1) <> '' '')';



try
adoplacon := DevolveQuery(str,dmadofinan.PATH_ESCRITOR,'',adoPlacon);
dsDados.DataSet := adoPLacon;
dbgTransfere.DataSource := dsdados;

except
end;

 }









end;

end.
