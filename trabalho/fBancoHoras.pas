unit fBancoHoras;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.ComCtrls, Vcl.ExtCtrls,
  Vcl.Buttons,funcoes_conversao,ntableado,AdoDb, Vcl.Grids, Vcl.DBGrids, funcoes_server,Data.DB;

type
  TfrmBancoHoras = class(TForm)
    Panel1: TPanel;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    SpeedButton1: TSpeedButton;
    DataSource1: TDataSource;
    DBGrid1: TDBGrid;
    procedure FormCreate(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure DBGridTitleClick(Column: TColumn);

  private

     adoBanco : TAdoDataSet;
    { Private declarations }
  public
    { Public declarations }
  end;

var
  frmBancoHoras: TfrmBancoHoras;

implementation
uses u_dmadofinan;

{$R *.dfm}

const
C = 'C';
E = 'E';

procedure TfrmBancoHoras.FormCreate(Sender: TObject);
var
str : string;
begin
 dtData1.DateTime := PrimeiroDiaMes(Date);
 dtData2.DateTime := Date;
 adoBanco := TadoDataSet.Create(self);
 dbGrid1.OnTitleClick :=  DBGridTitleClick;
 SpeedButton1.Click;
end;

procedure TfrmBancoHoras.SpeedButton1Click(Sender: TObject);
var
str : string;
velhocursor : TCursor;

  ConnStr: WideString;


begin
  velhocursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;


str := 'SELECT   cltcad.Setor , trab as Codigo,cltcad.nomecad as NOME,'+
'(SUM(iif(substr(dia1,1,1) = '+QuotedStr(C)+',VAL(substr(dia1,2,1)), iif(substr(dia1,1,1) = '+QuotedStr(E)+',-1*VAL(substr(dia1,2,1)) , 0) ) ) + '+
'SUM(iif(substr(dia2,1,1) = '+QuotedStr(C)+',VAL(substr(dia2,2,1)), iif(substr(dia2,1,1) = '+QuotedStr(E)+',-1*VAL(substr(dia2,2,1)) , 0) ) )+ '+
'SUM(iif(substr(dia3,1,1) = '+QuotedStr(C)+',VAL(substr(dia3,2,1)), iif(substr(dia3,1,1) = '+QuotedStr(E)+',-1*VAL(substr(dia3,2,1)) , 0) ) )+ '+
'SUM(iif(substr(dia4,1,1) = '+QuotedStr(C)+',VAL(substr(dia4,2,1)), iif(substr(dia4,1,1) = '+QuotedStr(E)+',-1*VAL(substr(dia4,2,1)) , 0) ) )+ ' +
'SUM(iif(substr(dia5,1,1) = '+QuotedStr(C)+',VAL(substr(dia5,2,1)), iif(substr(dia5,1,1) = '+QuotedStr(E)+',-1*VAL(substr(dia5,2,1)) , 0) ) )+'+
'SUM(iif(substr(dia6,1,1) = '+QuotedStr(C)+',VAL(substr(dia6,2,1)), iif(substr(dia6,1,1) = '+QuotedStr(E)+',-1*VAL(substr(dia6,2,1)) , 0) ) )+' +
'SUM(iif(substr(dia7,1,1) = '+QuotedStr(C)+',VAL(substr(dia7,2,1)), iif(substr(dia7,1,1) = '+QuotedStr(E)+',-1*VAL(substr(dia7,2,1)) , 0) ) )) as SALDO_HORAS '+
'FROM    cltponto,cltcad '+
'where (trab = cltcad.codcad) and  '+
' data between ctod('''+FormatdateTime('mm/dd/yyyy',dtData1.Date)+''') and ctod('''+FormatdateTime('mm/dd/yyyy',dtData2.Date)+''')  ' +
'group by cltcad.Setor,trab, cltcad.nomecad ';

adobanco := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',adoBanco);

adobanco.Filter := '(SALDO_HORAS <> 0)';
adobanco.Filtered := true;
datasource1.dataset := adoBanco;
dbGrid1.DataSource := datasource1;
Screen.Cursor := crDefault;

{exit;

str := 'SELECT  trab,FAZMOV,BL,NUM_MOD,CODSER,'+
' round(SUM((Select fator from cltcodig where (dia1 = indcod)    )) + '+
' SUM((Select HORAS from cltcodig where (dia2 = indcod)    )) + '+
' SUM((Select HORAS from cltcodig where (dia3 = indcod)    )) + '+
' SUM((Select HORAS from cltcodig where (dia4 = indcod)    )) + '+
' SUM((Select HORAS from cltcodig where (dia5 = indcod)    )) +  '+
' SUM((Select HORAS from cltcodig where (dia6 = indcod)    )) + '+
' SUM((Select HORAS from cltcodig where (dia7 = indcod)    )),1 ) as totEfevo '+

' FROM   CLTPONTO '+
' where  '+
' (iif(dia1 <> '''',data,iif(dia2 <> '''',data+1,iif(dia3 <> '''',data+2,iif(dia4 <> '''',data+3,iif(dia5 <> '''',data+4,iif(dia6 <> '''',data+5,data+6))))))) >= ctod('''+FormatdateTime('mm/dd/yyyy',dtData1.Date)+''')  and '+
' (iif(dia7 <> '''',data+6,iif(dia6 <> '''',data+5,iif(dia5 <> '''',data+4,iif(dia4 <> '''',data+3,'+
 'iif(dia3 <> '''',data+2,iif(dia2 <> '''',data+1,data))))))) '+
' <= ctod('''+FormatdateTime('mm/dd/yyyy',dtData2.Date)+''') '+
'   and'+
'  (dia1<>'''' or dia2<>'''' or dia3<>'''' or dia4<>'''' or dia5<>'''' or dia6<> '''' or dia7<>'''') '+
' group by trab,FAZMOV,BL,NUM_MOD,CODSER';



 adobanco.Active := FALSE;

  ConnStr := 'Provider=VFPOLEDB.1;Data Source =' + DmAdoFinan.UD_MAPCLIENTE+'\DADOS' + ';';
//  ADODataSet1 := TADODataSet.Create(self); // CoRecordSet.Create;
  // AdoDataSet1.Connection := AdoConnection1;
  adobanco.ConnectionString := ConnStr;
  adobanco.CommandType := CmdText;
  adobanco.CommandText := str;
  adobanco.CursorLocation := clUseClient;
  try
  adobanco.Active := true;

  except
    ShowMessage('Err');
  end;

datasource1.dataset := adoBanco;
dbGrid1.DataSource := datasource1;




 Screen.Cursor := crDefault;
 }



end;


procedure TfrmBancoHoras.DBGridTitleClick(Column: TColumn);
// const PreviousColumnIndex : integer = -1;
var
  strsort: string;
  oafter: TDataSetNotifyEvent;
  obook: TBytes;
begin
  if not(DbGrid1.DataSource.DataSet is TCustomADODataSet) then
    exit;
  oafter := nil;
  if ASSigned(TCustomADODataSet(DbGrid1.DataSource.DataSet).AfterScroll) then
  begin
    oafter := TCustomADODataSet(DbGrid1.DataSource.DataSet).AfterScroll;
    TCustomADODataSet(DbGrid1.DataSource.DataSet).AfterScroll := nil;
  end;
  strsort := TCustomADODataSet(DbGrid1.DataSource.DataSet).Sort;
  if (Pos(Column.Field.FieldName, strsort) = 1) and (Pos(' DESC', strsort) = 0)
  then
    TCustomADODataSet(DbGrid1.DataSource.DataSet).Sort :=
      Column.Field.FieldName + ' DESC'
  else
    TCustomADODataSet(DbGrid1.DataSource.DataSet).Sort :=
      Column.Field.FieldName + ' ASC';

  if ASSigned(oafter) then
  begin
    obook := TCustomADODataSet(DbGrid1.DataSource.DataSet).GetBookmark;
    TCustomADODataSet(DbGrid1.DataSource.DataSet).AfterScroll := oafter;
    TCustomADODataSet(DbGrid1.DataSource.DataSet).GotoBookmark(obook);

  end;
end;



end.
