unit fSelData;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, Mask, numEdit, DBCtrls, Db, ComCtrls, Buttons, funcoes_conversao,
  variants,
  Data.Win.ADODB, funcoes_server;

type
  TfrmSelData = class(TForm)
    Button1: TButton;
    Button2: TButton;
    EdValor: TEditNum;
    CbBancos: TComboBox;
    DataAte: TDateTimePicker;
    DataDe: TDateTimePicker;
    sbCalcule: TSpeedButton;
    QrMovSdo: TADODataSet;
    function SaldoAtual(tdata1, tdata2: TDateTime; tbco: string): double;
    procedure sbCalculeClick(Sender: TObject);
    procedure CbBancosChange(Sender: TObject);
    private
      { Private declarations }
    public
      { Public declarations }

  end;

var
  frmSelData: TfrmSelData;

implementation

uses u_dmadofinan;

{$R *.DFM}

function TfrmSelData.SaldoAtual(tdata1, tdata2: TDateTime;
  tbco: string): double;
var
  tsdo, tcre: double;
  str: string;
  vetsub: TStrings;
  strbco: string;
  ind: integer;
  tcampo1: string;
begin
  tsdo := 0;
  tcre := 0;
  result := 0;

  str := 'Select SUM(VALOR) as TotValor FROM MOV_FIN ' + ' where ' +
    ' ( DATA BETWEEN ' + ' CTOD(''' + formatdatetime('mm/dd/yyyy', tdata1) +
    ''') AND  ' + 'CTOD(''' + formatdatetime('mm/dd/yyyy', tdata2) +
    ''') ) AND  ' + ' ( TP_FIN ) ';
  strbco := '';
  if tbco <> '' then
    begin
      tcampo1 := 'DEBITO';

      vetsub := PegSubCampos(tbco);

      if strbco <> '' then
        strbco := strbco + ' AND (  ('
      else
        strbco := strbco + ' AND (  ';
      for ind := 0 to (vetsub.Count - 1) do
        begin
          if ind <> 0 then
            strbco := strbco + ' or ';

          strbco := strbco + ' (' + tcampo1 + ' = ''' + vetsub.Strings
            [ind] + ''')';
        end;
         strbco := strbco + ' ) ';
    end;

  QrMovSdo := DevolveQuery(str + strbco, dmadofinan.PATH_ESCRITOR, '',
    QrMovSdo);
  tsdo := 0;
  if QrMovSdo.RecordCount > 0 then
    tsdo := QrMovSdo.FieldbyName('TotValor').asFloat;

  /// Pegada Credito

  strbco := '';
  if tbco <> '' then
    begin
      tcampo1 := 'CREDITO';

      vetsub := PegSubCampos(tbco);

      if strbco <> '' then
        strbco := strbco + ' AND (  ('
      else
        strbco := strbco + ' AND (  ';
      for ind := 0 to (vetsub.Count - 1) do
        begin
          if ind <> 0 then
            strbco := strbco + ' or ';

          strbco := strbco + ' (' + tcampo1 + ' = ''' + vetsub.Strings
            [ind] + ''')';
        end;
        strbco := strbco + ' ) ';
    end;

  QrMovSdo := DevolveQuery(str + strbco, dmadofinan.PATH_ESCRITOR, '',
    QrMovSdo);
  tcre := 0;
  if QrMovSdo.RecordCount > 0 then
    tcre := QrMovSdo.FieldbyName('TotValor').asFloat;

  { with QrMovSdo do
    begin
    Close;
    params.clear;
    params.CreateParam(ftDate, 'PDATA1', ptunKnown);
    params.CreateParam(ftDate, 'PDATA2', ptunKnown);
    with SQL do
    begin
    clear;
    Add('Select SUM(VALOR) as TotDeb FROM MOV_FIN');
    Add(' where ');
    Add(' ( DATA BETWEEN :PDATA1 and :PDATA2)');
    Add(' and ( TP_FIN =  TRUE) ');
    if tbco <> '' then
    MonteEspecialQuery(QrMovSdo, tbco, 'DEBITO', '');

    ParambyName('PData1').AsDateTime := tdata1;
    ParambyName('PData2').AsDateTime := tdata2;
    end;
    Open;
    tsdo := FieldbyName('TotDeb').asFloat;

    Close;
    params.clear;
    params.CreateParam(ftDate, 'PDATA1', ptunKnown);
    params.CreateParam(ftDate, 'PDATA2', ptunKnown);

    with SQL do
    begin
    clear;
    Add('Select SUM(VALOR) as TotCre FROM MOV_FIN');
    Add(' where ');
    Add(' ( DATA BETWEEN :PDATA1 and :PDATA2)');
    Add(' and ( TP_FIN =  TRUE) ');
    if tbco <> '' then
    MonteEspecialQuery(QrMovSdo, tbco, 'CREDITO', '');

    ParambyName('PData1').AsDateTime := tdata1;
    ParambyName('PData2').AsDateTime := tdata2;
    // if tbco <> '' then
    // ParambyName('PBanco').AsString  := tbco;
    end;
    Open;
    tcre := FieldbyName('TotCre').asFloat;
    Close;
    end; }

  result := tsdo - tcre;
end;

procedure TfrmSelData.sbCalculeClick(Sender: TObject);
var
  Ano, mes, dia: word;
  tdata: TDateTime;
  tbco: string;
begin
  begin
    if (CbBancos.text <> '') and (DataDe.DateTime <> null) then
      begin
        if pos('/', CbBancos.text) <> 0 then
          tbco := CbBancos.text
        else
          tbco := copy(CbBancos.text, 1, 2);
        tdata := DataDe.Date - 1;
        DecodeDate(tdata, Ano, mes, dia);
        EdValor.text := floattostrf(SaldoAtual(EncodeDate(Ano, 1, 1), tdata,
          tbco), ffnumber, 12, 2);
        EdValor.Refresh;
      end;
  end;

end;


procedure TfrmSelData.CbBancosChange(Sender: TObject);
begin
  EdValor.text := '';
end;

end.
