unit fPesqFolha;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Data.DB, Data.Win.ADODB, Vcl.StdCtrls,
  Vcl.Grids, Vcl.DBGrids, Vcl.ComCtrls, Vcl.ExtCtrls, funcoes_server,
  funcoes_trab_cliente, DateUtils, funcoes_conversao,funcoes_linq;

type
  TfrmPesqFolha = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    inicio: TDateTimePicker;
    fim: TDateTimePicker;
    DBGrid1: TDBGrid;
    Button1: TButton;
    adoPesqFolha: TADODataSet;
    DataSource1: TDataSource;
    DataSource2: TDataSource;
    DBGrid2: TDBGrid;
    Label1: TLabel;
    Label2: TLabel;
    Label3: TLabel;
    Button2: TButton;
    procedure Button1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure FormActivate(Sender: TObject);
    procedure Button2Click(Sender: TObject);
    procedure FormDestroy(Sender: TObject);

    private
      { Private declarations }
      oAtualFolha: TAtualizaFolha_Cliente;
      procedure MudeData_30121899(Sender: TField; var Text: String;
        DisplayText: Boolean);
    public
      { Public declarations }
      adofaltas: TADODataSet;
      tcod: string;
  end;


// function PesquiseFerias(tcod: string; tdata1,tdata2: TdateTime): TADODataSet;

var
  frmPesqFolha: TfrmPesqFolha;

implementation

uses u_dmadofinan;
{$R *.dfm}

procedure TfrmPesqFolha.Button1Click(Sender: TObject);
var
  str: string;
  adosoma: TADODataSet;
  i: integer;
  oField: TField;
  velhoCursor: TCursor;
  adoFerias: TADODataSet;
  totferias, feriasmes : double;
  olinq : TLinq;
  //adoFerias: TADODataSet;
begin
  //
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  adosoma := TADODataSet.Create(self);

  adofaltas.DisableControls;
  adofaltas.Destroy;

  adofaltas := oAtualFolha.Calcule_NPeriodosDecimo(inicio.DateTime,
    fim.DateTime, tcod);

  adofaltas.Filter := '(DIASFALTA <> 0) or (DIASINSS <> 0) ';
  adofaltas.Filtered := true;

  for i := 0 to adofaltas.FieldDefs.Count - 1 do
    begin
      oField := adofaltas.FindField(adofaltas.FieldDefs[i].Name);
      if oField = nil then
        continue;
      if adofaltas.FieldDefs[i].DataType in [ftDate, ftDatetime] then
        oField.OnGetText := MudeData_30121899;
    end;

  adoferias := Calcule_VlrFeriasnoPeriodoGozo(inicio.DateTime,
       fim.DateTime, tcod);



  adoPesqFolha.DisableControls;
  //SELECT SUBSTR(DTOS(data),5,2)+''/''+SUBSTR(DTOS(data),1,4) as AnoMes,
  str := 'SELECT DATA, SUBSTR(DTOS(data),5,2)+''/''+SUBSTR(DTOS(data),1,4) as AnoMes,'+
            ' SUM(hx) / 8 AS Dias,'+
       ' SUM(salario) AS salario, SUM(hxa) AS HExt50,'
    + ' SUM(vlr_hxa) AS Vlr_HExt50, SUM(hxs) AS HDom_Fer, SUM(vlr_hxs) '
    + '  AS vlrDom_Fer, SUM(vlr_hxn) AS adNoturno, SUM(gratif) AS gratif, SUM(salario) + SUM(vlr_hxa) + SUM(vlr_hxs) + SUM(vlr_hxn) + SUM(gratif) AS Bruto '
    + ' FROM NOVACLTFOLHA AS CLTFOLHA ' + ' WHERE        (trab = ''' + tcod + ''' ) AND ' +
    '(substr(dtos(data), 1, 6) >= ''' + FormatDatetIme('yyyymm',
    inicio.DateTime) + ''') AND ' + '(substr(dtos(data), 1, 6) <= ''' +
    FormatDatetIme('yyyymm', fim.DateTime) + ''') ' + ' GROUP BY  DATA ';

  adoSoma := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoSoma);
  adoPesqFolha.Clone(adosoma);
  adoPesqFolha.Recordset := nil;
  adoPesqFolha.Fields.Clear;
  adoPesqFolha.FieldDefs.Delete(0);
  with adoPesqFolha.FieldDefs.AddFieldDef do
  begin
     Name := 'VlrFerias';
     DataType := ftBCD;
  end;
  with adoPesqFolha.FieldDefs.AddFieldDef do
  begin
     Name := 'Total_Remun';
     DataType := ftBCD;
  end;
  adoPesqFolha.CreateDataSet;

  while not adoSoma.Eof do
  begin
     adoPesqFolha.Append;
    // adoPesqFolha.FieldByName('AnoMes').AsString := 'Totais ';
     for i := 1 to AdoSoma.FieldDefs.Count - 1 do
       begin
         adoPesqFolha.FieldByName(AdoSoma.FieldDefs[i].Name).Value :=
          adosoma.FieldByName(adoSoma.FieldDefs[i].Name).Value;
      end;
      adoFerias.Filter := 'DATA >= #'+FormatDateTime('dd/mm/yyyy',PrimeiroDiames(adosoma.FieldByName('DATA').AsDateTime))+ '#' +
                          ' and  DATA <= #'+FormatDateTime('dd/mm/yyyy',UltimoDiames(adosoma.FieldByName('DATA').AsDateTime))+ '#';
      adoFerias.Filtered := true;
      feriasmes := 0;
      while not adoferias.eof do
      begin
         feriasmes := feriasmes + adoferias.FieldByName('VlrFerias').AsFloat;
         adoferias.Next;
      end;
      adoPesqFolha.FieldByName('VlrFerias').AsFloat := feriasmes;
      adoPesqFolha.FieldByName('Total_remun').AsFloat := feriasmes+adoPesqFolha.FieldByName('Bruto').AsFloat;
      adoPesqFolha.Post;
      adoSoma.Next;
  end;

 adoFerias.Destroy;
 adosoma.Destroy;
 adosoma := TadoDataset.Create(self);
 olinq := TLinq.create;
 olinq.Destino := adosoma;
 olinq.origem := adoPesqFolha;
 olinq.Agregados.Add('SUM(DIAS)');
 olinq.Agregados.Add('SUM(SALARIO)');
 olinq.Agregados.Add('SUM(HEXT50)');
 olinq.Agregados.Add('SUM(vlr_HEXT50)');
 olinq.Agregados.Add('SUM(HDOM_FER)');
 olinq.Agregados.Add('SUM(vlrDOM_FER)');
 olinq.Agregados.Add('SUM(ADNOTURNO)');
  olinq.Agregados.Add('SUM(GRATIF)');
    olinq.Agregados.Add('SUM(BRUTO)');
  olinq.Agregados.Add('SUM(VLRFERIAS)');
 olinq.Agregados.Add('SUM(TOTAL_REMUN)');
 olinq.Groupby();

 adoPesqFolha.Append;
  adoPesqFolha.FieldByName('AnoMes').AsString := 'Totais ';
  for i := 1 to adoPesqFolha.FieldDefs.Count - 1 do
    begin
      adoPesqFolha.FieldByName(adoPesqFolha.FieldDefs[i].Name).Value :=
        adosoma.FieldByName(adoPesqFolha.FieldDefs[i].Name).Value;
    end;
  adoPesqFolha.Post;
  adosoma.Destroy;

{  str := 'SELECT  SUM(hx) / 8 AS dias, SUM(salario) AS salario, SUM(hxa) AS horasExt50,'
    + ' SUM(vlr_hxa) AS vlr_HorasExtra50, SUM(hxs) AS horasDOM_FER, SUM(vlr_hxs) '
    + '  AS vlrDOM_FER, SUM(vlr_hxn) AS adNoturno, SUM(gratif) AS gratif, SUM(salario) + SUM(vlr_hxa) + SUM(vlr_hxs) + SUM(vlr_hxn) + SUM(gratif) AS Bruto '
    + ' FROM    CLTFOLHA ' + ' WHERE        (trab = ''' + tcod + ''' ) AND ' +
    '(substr(dtos(data), 1, 6) >= ''' + FormatDatetIme('yyyymm',
    inicio.DateTime) + ''') AND ' + '(substr(dtos(data), 1, 6) <= ''' +
    FormatDatetIme('yyyymm', fim.DateTime) + ''') ';
 }
//  adosoma := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adosoma);
  for i := 1 to adoPesqFolha.FieldDefs.Count - 1 do
    begin
      oField := adoPesqFolha.FindField(adoPesqFolha.FieldDefs[i].Name);
      if oField = nil then
        continue;
      if adoPesqFolha.FieldDefs[i].DataType in [ftFloat, ftBCD] then
        (oField as TBCDField).DisplayFormat := '#,#0.00'
      else if adoPesqFolha.FieldDefs[i].DataType in [ftInteger] then
        (oField as TBCDField).DisplayFormat := '#,#0';

    end;

  DataSource1.DataSet := adoPesqFolha;
  DBGrid1.DataSource := DataSource1;
  adoPesqFolha.EnableControls;

  DataSource2.DataSet := adofaltas;
  DBGrid2.DataSource := DataSource2;
  adofaltas.EnableControls;

  Screen.Cursor := velhoCursor;

end;

procedure TfrmPesqFolha.Button2Click(Sender: TObject);
begin
Close;
end;

procedure TfrmPesqFolha.FormActivate(Sender: TObject);
begin
  Button1.Click;
end;

procedure TfrmPesqFolha.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := CAfree;
end;

procedure TfrmPesqFolha.FormCreate(Sender: TObject);
begin
  // adoPesqFolha.DisableControls;
  adofaltas := TADODataSet.Create(self);

  oAtualFolha := TAtualizaFolha_Cliente.Create(self);

end;

procedure TfrmPesqFolha.FormDestroy(Sender: TObject);
begin
 adofaltas.Destroy;

  oAtualFolha.Destroy;

end;

procedure TfrmPesqFolha.MudeData_30121899(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  if (Sender as TDateField).Value = strtodate('30/12/1899') then
    Text := ''
  else
    Text := FormatDatetIme('dd/mm/yyyy', Sender.Value);

end;
end.

{
  SELECT (CMONTH(data)+CYEAR(data)) as AnoMes, SUM(hx) / 8 AS dias, SUM(salario) AS salario, SUM(hxa) AS horasExt50,+
  SUM(vlr_hxa) AS vlr_HorasExtra50, SUM(hxs) AS horasDOM_FER, SUM(vlr_hxs) +
  AS vlrDOM_FER, SUM(vlr_hxn) AS adNoturno, SUM(gratif) AS gratif, SUM(salario) + SUM(vlr_hxa) + SUM(vlr_hxs) + SUM(vlr_hxn) + SUM(gratif) AS Bruto +
  FROM    CLTFOLHA +
  WHERE        (trab = +tcod+ ) AND +
  (substr(dtos(data), 1, 6) >= '201301') AND +
  (substr(dtos(data), 1, 6) <= '201312' ) +
  GROUP BY  AnoMes +
  ORDER BY  AnoMes ;


}
