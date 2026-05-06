unit fCustoParc;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Buttons, Grids, DBGrids, StdCtrls, Mask, ExtCtrls, Db, NTableAdo,
  funcoes_server,
  funcoes_conversao, adodb; // DbTables, funcoes,dbfuncoes;

type
  TfrmCustoParc = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    Label3: TLabel;
    Label1: TLabel;
    tlbEntrada: TLabel;
    DBGrid1: TDBGrid;
    Panel3: TPanel;
    Label2: TLabel;
    tlbSaida: TLabel;
    DBGrid2: TDBGrid;
    Panel4: TPanel;
    tlbLitSaldo: TLabel;
    tlbSdo: TLabel;
    dsEntradas: TDataSource;
    dsSaidas: TDataSource;
    procedure FormActivate(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDeactivate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure DBGrid1KeyPress(Sender: TObject; var Key: Char);
    procedure DBGrid2KeyPress(Sender: TObject; var Key: Char);
    procedure tblGLEBASetText(Sender: TField; const Text: String);
    procedure tblValorSetText(Sender: TField; const Text: String);
    procedure MostreSaldos;
    procedure FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure DBGrid1KeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);
    procedure DBGrid2KeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);

    private
      { Private declarations }
      procedure tblBeforePost(DataSet: TDataSet);
      procedure tblBeforeDelete(DataSet: TDataSet);
    public
      { Public declarations }
      oFiltro: TAdoFiltroEspecial;
      oFiltro2: TAdoFiltroEspecial;
      TotEnt: double;
      TotSai: double;
      adorecparc, adocusparc: TadoDataSet;

  end;

var
  frmCustoParc: TfrmCustoParc;

implementation

uses fEditaCustoParc, u_dmadofinan;
{$R *.DFM}

procedure TfrmCustoParc.FormActivate(Sender: TObject);
var
  i: integer;
  campoVALOR: TField;
begin
  { with frmEditaCustoParc.QrParc do
    begin
    Params.Clear;
    Params.CreateParam(ftDate,'PDATA1',ptunKnown);
    Params.CreateParam(ftString,'PSETOR',ptunKnown);
    With SQL do
    begin
    Clear;
    Add('SELECT GLEBA, PARCEIRO.NOME FROM CONTRATO');
    Add(' INNER JOIN "PARCEIRO.DBF" PARCEIRO ON (CONTRATO.COD = PARCEIRO.COD)');
    Add(' INNER JOIN "GLEBAS.DBF" GLEBAS ON (CONTRATO.GLEBA = GLEBAS.COD)');
    Add('WHERE (CONTRATO.INICIO <= :PDATA1) AND (CONTRATO.FIM >= :PDATA1)');
    Add(' and  (GLEBAS.SETOR = :PSETOR)');
    Add(' order by CONTRATO.GLEBA');

    end;

    Prepare;
    end;
  }
  with frmEditaCustoParc do
    begin
      dmadofinan.AtualQuery('SETORES');
      dmadofinan.qrsetores.First;
      DBCSetor.Items.Clear;
      while not(dmadofinan.qrsetores.eof) do
        begin
          DBCSetor.Items.Add(dmadofinan.qrsetores.FieldbyName('COD').asString);
          dmadofinan.qrsetores.Next;
        end;
      dmadofinan.qrsetores.First;
    end;

//  adorecparc := DevolveQuery('SELECT * from RECPARC where id = null',
  //  dmadofinan.PATH_TRABALHO, '', adorecparc);
  with oFiltro do
    begin
      campoVALOR := oTable.FindField('VALOR');
      if campoVALOR <> nil then
        begin
          TBCDField(campoVALOR).DisplayFormat := '#,###,##0.00';
          TBCDField(campoVALOR).EditFormat := '#,###,##0.00';
        end;

      tlbEntrada.Caption := floattoStrF(TotEnt, ffnumber, 12, 2);
    end;
  dsEntradas.DataSet := oFiltro.oTable;
  DBGrid1.DataSource := dsEntradas;

  DBGrid1.Columns.Clear;
  with dsEntradas.DataSet.FieldbyName('DATA') as TDateTimeField do
    editMask := '09/09/9999;1; ';
  with dsEntradas.DataSet.FieldbyName('CENTRO') as TstringField do
    begin
      OnSetText := tblGLEBASetText;
    end;
  with dsEntradas.DataSet.FieldbyName('VALOR') as TBCDField do
    begin
      OnSetText := tblValorSetText;
    end;
  DBGrid1.Columns.Add.Field := dsEntradas.DataSet.FieldbyName('DATA');
  DBGrid1.Columns.Add.Field := dsEntradas.DataSet.FieldbyName('SETOR');
  DBGrid1.Columns.Add.Field := dsEntradas.DataSet.FieldbyName('CENTRO');
  // DBGrid1.Columns.Add.Field  := dsEntradas.DataSet.FieldByName('PARC');
  DBGrid1.Columns.Add.Field := dsEntradas.DataSet.FieldbyName('HIST');
  // DBGrid1.Columns.Add.Field  := dsEntradas.DataSet.FieldByName('DOC');
  DBGrid1.Columns.Add.Field := dsEntradas.DataSet.FieldbyName('VALOR');

  DBGrid1.Columns.Items[0].Title.Caption := 'Data';
  DBGrid1.Columns.Items[0].Width := 6 * 12;
  DBGrid1.Columns.Items[1].Title.Caption := 'Setor';
  DBGrid1.Columns.Items[1].Width := 6 * 4;
  DBGrid1.Columns.Items[2].Title.Caption := 'Centro';
  DBGrid1.Columns.Items[2].Width := 6 * 6;
  DBGrid1.Columns.Items[3].Title.Caption := 'Historico';
  DBGrid1.Columns.Items[3].Width := 6 * (DBGrid1.Columns.Items[3].Field.size);
  DBGrid1.Columns.Items[4].Title.Caption := 'Valor';
  DBGrid1.Columns.Items[4].Width := 6 * 12;

//  adocusparc := DevolveQuery('SELECT * from CUSPARC where id = null',
  //  dmadofinan.PATH_TRABALHO, '', adocusparc);

  with oFiltro2 do
    begin
    //  oTable := adocusparc;
      //oTable.Name := 'tblDebitos';

      //oTable.BeforePost := tblBeforePost;
      //oTable.BeforeDelete := tblBeforeDelete;

      campoVALOR := oTable.FindField('VALOR');
      if campoVALOR <> nil then
        begin
          TBCDField(campoVALOR).DisplayFormat := '#,###,##0.00';
          TBCDField(campoVALOR).EditFormat := '#,###,##0.00';
        end;

      oTable.First;

      tlbSaida.Caption := floattoStrF(TotSai, ffnumber, 12, 2);
      // ListRecord.Clear;

    end;

  dsSaidas.DataSet := oFiltro2.oTable;
  DBGrid2.DataSource := dsSaidas;

  DBGrid2.Columns.Clear;
  with DBGrid2 do
    begin
      Columns.Clear;
      with dsSaidas.DataSet.FieldbyName('DATA') as TDateTimeField do
        editMask := '99/99/9999;1; ';
      with dsSaidas.DataSet.FieldbyName('VALOR') as TBCDField do
        begin
          EditFormat := '#,##0.00';
          DisplayFormat := '#,##0.00';
        end;
      with dsSaidas.DataSet.FieldbyName('CENTRO') as TstringField do
        begin
          OnSetText := tblGLEBASetText;
        end;
      with dsSaidas.DataSet.FieldbyName('VALOR') as TBCDField do
        begin
          OnSetText := tblValorSetText;
        end;

      Columns.Add.Field := dsSaidas.DataSet.FieldbyName('DATA');

      Columns.Add.Field := dsSaidas.DataSet.FieldbyName('SETOR');
      Columns.Add.Field := dsSaidas.DataSet.FieldbyName('CENTRO');
      // Columns.Add.Field  := dsSaidas.DataSet.FieldByName('PARC');
      Columns.Add.Field := dsSaidas.DataSet.FieldbyName('HIST');
      // Columns.Add.Field  := dsSaidas.DataSet.FieldByName('DOC');
      Columns.Add.Field := dsSaidas.DataSet.FieldbyName('VALOR');

      Columns.Items[0].Title.Caption := 'Data';
      Columns.Items[0].Width := 6 * 12;
      Columns.Items[1].Title.Caption := 'Setor';
      Columns.Items[1].Width := 6 * 4;
      Columns.Items[2].Title.Caption := 'Centro';
      Columns.Items[2].Width := 6 * 6;
      Columns.Items[3].Title.Caption := 'Historico';
      Columns.Items[3].Width := 6 * (Columns.Items[3].Field.size);
      Columns.Items[4].Title.Caption := 'Valor';
      Columns.Items[4].Width := 6 * 12;
    end;
  MostreSaldos;

end;

procedure TfrmCustoParc.FormCreate(Sender: TObject);
begin
  Application.CreateForm(TfrmEditaCustoParc, frmEditaCustoParc);

  oFiltro := TAdoFiltroEspecial.Create(self);
  oFiltro2 := TAdoFiltroEspecial.Create(self);
  adorecparc := TadoDataSet.Create(self);
  adocusparc := TadoDataSet.Create(self);
 // adorecparc := DevolveQuery('SELECT * from RECPARC where id = null',
  //  dmadofinan.PATH_TRABALHO, '', adorecparc);
  with oFiltro do
    begin
      oTable := adorecparc;
      oTable.Name := 'tblCredito';
      oTable.BeforePost := tblBeforePost;
      oTable.BeforeDelete := tblBeforeDelete;
    end;
//  dsEntradas.DataSet := oFiltro.oTable;
//  DBGrid1.DataSource := dsEntradas;
  with oFiltro2 do
    begin
      oTable := adocusparc;
      oTable.Name := 'tblDebitos';

      oTable.BeforePost := tblBeforePost;
      oTable.BeforeDelete := tblBeforeDelete;

  end;






end;

procedure TfrmCustoParc.FormDestroy(Sender: TObject);
begin
  frmEditaCustoParc.destroy;
  oFiltro.destroy;

  oFiltro2.destroy;
  adorecparc.destroy;
  adocusparc.destroy;

end;

procedure TfrmCustoParc.FormDeactivate(Sender: TObject);
begin
  with oFiltro do
    begin
      // if oTable.Active then
      // oTable.Active := False;
    end;

  with oFiltro2 do
    begin
      // if oTable.Active then
      // oTable.Active := False;
    end;

end;

procedure TfrmCustoParc.tblBeforePost(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
    begin
      abort;
      DataSet.cancel;
      exit;
    end;

  if (DataSet.State = dsInsert) then
    begin
      DataSet.FieldbyName('PARC').asString := 'P';
      DataSet.FieldbyName('DOC').asString := 'LANCAMENTO';

    end;

  if (Uppercase(DataSet.Name) = 'TBLCREDITO') then
    GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'RECPARC')
  else if (Uppercase(DataSet.Name) = 'TBLDEBITO') then
    GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'CUSPARC')
  else
    ShowMessage('Erro ao Gravar');


  // BeforePostGereMax_Id(DataSet);

end;

procedure TfrmCustoParc.tblBeforeDelete(DataSet: TDataSet);
begin
  if MessageDlg('Confirma Exclusão?', mtConfirmation, [mbYes, mbNo], 0) = mrNo
  then
    abort
  else
    begin
      if DataSet.Name = 'tblDebitos' then
        TotSai := TotSai - DataSet.FieldbyName('VALOR').asFloat
      else
        TotEnt := TotEnt - DataSet.FieldbyName('VALOR').asFloat;
      MostreSaldos;
    end;

  if (Uppercase(DataSet.Name) = 'TBLCREDITO') then
    DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'RECPARC')
  else if (Uppercase(DataSet.Name) = 'TBLDEBITO') then
    DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'CUSPARC')
  else
    ShowMessage('Erro ao Gravar');

end;

procedure TfrmCustoParc.DBGrid1KeyPress(Sender: TObject; var Key: Char);
begin
  if (Key in [#32 .. #255]) then
    with frmEditaCustoParc do
      begin
        DBNavigator1.DataSource := dsEntradas;
        DBCSetor.DataSource := dsEntradas;
        DBCCentro.DataSource := dsEntradas;
        DBEHist.DataSource := dsEntradas;
        DBEValor.DataSource := dsEntradas;
        dbeData.DataSource := dsEntradas;
        DBCSetor.DataField := 'SETOR';
        DBCCentro.DataField := 'CENTRO';
        DBEHist.DataField := 'HIST';
        DBEValor.DataField := 'VALOR';
        dbeData.DataField := 'DATA';
        DBEHist.Width := ((DBEHist.Field.size - 10) * DBEHist.Font.size);
        ShowModal;
        MostreSaldos;
      end;

end;

procedure TfrmCustoParc.DBGrid2KeyPress(Sender: TObject; var Key: Char);
begin
  if (Key in [#32 .. #255]) then

    with frmEditaCustoParc do
      begin
        DBNavigator1.DataSource := dsSaidas;
        DBCSetor.DataSource := dsSaidas;
        DBCCentro.DataSource := dsSaidas;
        DBEHist.DataSource := dsSaidas;
        DBEValor.DataSource := dsSaidas;
        dbeData.DataSource := dsSaidas;
        DBCSetor.DataField := 'SETOR';
        DBCCentro.DataField := 'CENTRO';
        DBEHist.DataField := 'HIST';
        DBEValor.DataField := 'VALOR';
        dbeData.DataField := 'DATA';
        DBEHist.Width := ((DBEHist.Field.size - 10) * DBEHist.Font.size);
        ShowModal;
        MostreSaldos;

      end;

end;

procedure TfrmCustoParc.tblGLEBASetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TstringField(Sender).value := copy(Text, 1, 4);
end;

procedure TfrmCustoParc.tblValorSetText(Sender: TField; const Text: String);
begin
  TotEnt := TotEnt - TBCDField(Sender).value;
  if Text <> '' then
    TBCDField(Sender).value := checkstrtofloat(Text)
  else
    TBCDField(Sender).value := 0;
  TotEnt := TotEnt + TBCDField(Sender).value;
end;

procedure TfrmCustoParc.MostreSaldos;
begin
  tlbEntrada.Caption := floattoStrF(TotEnt, ffnumber, 12, 2);
  tlbSaida.Caption := floattoStrF(TotSai, ffnumber, 12, 2);
  if TotEnt > TotSai then
    begin
      tlbLitSaldo.Color := clBlue;
      tlbSdo.Color := clBlue;
      tlbSdo.Caption := floattoStrF((TotEnt - TotSai), ffnumber, 12, 2);
    end
  else if TotEnt < TotSai then
    begin
      tlbLitSaldo.Color := clRed;
      tlbSdo.Color := clRed;
      tlbSdo.Caption := floattoStrF((TotSai - TotEnt), ffnumber, 12, 2);
    end
  else
    begin
      tlbLitSaldo.Color := clMenu;
      tlbSdo.Color := clMenu;
      tlbSdo.Caption := floattoStrF((TotSai - TotEnt), ffnumber, 12, 2);
    end;

end;

procedure TfrmCustoParc.FormKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
  if (Key = vk_escape) then
    close;
end;

procedure TfrmCustoParc.DBGrid1KeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
  if (Key = vk_escape) then
    close;

end;

procedure TfrmCustoParc.DBGrid2KeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
  if (Key = vk_escape) then
    close;

end;

end.
