unit fCLTReaj;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, DBGrids, ExtCtrls, DB, ADODB, ntableado, funcoes_server,
  funcoes_edite, uformpad, Vcl.ComCtrls, Vcl.ToolWin, Vcl.ImgList,
  funcoes_conversao, System.ImageList; // , u_DMADO;
// Db,
// nTable1, DBTables, funcoes_edite,dbfuncoes;

type
  TFrmCLTReaj = class(TForm)
    Panel1: TPanel;
    DBGrid1: TDBGrid;
    dsCLTreaj: TDataSource;
    ImageList1: TImageList;
    ToolBar1: TToolBar;
    ToolInserte: TToolButton;
    ToolButton2: TToolButton;
    ToolEditar: TToolButton;
    ToolButton4: TToolButton;
    ToolDelete: TToolButton;
    ToolButton6: TToolButton;
    ToolConfirma: TToolButton;
    ToolButton8: TToolButton;
    ToolCancela: TToolButton;
    ToolButton10: TToolButton;
    ToolConsulta: TToolButton;
    ToolButton12: TToolButton;
    ToolSair: TToolButton;
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure DBGrid1Exit(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure FormDestroy(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure ToolEditarClick(Sender: TObject);
    procedure ToolInserteClick(Sender: TObject);
    procedure ToolDeleteClick(Sender: TObject);
    // procedure FormActivate(Sender: TObject);
    private
      { Private declarations }
      MestreBookMark: TBytes;
      adocltreaj: TadoDataSet;
      EditeDetalhe: TArmeEdicao;

      procedure tblFamiliaBeforePost(DataSet: TDataSet);
      procedure tblFamiliaBeforeDelete(DataSet: TDataSet);
      // procedure tblFamiliaAfterPost(DataSet: TDataSet);
    public
      Odetalhe: TAdoFiltroEspecial;

      paicodcad: string;

      { Public declarations }
  end;

var
  FrmCLTReaj: TFrmCLTReaj;

implementation

uses u_dmadofinan, FCLTCAD;

{$R *.DFM}

procedure TFrmCLTReaj.DBGrid1Exit(Sender: TObject);
var
  velhoestado: TDataSetState;
begin
  velhoestado := dsCLTreaj.DataSet.State;
  if dsCLTreaj.DataSet.State in [dsEdit, dsInsert] then
    begin
      try
        dsCLTreaj.DataSet.post;
      except
        if velhoestado in [dsEdit] then
          begin
            Keybd_Event(VK_ESCAPE, 0, 0, 0);
            Keybd_Event(VK_ESCAPE, 0, KEYEVENTF_KEYUP, 0);
          end;
        DBGrid1.SetFocus;

      end;
    end;
end;

procedure TFrmCLTReaj.FormKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
  if (Key = VK_ESCAPE) then
    begin
      if (ActiveControl.ClassName = 'TDBGrid') then
        begin
          if (TDBGrid(ActiveControl).DataSource.DataSet = nil) then
            close
          else if not(TDBGrid(ActiveControl).DataSource.DataSet.State
            in [dsEdit, dsInsert]) then
            close;
        end
      else
        close;
    end;

end;

procedure TFrmCLTReaj.FormCreate(Sender: TObject);
var
  i: integer;
begin
  frmCLTCAD.Enabled := false;
  adocltreaj := TadoDataSet.Create(self);
  SysUtils.FormatSettings.TwoDigitYearCenturyWindow := 20;
  Odetalhe := TAdoFiltroEspecial.Create(self);
  MestreBookMark := frmCLTCAD.oMestre.oTable.GetBookmark;

  with Odetalhe do
    begin
      oTable := adocltreaj;
      oTable.Name := 'TabCLTREAJ';

      dsCLTreaj.DataSet := oTable;
      oTable.BeforePost := tblFamiliaBeforePost;
      oTable.BeforeDelete := tblFamiliaBeforeDelete;
      DBGrid := DBGrid1;
    end;

  if (frmCLTCAD.velhoreajuste = true) then
    begin
      adocltreaj := DevolveQuery('SELECT * FROM CLTREAJ WHERE ID = null',
        dmadofinan.PATH_TRABALHO, '', adocltreaj);

      Odetalhe.Campos.Clear;

      Odetalhe.Campos.Clear;
      Odetalhe.Campos.AddValores('DATA', 'Data', 10, false, 0);
      Odetalhe.Campos.AddValores('REAJ', 'Indice Reaj(%)', 12, false, 0);
      Odetalhe.Campos.AddValores('VLRSALBASE', 'Salario Base', 12, false, 0);
      Odetalhe.Campos.AddValores('PERCCONF', 'Perc.Confianca', 12, false, 0);
      //Odetalhe.Campos.AddValores('MIN_CALC', 'Sal.Min.Base', 12, false, 0);

      Odetalhe.DBGrid.DataSource := dsCLTreaj;
      Odetalhe.ConfigureDBGrid;
     
      // DBGSalarios.Visible := true;

      EditeDetalhe := TArmeEdicao.Create(self, DBGrid1);
      with EditeDetalhe do
        begin
          Clear;
          Add('');

          Cabecalho[Count - 1, 0] := DBGrid1.Columns[0].Title.Caption;
          OEdite[Count - 1, 0] := CrieDBEDit(DBGrid1.Columns[0]);

          Add('');
          Cabecalho[Count - 1, 0] := DBGrid1.Columns[1].Title.Caption;
          OEdite[Count - 1, 0] := CrieDBEDit(DBGrid1.Columns[1]);

          Add('');
          Cabecalho[Count - 1, 0] := DBGrid1.Columns[3].Title.Caption;
          OEdite[Count - 1, 0] := CrieDBEDit(DBGrid1.Columns[3]);



        end;

    end
  else
    begin
      adocltreaj := DevolveQuery('SELECT * FROM REAJUSTE WHERE ID = null',
        dmadofinan.PATH_TRABALHO, '', adocltreaj);
      Odetalhe.Campos.Clear;

      Odetalhe.Campos.Clear;
      Odetalhe.Campos.AddValores('DATA', 'Data', 10, false, 0);
      Odetalhe.Campos.AddValores('REAJ_CALC', 'Reaj(%)', 8, false, 0);
      Odetalhe.Campos.AddValores('PERCCONF', 'Conf.(%)', 8, false, 0);
      Odetalhe.Campos.AddValores('MIN_CALC', 'SalMin.Ref.', 10,
        false, 0);

      Odetalhe.Campos.AddValores('REAJ_MIN', 'Min.Reaj(%)', 8, false, 0);
      Odetalhe.Campos.AddValores('REAJ_REAL', 'Total Reaj(%)', 8, false, 0);


      Odetalhe.Campos.AddValores('Residuo', 'Residuo', 8, false, 0);
      Odetalhe.Campos.AddValores('VLRSALBASE', 'Salario Base', 12, false, 0);

      Odetalhe.DBGrid.DataSource := dsCLTreaj;
      Odetalhe.ConfigureDBGrid;
      
      // DBGSalarios.Visible := true;

      EditeDetalhe := TArmeEdicao.Create(self, DBGrid1);
      with EditeDetalhe do
        begin
          Clear;
          Add('');

          Cabecalho[Count - 1, 0] := DBGrid1.Columns[0].Title.Caption;
          OEdite[Count - 1, 0] := CrieDBEDit(DBGrid1.Columns[0]);

          Add('');
          Cabecalho[Count - 1, 0] := DBGrid1.Columns[1].Title.Caption;
          OEdite[Count - 1, 0] := CrieDBEDit(DBGrid1.Columns[1]);

          Add('');
          Cabecalho[Count - 1, 0] := DBGrid1.Columns[2].Title.Caption;
          OEdite[Count - 1, 0] := CrieDBEDit(DBGrid1.Columns[2]);

          Add('');
          Cabecalho[Count - 1, 0] := DBGrid1.Columns[3].Title.Caption;
          OEdite[Count - 1, 0] := CrieDBEDit(DBGrid1.Columns[3]);

        end;

    end;

  EditeDetalhe.ArmeEdicao;
  with EditeDetalhe do
    begin
      EPanel.Parent := Panel1.Parent;
      Top := Panel1.Top + 60;
      Left := Panel1.Left + 30; // + ((PnGrid.width - Epanel.width) div 2) - 1;
    end;

end;

procedure TFrmCLTReaj.tblFamiliaBeforeDelete(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Exclusao?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
    Abort;
  if frmCLTCAD.velhoreajuste = true then
    DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'CLTREAJ')
  else
    DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'REAJUSTE');
end;

procedure TFrmCLTReaj.tblFamiliaBeforePost(DataSet: TDataSet);
begin

  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
    Abort;

  if DataSet.FieldbyName('DATA').asDateTime < Strtodate('01/01/1900') then
  begin
     ShowMessage('DATA INVALIDA');
     Abort;
  end;
  if DataSet.State in [dsInsert] then
    DataSet.FieldbyName('TRAB').asString := frmCLTCAD.oMestre.oTable.FieldbyName
      ('CODCAD').asString;

  if frmCLTCAD.velhoreajuste = true then
    GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'CLTREAJ')
  else
    GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'REAJUSTE');

end;

procedure TFrmCLTReaj.ToolDeleteClick(Sender: TObject);
begin
  dsCLTreaj.DataSet.Delete;
end;

procedure TFrmCLTReaj.ToolEditarClick(Sender: TObject);
begin
  if (EditeDetalhe <> nil) and (dsCLTreaj <> nil) then //
    begin
      EditeDetalhe.Edite;
      dsCLTreaj.DataSet.Edit;
    end;

end;

procedure TFrmCLTReaj.ToolInserteClick(Sender: TObject);
begin
  if (EditeDetalhe <> nil) and (dsCLTreaj <> nil) then //
    begin
      EditeDetalhe.Inserte;
      dsCLTreaj.DataSet.Insert;
    end;

end;

procedure TFrmCLTReaj.FormActivate(Sender: TObject);
var
  i: integer;
  reaj_min, reaj_real, salmin_ini: double;
  tbeforepost: TDataSetNotifyEvent;
begin
  if paicodcad <> frmCLTCAD.oMestre.oTable.FieldbyName('CODCAD').asString then
    begin
      with Odetalhe do
        begin
          oTable.DisableControls;
          for i := 0 to Campos.Count - 1 do
            if Campos.Soma[i] then
              Campos.Total[i] := 0;
        end;
      if frmCLTCAD.velhoreajuste = true then
        begin

          Odetalhe.oTable :=
            DevolveQuery('SElect *   from cltreaj where TRAB = ''' +
            frmCLTCAD.oMestre.oTable.FieldbyName('CODCAD').asString + '''' +
            ' ORDER BY TRAb,DATA  ', dmadofinan.PATH_TRABALHO, '',
            Odetalhe.oTable);

          if (Odetalhe.oTable.Fields.FindField('REAJ') <> nil) then
            with Odetalhe.oTable.Fields.FindField('REAJ') as TBCDField do
              begin
                DisplayFormat := '##,##0.000000';
                EditFormat := '##,##0.000000';
              end;

          if (Odetalhe.oTable.Fields.FindField('PERCCONF') <> nil) then
            with Odetalhe.oTable.Fields.FindField('PERCCONF') as TBCDField do
              begin
                DisplayFormat := '##,##0.000000';
                EditFormat := '##,##0.000000';
              end;

        end
      else
        begin
          Odetalhe.oTable :=
            DevolveQuery('SElect *   from REAJUSTE where TRAB = ''' +
            frmCLTCAD.oMestre.oTable.FieldbyName('CODCAD').asString + '''' +
            ' ORDER BY TRAb,DATA  ', dmadofinan.PATH_TRABALHO, '',
            Odetalhe.oTable);


          if (Odetalhe.oTable.Fields.FindField('REAJ_CALC') <> nil) then
            with Odetalhe.oTable.Fields.FindField('REAJ_CALC') as TBCDField do
              begin
                DisplayFormat := '##,##0.#####';
                EditFormat := '##,##0.#####';
              end;
          if (Odetalhe.oTable.Fields.FindField('PERCCONF') <> nil) then
            with Odetalhe.oTable.Fields.FindField('PERCCONF') as TBCDField do
              begin
                DisplayFormat := '##,##0.####';
                EditFormat := '##,##0.####';
              end;
          if (Odetalhe.oTable.Fields.FindField('REAJ_MIN') <> nil) then
            with Odetalhe.oTable.Fields.FindField('REAJ_MIN') as TBCDField do
              begin
                DisplayFormat := '##,##0.####';
                EditFormat := '##,##0.####';
              end;

          if (Odetalhe.oTable.Fields.FindField('REAJ_REAL') <> nil) then
            with Odetalhe.oTable.Fields.FindField('REAJ_REAL') as TBCDField do
              begin
                DisplayFormat := '##,##0.####';
                EditFormat := '##,##0.####';
              end;

        end;

      with Odetalhe do
        begin
          oTable.EnableControls;
          oTable.First;
        end;

    end;

end;

procedure TFrmCLTReaj.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  if dsCLTreaj.DataSet.State in [dsEdit, dsInsert] then
    dsCLTreaj.DataSet.post;
  frmCLTCAD.Enabled := true;
  Action := CAFREE;
end;

procedure TFrmCLTReaj.FormDestroy(Sender: TObject);
begin

  EditeDetalhe.Destroy;
  Odetalhe.Destroy;
end;

end.
