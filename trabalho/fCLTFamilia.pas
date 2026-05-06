unit fCLTFamilia;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, DBGrids, ExtCtrls, DB, ADODB,ntableado,funcoes_server,
  funcoes_edite, Vcl.ImgList, Vcl.ComCtrls, Vcl.ToolWin;//, u_DMADO;

type
  TFrmCLTFAmilia = class(TForm)
    Panel1: TPanel;
    DBGrid1: TDBGrid;
    dsCLTFAMILIA: TDataSource;
    adoFilho: TADODataSet;
    adoFilhoid: TIntegerField;
    adoFilhocodcad: TStringField;
    adoFilhonome: TStringField;
    adoFilhonasc: TDateField;
    adoFilhodata_cad: TDateField;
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
    ToolSair: TToolButton;
    ImageList1: TImageList;
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure DBGrid1Exit(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormKeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);
    procedure FormDestroy(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure ToolInserteClick(Sender: TObject);
    procedure ToolEditarClick(Sender: TObject);
    procedure ToolDeleteClick(Sender: TObject);
  private
    { Private declarations }
    MestreBookMark : TBytes;//TArray<System.Byte>;

    procedure tblFamiliaBeforePost(DataSet: TDataSet);
    procedure tblFamiliaBeforeDelete(DataSet: TDataSet);

  public
    Odetalhe : TAdoFiltroEspecial;
    EditeDetalhe :TArmeEdicao;
    paicodcad : string;
    { Public declarations }
  end;

var
  FrmCLTFAmilia: TFrmCLTFAmilia;

implementation


uses U_DmAdoFinan, FCLTCAD;

{$R *.DFM}

procedure TFrmCLTFamilia.DBGrid1Exit(Sender: TObject);
var
velhoestado : TDataSetState;
begin
  velhoestado := DsCLTFamilia.DataSet.State;
  if DsCLTFamilia.DataSet.State in [dsEdit,dsInsert] then
  begin
     try
      DsCLTFamilia.DataSet.post;
      except
         if velhoestado in [dsEdit] then
         begin
            Keybd_Event(VK_ESCAPE,0,0,0);
            Keybd_Event(VK_ESCAPE,0,KEYEVENTF_KEYUP,0);
         end;
         DBGrid1.SetFocus;

      end;
  end;
end;

procedure TFrmCLTFamilia.FormKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
   if (key = vk_escape) then begin
      if (ActiveControl.ClassName = 'TDBGrid') then begin
         if (TDBGrid(ActiveControl).DataSource.Dataset = nil) then
            close
         else
            if not (TDBGrid(ActiveControl).DataSource.DataSet.State in [dsEdit,dsInsert]) then
            close;
      end
      else
        close;
   end;

end;


procedure TFrmCLTFamilia.FormCreate(Sender: TObject);
var
i : integer;
begin

frmCLTCAD.Enabled := false;
   SysUtils.FormatSettings.TwoDigitYearCenturyWindow := 20;
   oDetalhe := TAdoFiltroEspecial.create(self);


  MestreBookMark :=   frmCLTCAD.oMestre.oTable.GetBookmark;

  ADOFilho := DevolveQuery('select * from cltfilho where id = null',
    dmadofinan.Path_trabalho, '', ADOFilho);

  with oDetalhe do
  begin
   oTable := AdoFilho;
   oTable.Name := 'TabCLTFam';
   dsCLTFamilia.DataSet := oTable;
   oTable.BeforePost := tblFamiliaBeforePost;
   oTable.BeforeDelete := tblFamiliaBeforeDelete;
   DBGrid := DBGrid1;
  end;
  Odetalhe.Campos.Clear;

      Odetalhe.Campos.AddValores('NOME', 'Nome Filho(a)', 35, false, 0);
      Odetalhe.Campos.AddValores('NASC', 'Dta Nasc', 10, false, 0);
      Odetalhe.Campos.AddValores('DATA_CAD', 'Dta Cadastro', 10, false, 0);
      //Odetalhe.Campos.AddValores('MIN_CALC', 'Sal.Min.Base', 12, false, 0);

      Odetalhe.DBGrid.DataSource := dsCLTFamilia;
      Odetalhe.ConfigureDBGrid;
      { if (oDetalhe.oTable.Fields.FindField('REAJ') <> nil) then
        with oDetalhe.oTable.Fields.FindField('REAJ') as TBCDField do
        begin
        DisplayFormat := '##,##0.000000';
        EditFormat :=   '##,##0.000000';
        end;
        if (oDetalhe.oTable.Fields.FindField('PERCCONF') <> nil) then
        with oDetalhe.oTable.Fields.FindField('PERCCONF') as TBCDField do
        begin
        DisplayFormat := '##,##0.000000';
        EditFormat :=   '##,##0.000000';
        end;
      }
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

          Cabecalho[Count - 1, 1] := DBGrid1.Columns[2].Title.Caption;
          OEdite[Count - 1, 1] := CrieDBEDit(DBGrid1.Columns[2]);

        end;
        EditeDetalhe.ArmeEdicao;
  with EditeDetalhe do
    begin
      EPanel.Parent := Panel1.Parent;
      Top := Panel1.Top + 60;
      Left := Panel1.Left + 30; // + ((PnGrid.width - Epanel.width) div 2) - 1;
    end;



end;

procedure TFrmCLTFAmilia.tblFamiliaBeforeDelete(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Exclusao?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;
  DeleteRegistro(DataSet,dmadofinan.PATH_TRABALHO,'CLTFILHO');

end;

procedure TFrmCLTFamilia.tblFamiliaBeforePost(DataSet: TDataSet);
var
tid : integer;
str : string;
begin
  if (DataSet.FieldByName('NASC').isNull or
     DataSet.FieldByName('NOME').isNull or
     DataSet.FieldByName('DATA_CAD').isNull ) then
  begin
     ShowMessage('Complete Informações');
     Abort;
  end;

  if not(MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;
 DataSet.FieldByName('CODCAD').AsString := frmCLTCAD.oMestre.oTable.FieldByName('CODCAD').AsString;
 GraveRegistro(DataSet,DmAdoFinan.PATH_TRABALHO,'CLTFILHO');
end;



procedure TFrmCLTFAmilia.ToolDeleteClick(Sender: TObject);
begin
dsCLTFamilia.DataSet.Delete;
end;

procedure TFrmCLTFAmilia.ToolEditarClick(Sender: TObject);
begin
//
  if (EditeDetalhe <> nil) and (dsCLTFamilia <> nil) then //
    begin
      EditeDetalhe.Edite;
      dsCLTFamilia.DataSet.Edit;
    end;

end;

procedure TFrmCLTFAmilia.ToolInserteClick(Sender: TObject);
begin
  if (EditeDetalhe <> nil) and (dsCLTFamilia <> nil) then //
    begin
      EditeDetalhe.Inserte;
      dsCLTFamilia.DataSet.Insert;
    end;

end;

procedure TFrmCLTFAmilia.FormClose(Sender: TObject;
  var Action: TCloseAction);
var
ndep : integer;
begin
  if dsCLTFamilia.DataSet.State in [dsEdit,dsInsert] then
     dsCLTFamilia.DataSet.post;

 frmCLTCAD.adoCLtFilhosMenores := DevolveQuery(frmCLTCAD.strfilhosmenores,
              dmadofinan.PATH_TRABALHO,'',frmCLTCAD.adoCLtFilhosMenores );

 frmCLTCAD.oMestre.oTable.GotoBookmark(MestreBookMark);
 frmCLTCAD.tblCLTCadastCalcFields(frmCLTCAD.oMestre.oTable);
 frmCLTCAD.Enabled := true;
 Action := CAFREE;
end;




procedure TFrmCLTFAmilia.FormDestroy(Sender: TObject);
begin
EditeDetalhe.Destroy;
oDetalhe.destroy;
end;

procedure TFrmCLTFAmilia.FormActivate(Sender: TObject);
var
i : integer;
begin
if paicodcad <> frmCLTCAD.oMestre.oTable.FieldbyName('CODCAD').asString then
begin
  with oDetalhe do
  begin
     otable.DisableControls;
     for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
  end;
   oDetalhe.oTable := DevolveQuery('SElect *   from cltfilho where CODCAD = '''+ frmCLTCAD.oMestre.oTable.FieldbyName('CODCAD').asString+'''',
              dmadofinan.PATH_TRABALHO,'',oDetalhe.oTable);

 with oDetalhe do
 begin
   oTable.EnableControls;

   if oTable.active = false then oTable.active := true;
   oTable.First;
 end;
 end;
end;


end.
