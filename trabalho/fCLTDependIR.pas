unit fCLTDependIR;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, DBGrids, ExtCtrls, DB, ADODB,ntableado,funcoes_server,
  funcoes_edite;//, u_DMADO;
  //ADODb, nTable1, DBTables, funcoes_edite,dbfuncoes,
  //Data.DB;

type
  TFrmCLTDependIR = class(TForm)
    Panel1: TPanel;
    DBGrid1: TDBGrid;
    dsCLTIRDEPEND: TDataSource;
    ADOIrDepend: TADODataSet;
    ADOIrDependid: TIntegerField;
    ADOIrDependcodcad: TStringField;
    ADOIrDependdata: TDateField;
    ADOIrDependndepend: TBCDField;
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure DBGrid1Exit(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormKeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);
    procedure FormDestroy(Sender: TObject);
    procedure FormActivate(Sender: TObject);
  private
    { Private declarations }
    MestreBookMark : TBytes;
    procedure tblFamiliaBeforePost(DataSet: TDataSet);
    procedure tblFamiliaBeforeDelete(DataSet: TDataSet);
  public
    Odetalhe : TADoFiltroEspecial;

    paicodcad : string;
    { Public declarations }
  end;

var
  FrmCLTDependIR: TFrmCLTDependIR;

implementation


uses  FCLTCAD,u_dmadofinan;

{$R *.DFM}

procedure TFrmCLTDependIR.DBGrid1Exit(Sender: TObject);
var
velhoestado : TDataSetState;
begin
  velhoestado := DsCLTIRDEPEND.DataSet.State;
  if DsCLTIRDEPEND.DataSet.State in [dsEdit,dsInsert] then
  begin
     try
      DsCLTIRDEPEND.DataSet.post;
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

procedure TFrmCLTDependIR.FormKeyDown(Sender: TObject; var Key: Word;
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


procedure TFrmCLTDependIR.FormCreate(Sender: TObject);
var
i : integer;
begin
   SysUtils.FormatSettings.TwoDigitYearCenturyWindow := 20;
   oDetalhe := TAdoFiltroEspecial.create(self);

 // frmCLTCAD.oMestre.oTable.GOTOAtual;
   MestreBookMark :=   frmCLTCAD.oMestre.oTable.GetBookmark;

  with oDetalhe do
  begin
   oTable := AdoIrDepend;
   oTable.Name := 'TabCLTIRDEPEND';

   dsCLTIRDEPEND.DataSet := oTable;
   oTable.BeforePost := tblFamiliaBeforePost;
   oTable.BeforeDelete := tblFamiliaBeforePost;
 //  oTable.AfterPost := tblFamiliaAfterPost;
 //  oTable.AfterDelete := tblFamiliaAfterPost;


  end;


end;


procedure TFrmCLTDependIR.tblFamiliaBeforeDelete(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Exclusao?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;
  DeleteRegistro(DataSet,dmadofinan.PATH_TRABALHO,'IRDEPEND')
end;

procedure TFrmCLTDependIR.tblFamiliaBeforePost(DataSet: TDataSet);
begin
  if (DataSet.FieldByName('DATA').isNull or
     DataSet.FieldByName('NDEPEND').isNull ) then
  begin
     ShowMessage('Complete Informações');
     Abort;
  end;

  if not(MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;
  DataSet.FieldbyName('CODCAD').asString := frmCLTCAD.oMestre.oTable.FieldbyName('CODCAD').asString;
  GraveRegistro(DataSet,dmadofinan.PATH_TRABALHO,'IRDEPEND');
end;


procedure TFrmCLTDependIR.FormClose(Sender: TObject;
  var Action: TCloseAction);
var
ndep : integer;
begin
  if dsCLTIRDepend.DataSet.State in [dsEdit,dsInsert] then
     dsCLTIRDepend.DataSet.post;
//  dsCLTIRDepend.DataSet.active := false;


 frmCLTCAD.adoCLtDependIr := DevolveQuery(frmCLTCAD.strfilhosdependIr,
              dmadofinan.PATH_TRABALHO,'',frmCLTCAD.adoCLtDependIr );

frmCLTCAD.oMestre.oTable.GotoBookmark(MestreBookMark);

frmCLTCAD.tblCLTCadastCalcFields(frmCLTCAD.oMestre.oTable);

 Action := CAFREE;
end;




procedure TFrmCLTDependIR.FormDestroy(Sender: TObject);
begin
oDetalhe.destroy;
end;

procedure TFrmCLTDependIR.FormActivate(Sender: TObject);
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
   oDetalhe.oTable := DevolveQuery('SElect *   from irdepend where CODCAD = '''+ frmCLTCAD.oMestre.oTable.FieldbyName('CODCAD').asString+'''',
              dmadofinan.PATH_TRABALHO,'',oDetalhe.oTable);

 with oDetalhe do
 begin
   oTable.EnableControls;
   oTable.First;
 end;
 end;
end;




end.
