unit FServ;

interface

uses
    Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, DBGrids, ExtCtrls, Db, StdCtrls,
  Buttons, ufuncoes, ComCtrls, ToolWin, ImgList, DBActns, ActnList, funcoes_edite,
  Mask,DBCtrls,
     ntableAdo,System.JSON,
  ADODB,  funcoes_server,DBXJSON,funcoes_uti,funcoes_conversao,
  System.Actions, System.ImageList;//, nTable1, DBTables, funcoes




type
  TFrmServ = class(TForm)
    Panel1: TPanel;
    DBGrid1: TDBGrid;
    ToolBar1: TToolBar;
    ToolInserte: TToolButton;
    ToolButton2: TToolButton;
    ToolButton3: TToolButton;
    ToolButton4: TToolButton;
    ToolButton5: TToolButton;
    ToolButton6: TToolButton;
    ToolButton7: TToolButton;
    ToolButton8: TToolButton;
    ToolButton9: TToolButton;
    ToolButton10: TToolButton;
    ToolButton13: TToolButton;
    ToolButton1: TToolButton;
    ds1Servico: TDataSource;
    ActionList1: TActionList;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    Sair: TDataSetInsert;
    imprime: TDataSetInsert;
    ImageList1: TImageList;
    Edit1: TEdit;
    Label1: TLabel;
    Label2: TLabel;
    Edit2: TMaskEdit;
    ToolButton11: TToolButton;
    ToolButton12: TToolButton;
    Modelos: TDataSetInsert;
    tblLocalServico: TADODataSet;
    tblLocalServicoid: TIntegerField;
    tblLocalServicocod: TStringField;
    tblLocalServicodesc: TStringField;
    tblLocalServicounid: TStringField;
    tblLocalServicotipo: TStringField;
    tblLocalServicoindice: TBCDField;
    tblLocalServicoapagado: TStringField;
    tblLocalServiconindice: TBCDField;
    QrServico: TADODataSet;
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure DataSetEdit1Execute(Sender: TObject);
    procedure DataSetEdit1Update(Sender: TObject);
    procedure DataSetInsert1Execute(Sender: TObject);
    procedure DataSetInsert1Update(Sender: TObject);
    procedure DataSetDelete1Execute(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure DataSetPost1Execute(Sender: TObject);
    procedure DataSetPost1Update(Sender: TObject);
    procedure DataSetCancel1Execute(Sender: TObject);
    procedure DataSetCancel1Update(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure SairExecute(Sender: TObject);
    procedure Edit1Change(Sender: TObject);
    procedure Label2Click(Sender: TObject);
    procedure Label1Click(Sender: TObject);
    procedure Edit2Change(Sender: TObject);
    procedure ModelosUpdate(Sender: TObject);
    procedure ModelosExecute(Sender: TObject);


  private
    procedure MudeFiltro1;
   // procedure tbl1ServicoNewRecord(DataSet: TDataSet);
   procedure tbl1ServicoNewRecord(DataSet: TDataSet);
    procedure tbl1ServicoBeforePost(DataSet: TDataSet);
    procedure tbl1ServicoBeforeDelete(DataSet: TDataSet);
   procedure Valide_CodServ(Sender: TField);
   procedure tblCLTCadastCODSERvSetText(Sender: TField;
  const Text: String);
   procedure Passa(Sender: TObject);

    { Private declarations }
  public
    oFiltro : TAdoFiltroEspecial;
    ListaExcluir : TList;
    EditeDados : TArmeEdicao;
    IndexGeral : string;
    NaoDelete : boolean;
    AdicioneAoModelo : Boolean;
    NumMOdelo : string;
    FormPadrao : TForm;
    { Public declarations }
  end;
{  TObjDoc = class(TObject)
    tDoc : string;
    tunid : string;
  end;}
 { TObjDoc = class(TObject)
    tDoc : string;
    tunid : string;
    ttp   : string;
    ttipo   : string;
    tprod   : string;
    tnum : string;
  end;
  }


const
COD_A = 0;
DESC_A = 1;
UNID_A = 2;
INDICE_A = 3;
INDICE_B = 4;


var
  FrmServ: TFrmServ;

implementation
uses u_dmadofinan;//DmTrabalho; //, FIndServ;

{$R *.DFM}

procedure TFrmServ.MudeFiltro1;
var
torder : string;
begin

  if (indexGeral = 'ISERV1') then
      torder :=  'ORDER BY COD '
  else  if (indexGeral = 'ISERV2') then
      torder :=  'ORDER BY SERVIC.DESCRI '
  else
      torder := '';

  with oFiltro do
  begin
    oTable.DisableControls;

    oTable := DevolveQuery('SELECT ID,COD,DESC as DESCRI, UNID, TIPO, INDICE,APAGADO,NINDICE FROM SERVIC WHERE ALLTRIM(COD) <> '''' '+torder,
              dmadofinan.PATH_TRABALHO,'',otable);
  {
   0 - ID        : 2
  1 - COD       : '  1 '
  2 - DESC      : 'SERVICOS DIVERSOS        '
  3 - UNID      : '               '
  4 - TIPO      : ' '
  5 - INDICE    : 0.0
  6 - APAGADO   : 'S'
  7 - NINDICE   : 0.0
   }
    oTable.EnableControls;
  end;




end;




procedure TFrmServ.FormCreate(Sender: TObject);
begin
  NaoDelete := false;
  AdicioneAoModelo := false;
  FormPadrao :=nil;
  NumModelo := '';


  oFiltro := TAdoFiltroEspecial.Create(self);

  with oFiltro  do
  begin
     oTable    := tblLocalServico;//.Name := 'tbl1Servico';
     ds1Servico.DataSet := oTable;
     oTable.BeforePost  := tbl1ServicoBeforePost;
     oTable.BeforeDelete  := tbl1ServicoBeforeDelete;
     oTable.OnNewRecord := tbl1ServicoNewRecord;
  end;
  DBGrid1.DataSource := ds1Servico;

  with oFiltro do
  begin
    Campos.Clear;
    Campos.AddValores('COD','Codigo',6,false,0);
    Campos.AddValores('DESCRI','Serviços',35,false,0);
    Campos.AddValores('UNID','Unidade' ,15,false,0);
    Campos.AddValores('INDICE','Indice' ,15,false,0);
    Campos.AddValores('NINDICE','Grupo' ,5,false,0);
  end;


 EditeDados := TArmeEdicao.Create(self,DBGrid1);
 oFiltro.DbGrid := DBGrid1;
  MudeFiltro1;
  oFiltro.ConfigureDBGrid;

  with EditeDados do
  begin
    clear;
    Add('');

    Cabecalho[Count-1,0] := DBGrid1.Columns[COD_A].Title.caption;
    OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[COD_A]);
     with OEdite[Count-1,0] as TDBEdit do
      begin
        onEnter := Passa;
        Field.onValidate := Valide_CodServ;
        Field.onSetTExt := tblCLTCadastCODServSetText;

        with Field as TStringField do
        begin
           EditMask := '999';
        end;
      end;



     Add('');
    Cabecalho[Count-1,0] := DBGrid1.Columns[DESC_A].Title.caption;
    OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[DESC_A]);

    Cabecalho[Count-1,1] := DBGrid1.Columns[UNID_A].Title.caption;
    OEdite[Count-1,1] := CrieDBEDit(DBGrid1.Columns[UNID_A]);

    Add('');
    Cabecalho[Count-1,0] := DBGrid1.Columns[INDICE_A].Title.caption;
    OEdite[Count-1,0] := CrieDBEDit(DBGrid1.Columns[INDICE_A]);

    Cabecalho[Count-1,1] := DBGrid1.Columns[INDICE_B].Title.caption;
    OEdite[Count-1,1] := CrieDBEDit(DBGrid1.Columns[INDICE_B]);
    with  DBGrid1.Columns[INDICE_B].Field as TBCDFIELD do
    begin
        editFormat := '##0';
       DisplayFormat := '##0';
    end;

    armeedicao;
   End;


   with EditeDados do
   begin
       EPanel.Parent := Panel1.Parent;
       Top := Panel1.top + 5 ;
       Left := Panel1.Left + ((Panel1.width - Epanel.width) div 2) - 1;
   end;




end;

procedure TFrmServ.FormDestroy(Sender: TObject);
begin
  EditeDados.Destroy;
  oFiltro.Destroy;

  ListaExcluir.Free;
end;

procedure TFrmServ.tbl1ServicoBeforePost(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;
  GraveRegistro(DataSet,dmadofinan.PATH_TRABALHO,'SERVIC');
end;
procedure TFrmServ.tbl1ServicoBeforeDelete(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Exclusão?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
     Abort;
  DeleteRegistro(DataSet,dmadofinan.PATH_TRABALHO,'SERVIC');
end;


procedure TFrmServ.tbl1ServicoNewRecord(DataSet: TDataSet);
var
pesqTable : TAdoDataSet;

tnum : integer;

begin
   tnum := 0;
   pesqTable := TAdoDataSet.Create(self);
   pesqTable := DevolveQuery('Select distinct COD FROM SERVIC where ALLTRIM(COD) <> '''' ORDER BY COD',dmadofinan.PATH_TRABALHO,
                    '',pesqTable);
   with PesqTable do
   begin
     tnum := 1;
     while not eof do
     begin
       try
          strtoInt(trim(PesqTable.fieldbyName('COD').asString))
       except
           next;
           continue;
       end;
       if (tnum = strtoInt(trim(PesqTable.fieldbyName('COD').asString))) then
       begin
          next;
          inc(tnum,1);
       end
       else
         break;
     end;
   end;
   if tnum <> 0 then
   begin
      oFiltro.oTable.FieldByName('COD').asString :=
         PTInttoStr(tnum,3);

   end;
   PesqTable.Destroy;
end;






procedure TFrmServ.tblCLTCadastCODSERvSetText(Sender: TField;
  const Text: String);
begin
try
  (Sender as TStringField).value := ConvertaStr(Text,3);
except
   raise;
end;

end;


procedure TFrmServ.Valide_CodServ(Sender: TField);
function EmissorExiste(tcampo:string):Boolean;
var
  arrayjson : TJSonArray;

begin
result := false;

   arrayjson := GenericoPesquisaCampo('Select COD FROM SERVIC WHERE COD = '''+tcampo+'''',
             DmAdofinan.PATH_TRABALHO);
   if (arrayjson.Size = 0) then
       result := false
   else
       result := true;
end;



begin
  with Sender as TStringField do
  begin
     if (DataSet.State in [dsInsert,dsEdit]) and (EmissorExiste(value) = true ) then
     begin
        raise EInvalidOp.CreateFmt('Codigo  já Existe',[]);
     end;
  end;

end;

procedure TFrmServ.Passa(Sender: TObject);
function EmissorExiste(tcampo:string):Boolean;
var
  arrayjson : TJSonArray;

begin
result := false;

   arrayjson := GenericoPesquisaCampo('Select COD FROM SERVIC WHERE COD = '''+tcampo+'''',
             DmAdofinan.PATH_TRABALHO);
   if (arrayjson.Size = 0) then
       result := false
   else
       result := true;
end;




begin

with Sender as TDBEdit do
begin
   if  (Field.isNull) then exit;
   with Field as TStringField do
   begin
     if (trim(value) = '') then exit;
     if  (EmissorExiste(value) = true ) then
     begin
           SelectNext(Sender as TwinCOntrol,true,true);
     end;
   end;


end;

end;




procedure TFrmServ.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeDados <> nil) and (Ds1Servico <> nil) then  // pecando por excesso
  begin
    EditeDados.Edite;
    Ds1Servico.Edit;
  end;
end;

procedure TFrmServ.DataSetEdit1Update(Sender: TObject);
begin
 if (EditeDados <> nil) and (Ds1Servico <> nil) and (Ds1Servico.Dataset <> nil) then
   (Sender as TAction).Enabled := Ds1Servico.DataSet.Active and Ds1Servico.DataSet.CanModify
        and not (Ds1Servico.DataSet.State in [dsEdit])
else
   (Sender as TAction).enabled := false;
end;

procedure TFrmServ.DataSetInsert1Execute(Sender: TObject);
begin

 if EditeDados <> nil then
 begin
    EditeDados.Inserte;
    Ds1Servico.Dataset.Insert;
 end;

end;

procedure TFrmServ.DataSetInsert1Update(Sender: TObject);
begin
if (EditeDados <> nil) and (Ds1Servico <> nil) and (Ds1Servico.Dataset <> nil) then
   (Sender as TAction).Enabled := Ds1Servico.DataSet.Active and Ds1Servico.DataSet.CanModify
        and not (Ds1Servico.DataSet.State in [dsEdit,dsInsert])
else
   (Sender as TAction).enabled := false;
end;



procedure TFrmServ.DataSetDelete1Execute(Sender: TObject);
begin
  Ds1Servico.Dataset.delete;
end;

procedure TFrmServ.DataSetDelete1Update(Sender: TObject);
begin
 if (Ds1Servico <> nil)  and (Ds1Servico.Dataset <> nil) then
    (Sender as TAction).Enabled := Ds1Servico.DataSet.Active and Ds1Servico.DataSet.CanModify
            and not (Ds1Servico.DataSet.Bof and Ds1Servico.DataSet.Eof)
            and not (Ds1Servico.DataSet.State in [dsEdit,dsInsert])
            and (not NaoDelete)
 else
    (Sender as TAction).enabled := false;


end;

procedure TFrmServ.DataSetPost1Execute(Sender: TObject);
//var
 // lNx: Integer;
begin

 if Ds1Servico.Dataset.State in [ dsInsert,dsEdit ] then
   try
     Ds1Servico.Dataset.Post;
   except
     Ds1Servico.DataSet.Cancel;
    end
    else
      Ds1Servico.Dataset.Cancel;

end;

procedure TFrmServ.DataSetPost1Update(Sender: TObject);
begin
   if (EditeDados <> nil) and (Ds1Servico <> nil) and (Ds1Servico.Dataset <> nil) then
     (Sender as TAction).Enabled := Ds1Servico.DataSet.Active and Ds1Servico.DataSet.CanModify
        and  (Ds1Servico.DataSet.State in dsEditModes)
   else
     (Sender as TAction).enabled := false;

end;

procedure TFrmServ.DataSetCancel1Execute(Sender: TObject);
begin
  Ds1Servico.Dataset.Cancel;
end;


procedure TFrmServ.DataSetCancel1Update(Sender: TObject);
begin
 if (EditeDados <> nil) and (Ds1Servico <> nil) and (Ds1Servico.Dataset <> nil) then
   (Sender as TAction).Enabled := Ds1Servico.DataSet.Active and Ds1Servico.DataSet.CanModify
        and  (Ds1Servico.DataSet.State in dsEditModes)
else
   (Sender as TAction).enabled := false;


end;

procedure TFrmServ.SairUpdate(Sender: TObject);
begin
if Ds1Servico.Dataset <> nil then
  begin
    if (Ds1Servico.Dataset.State in dsEditModes)then
       (Sender as TAction).enabled := false
    else  (Sender as TAction).enabled := true;
  end
  else
   (Sender as TAction).enabled := true;

end;

procedure TFrmServ.FormClose(Sender: TObject; var Action: TCloseAction);
begin
action := CAFree;
end;

procedure TFrmServ.SairExecute(Sender: TObject);
begin
CLOSE;
end;

procedure TFrmServ.Edit1Change(Sender: TObject);
var
bMark : TBytes;
achou : boolean;
begin
 with edit1 do
 begin
   if Edit1.text <> '' then
   begin
     with oFiltro.oTable do
     begin
       bMark := GetBookMark;
       disablecontrols;
       first;
       achou := false;
       while not eof do
       begin
         if Edit1.text = copy(Fieldbyname('DESCRI').asString,1,Length(Edit1.text)) then
         begin
            achou := true;
            bMark := GetBookMark;
            break;
         end;
         next;
       end;
       gotobookmark(bMark);
       Freebookmark(bMark);
       //Refresh;
       enablecontrols;
      // dbGrid1.Refresh;
     end;
   end;
 end;
end;

procedure TFrmServ.Label2Click(Sender: TObject);
begin
  if indexGeral <> 'ISERV1' then
  begin
     indexGeral := 'ISERV1';
     MudeFiltro1;
  end;

end;

procedure TFrmServ.Label1Click(Sender: TObject);
begin
  if indexGeral <> 'ISERV2' then
  begin
     indexGeral := 'ISERV2';
     MudeFiltro1;
  end;
end;

procedure TFrmServ.Edit2Change(Sender: TObject);

var
bMark : TBytes;

begin
 with edit2 do
 begin
   if Edit2.text <> '' then
   begin
     with oFiltro.oTable do
     begin
       bMark := GetBookMark;
       disablecontrols;
       first;

       while not eof do
       begin
         if Complete(Edit2.text,3) = copy(Fieldbyname('COD').asString,1,Length(complete(Edit2.text,3))) then
         begin

            bMark := GetBookMark;
            break;
         end;
         next;
       end;
       gotobookmark(bMark);
       Freebookmark(bMark);
       //Refresh;
       enablecontrols;
     //  dbGrid1.Refresh;

     end;
   end;
 end;

end;

procedure TFrmServ.ModelosUpdate(Sender: TObject);
begin
 if (Ds1Servico <> nil)  and (Ds1Servico.Dataset <> nil) then
    (Sender as TAction).Enabled := Ds1Servico.DataSet.Active and Ds1Servico.DataSet.CanModify
            and not (Ds1Servico.DataSet.Bof and Ds1Servico.DataSet.Eof)
            and not (Ds1Servico.DataSet.State in [dsEdit,dsInsert]) and
            AdicioneaoModelo
 else
    (Sender as TAction).enabled := false;


end;

procedure TFrmServ.ModelosExecute(Sender: TObject);
var
QrMod : TAdoDataSet;
seq, tdesc : string;
tactive : Boolean;
ObjGuarde : TObjDOC;
begin
if nummodelo <> '' then
begin
   seq := '';
   QrMod := TAdoDAtaSet.Create(self);
   QrMod := DevolveQuery('SELECT * FROM MODELO '+  //
         ' WHERE NUM = '''+ NumModelo+''' ORDER BY SEQ ',dmadofinan.PATH_TRABALHO,'',QrMod);
   with QrMod do
   begin
     tdesc:= '';
     if RecordCount > 0 then
     begin
       first;
       tdesc := FieldbyName('DESCRI').asString;
       while not eof do
       begin
          if FieldbyName('COD').asString =
             ds1Servico.DataSet.FieldbyName('COD').asString then
          begin
             seq := '';
             ShowMessage('Servico já Relacionado ao Modelo');
             break;
          end;
          seq := FieldbyName('SEQ').asString;
          if trim(seq) = '' then seq := '  0';
          next;
       end;
     end;
     QrMod.Destroy;
     if seq = '' then exit;
   end;

   if not(MessageDlg('Confirma Relação do Servico com o Modelo:'+tdesc+'?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
   begin
      exit;
   end;

   with QrMod do
   begin
      insert;
      FieldbyName('NUM').asString := NumModelo;
      FieldbyName('COD').asString := ds1Servico.DataSet.FieldbyName('COD').asString;
      FieldbyName('SEQ').asString := complete(trim(inttostr(strtoInt(trim(seq)))),3);
      GraveRegistro(QrMod,dmadofinan.PATH_TRABALHO,'MODELO');
      post;
   end;

   if (formPadrao <> nil) then
      if (FormPadrao.ActiveControl <> nil) then
      begin
         if (upperCase(FormPadrao.ActiveControl.Name) = 'DBCBSERVICOS2') or
           (Uppercase(FormPadrao.ActiveControl.Name) = 'DBCBSERVICOS') or
           (Uppercase(FormPadrao.ActiveControl.Name) = 'DBCBSERVICOS_EST')
            then
         begin
         with (FormPadrao.ActiveControl) as TDBComboBox do
         begin
               Items.Clear;
                QrServico:=
                DevolveQuery('SELECT MODELO.NUM,MODELO.SEQ,MODELO.COD,MODELO.DESCRI as Descricao,'+
                 'Serv.Cod as Codserv, SERV.DESCRI as DescServ,MODELO.TIPO,MODELO.PROD FROM MODELO, '+
                 ' SERVIC.DBF SERV WHERE (MODELO.COD = SERV.COD) AND '+
                 ' (ALLTRIM(MODELO.COD) <> '''') AND '+
                 ' (MODELO.NUM = '''+Nummodelo + ''') ORDER BY SERV.DESCRI  ',
                    dmadofinan.PATH_TRABALHO,'',QrServico);

               with QrServico do
               begin
               while not eof do
               begin
                 objGuarde := TObjDoc.Create;
                 objGuarde.tdoc := fieldbyName('CodServ').asString;
                 Items.AddObject(fieldbyName('CodServ').asString + ' '+fieldbyName('DescServ').asString,objGuarde);
                 next;
               end;
               end;
               ItemIndex := Items.IndexOf(ds1Servico.DataSet.fieldbyName('Cod').asString + ' '+ds1Servico.DataSet.fieldbyName('DESCRI').asString);
               refresh;
            end;

      end;

   end;
   QrMod.Destroy;
end;


end;

end.
