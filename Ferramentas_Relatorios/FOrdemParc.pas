unit FOrdemParc;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ExtCtrls, Db,  DBCtrls, Grids, DBGrids, ComCtrls, StdCtrls,
  Buttons, Mask,  ADODB, funcoes_server,
  ntableAdo, // DBFuncoes,
  DBXJSON, funcoes_uti, funcoes_conversao, Vcl.ToolWin, Vcl.ImgList,
  Vcl.DBActns, System.Actions, Vcl.ActnList;

type
  TFrmOrdemParc = class(TForm)
    Panel1: TPanel;
    dsFecha: TDataSource;
    DBGridPFecha: TDBGrid;
    dtData: TDateTimePicker;
    BitBtn1: TBitBtn;
    BitBtn2: TBitBtn;
    dsGleba: TDataSource;
    cbFirma: TComboBox;
    Label1: TLabel;
    Label2: TLabel;
    edPreco: TEdit;
    adoParc: TADODataSet;
    adoFecha: TADODataSet;
    ActionList1: TActionList;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    Imprime: TDataSetInsert;
    Sair: TDataSetInsert;
    ImageList1: TImageList;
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
    ToolButton14: TToolButton;
    procedure AdoFechaBeforePost(DataSet: TDataSet);
    procedure AdoFechaBeforeDelete(DataSet: TDataSet);
    procedure FormActivate(Sender: TObject);
    procedure qrFechaGLEBASetText(Sender: TField; const Text: String);
    procedure DBGridPFechaColEnter(Sender: TObject);
    procedure dtDataChange(Sender: TObject);
    procedure cbFirmaChange(Sender: TObject);
    procedure edPrecoExit(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure DBNavPvendaClick(Sender: TObject; Button: TNavigateBtn);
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
    procedure DBGridPFechaColExit(Sender: TObject);

  private
    { Private declarations }
    tsetor : string;
    oFiltro : TAdoFiltroEspecial;
  public
    { Public declarations }
    tprod, tcont, tsafra: string;
  end;

  NovoObj = class(TObject)
    cod: string;
  end;

 TObjParc = class(TObject)
    codparc: string;
    ncontra: string;
    // tunid : string;

  end;

var
  FrmOrdemParc: TFrmOrdemParc;

implementation

uses u_dmadofinan;
{$R *.DFM}

procedure TFrmOrdemParc.AdoFechaBeforeDelete(DataSet: TDataSet);
begin
  if MessageDlg('Deleta?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
     Abort;

 DeleteRegistro(DataSet,dmadofinan.PATH_TRABALHO,'PFECHA');

end;

procedure TFrmOrdemParc.AdoFechaBeforePost(DataSet: TDataSet);
var
  tpreco: double;
begin
  if (edPreco.Text = '') and (DataSet.State in [dsInsert, dsEdit]) then
  begin
    ShowMessage('Preencha Preco');
    abort;
  end;
  try
    tpreco := checkstrtofloat(edPreco.Text);
  except
    ShowMessage('Numero Invalido');
    raise;
  end;


  if ((DataSet.FieldByName('GLEBA').asString = '') or
     (DataSet.FieldByName('SETOR').asString = '') or
      (DataSet.FieldByName('NCONTRA').asString = '') or
     ( DataSet.FieldByName('CODPARC').asString = '')) then

   begin
      ShowMessage('GLEBA ou SETOR ou CODIGO PARCEIRO ou Numero CONTRATO PARC INVALIDOS');
      Abort;
   end;



  if MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0) = mrNo
  then
    abort
  else if (DataSet.State = dsInsert) then
  begin
    DataSet.FieldByName('PROD').asString := tprod;
    DataSet.FieldByName('SAFRA').asString := tsafra;
    DataSet.FieldByName('CONT').asString := tcont;
    DataSet.FieldByName('DOC').asString := 'OBJTRANSF';
    DataSet.FieldByName('DATA').asDateTime := dtData.DateTime;
    //DataSet.FieldByName('Gleba').asString :=
   // DataSet.FieldByName('setor').asString := SetorAtual(DataSet.FieldByName('Gleba').asString);
    DataSet.FieldByName('Valor').asFloat :=
      (DataSet.FieldByName('Quant').asFloat * tpreco);
    if cbFirma.ItemIndex > 0 then
      DataSet.FieldByName('FIRMA').asString :=
        NovoObj(cbFirma.Items.Objects[cbFirma.ItemIndex]).cod;
    //BeforePostGereMax_Id(DataSet);
  end
  else if (DataSet.State = dsEdit) then
  begin
    DataSet.FieldByName('DATA').asDateTime := dtData.DateTime;
    DataSet.FieldByName('DOC').asString := 'OBJTRANSF';
  //  DataSet.FieldByName('setor').asString := SetorAtual(DataSet.FieldByName('Gleba').asString);
    if DataSet.FieldByName('Valor').asFloat <>
      (DataSet.FieldByName('Quant').asFloat * tpreco) then
      DataSet.FieldByName('Valor').asFloat :=
        (DataSet.FieldByName('Quant').asFloat * tpreco);
    if cbFirma.ItemIndex > 0 then
      DataSet.FieldByName('FIRMA').asString :=
        NovoObj(cbFirma.Items.Objects[cbFirma.ItemIndex]).cod;
  end;
  DataSet.FieldByName('Preco').asFloat := tpreco;
  DataSet.FieldByName('DOC').asString := 'DOCFISC';



  GraveRegistro(DataSet,dmadofinan.PATH_TRABALHO,'PFecha');

end;

procedure TFrmOrdemParc.FormActivate(Sender: TObject);
var
  guarde: NovoObj;
  statusFirma: boolean;
  tcodfirma: string;
  ind: integer;
  str: string;
begin
 //   id, data, safra, prod, cont, quant, valor, doc, preco, firma, gleba, setor, codparc, ncontra
  str := 'Select * from PFECHA  ' + ' where '+
        'SAFRA = ''' + tsafra + ''' ' +
    ' and PROD = ''' + tprod + ''' ' + ' and CONT = ''' + tcont + ''' ';

  adoFecha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoFecha);
  AdoFecha.BeforePost := AdoFechaBeforePost;
   AdoFecha.BeforeDelete := AdoFechaBeforeDelete;
  with adoFecha do
  begin
    FieldByName('DATA').EditMask := '99/99/9999;1; ';
    with FieldByName('QUANT') as TBCDField do
    begin
      EditFormat := '#,###,##0.00';
      DisplayFormat := '#,###,##0.00';
    end;
    with FieldByName('VALOR') as TBCDField do
    begin
      EditFormat := '#,###,##0.00';
      DisplayFormat := '#,###,##0.00';
    end;
    with FieldByName('GLEBA') as TStringField do
    begin
      EditMask := '9999;1; ';
    end;

  end;









  adoFecha.First;
  if not adoFecha.FieldByName('Data').isNull then
    dtData.DateTime := adoFecha.FieldByName('Data').asDateTime
  else
    dtData.DateTime := Date;

  if not adoFecha.FieldByName('Firma').isNull then
    tcodfirma := copy(adoFecha.FieldByName('Firma').asString, 1, 2)
  else
    tcodfirma := '';

  cbFirma.Items.Clear;
  cbFirma.Text := '';
  ind := -1;
  dmadofinan.AtualQuery('FIRMA');
  with dmadofinan.qrFirmas do
  begin
    First;
    while not eof do
    begin
      guarde := NovoObj.Create;
      guarde.cod := FieldByName('COD').asString;
      cbFirma.Items.AddObject(FieldByName('DESCRI').asString, guarde);
      if (tcodfirma <> '') and (tcodfirma = guarde.cod) then
        ind := cbFirma.Items.Count - 1;
      next;
    end;
    // Active := false;
  end;


  if cbFirma.Items.Count > 0 then
    cbFirma.ItemIndex := ind;

  with DBGridPFecha do
  begin
    Columns[0].Title.Caption := 'Setores';
//    Columns[0].ReadOnly := true;
    Columns[1].Title.Caption := 'Gleba';
    Columns[2].Title.Caption := 'Quant.';
    Columns[3].Title.Caption := 'Valor';
    Columns[3].ReadOnly := true;
  end;

end;

procedure TFrmOrdemParc.FormCreate(Sender: TObject);
var
adosetores:TadoDataSet;
begin
//oFiltro := TAdoFiltroEspecial.Create(self);
//adoFecha := DevolveQuery('SELECT * FROM PFECHA WHERE ID = 0',dmadofinan.PATH_TRABALHO,
  //  '',adofecha);
adosetores := TadoDataSet.Create(self);


adoSetores :=
  DevolveQuery('SELECT * FROM SETORES where (alltrim(DESCRI) <> '''') and (ALLTRIM(DTOS(FIM)) = '''') order by cod',dmadofinan.PATH_TRABALHO,'', adosetores);
while not adosetores.eof do
begin
   if adosetores.FieldByName('COD').AsString > '10'  then
   begin
      adosetores.Next;
      continue;

   end;
   DBGridPFecha.Columns[0].PickList.Add(adosetores.FieldByName('COD').AsString);
   adosetores.Next;
end;




end;

procedure TFrmOrdemParc.qrFechaGLEBASetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
     TStringField(Sender).value := copy(Text, 1, 4);
end;



procedure TFrmOrdemParc.DBGridPFechaColEnter(Sender: TObject);
var
str : string;
oparceiro : TObjParc;
begin
  with Sender as TDBGrid do
  begin
    if (SelectedIndex = 1)then //DataSource.DataSet.Eof
      if (tsetor <> Columns[0].Field.value) and (Columns[0].Field.value <> '')then
      begin
        tsetor := Columns[0].Field.value;
        str :=  'SELECT Contrato.nCONTRA, parceiro.cod, CONTRATO.GLEBA, PARCEIRO.NOME FROM CONTRATO,PARCEIRO,GLEBAS '+
      ' WHERE  (CONTRATO.COD = PARCEIRO.COD) '+
      ' AND (CONTRATO.GLEBA = GLEBAS.COD)'+
         ' AND (CONTRATO.INICIO <= CTOD(''' + formatdatetime('mm/dd/yyyy', dtData.DateTime) + ''') AND '+
         ' CONTRATO.FIM >= CTOD(''' + formatdatetime('mm/dd/yyyy', dtData.DateTime) + '''))'+
      ' and  (GLEBAS.SETOR = '''+Columns[0].Field.value+''')' +
      ' order by CONTRATO.GLEBA';

        adoParc := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',adoParc);
        AdoFecha.BeforePost := AdoFechaBeforePost;
        AdoFecha.BeforeDelete := AdoFechaBeforeDelete;
        with DBGridPFecha do
        begin
          Columns[1].PickList.Clear;
          AdoParc.First;
          while not(AdoParc.eof = true) do
          begin
            oparceiro := TObjParc.Create;
            oparceiro.ncontra := AdoParc.FieldByName('nCOntra').asString;
            oparceiro.codparc := AdoParc.FieldByName('cod').asString;
            Columns[1].PickList.AddObject(AdoParc.FieldByName('Gleba').asString +
              AdoParc.FieldByName('Nome').asString,oParceiro);
            AdoParc.next;
          end;
        end;
      end;
  end;

end;

procedure TFrmOrdemParc.DBGridPFechaColExit(Sender: TObject);
var
i : integer;
begin
 with Sender as TDBGrid do
  begin
    if (SelectedIndex = 1) and (DataSource.DataSet.State in [dsInsert,dsEdit]) then
    begin
       for I := 0 to Columns[1].PickList.Count - 1 do
       begin
           if (Columns[1].Field.value =  copy(Columns[1].PickList[i],1,4)) then
           begin
              DataSource.DataSet.FieldByName('CODPARC').AsString := (Columns[1].PickList.Objects[i] as TobjParc).codparc;
              DataSource.DataSet.FieldByName('NCONTRA').AsString := (Columns[1].PickList.Objects[i] as TobjParc).ncontra;
           end;
       end;
       //end;
    end;
  end;
end;

procedure TFrmOrdemParc.DBNavPvendaClick(Sender: TObject; Button: TNavigateBtn);
begin
 if (Button = TnavigateBtn.nbPost) then
 begin
   (Sender as TDBNavigator).DataSource.DataSet.Post;
 end
 else if (Button = TnavigateBtn.nbInsert) then
 begin
   (Sender as TDBNavigator).DataSource.DataSet.Insert;
 end
 else if (Button = TnavigateBtn.nbEdit) then
 begin
   (Sender as TDBNavigator).DataSource.DataSet.Edit;
 end
 else if (Button = TnavigateBtn.nbCancel) then
 begin
   (Sender as TDBNavigator).DataSource.DataSet.Cancel;
 end;



end;

procedure TFrmOrdemParc.dtDataChange(Sender: TObject);
var
  bMark: TBytes;
begin
  if AdoFecha.FieldByName('Data').isNull then
    exit;
  try
    with Sender as TDateTimePicker do
    begin
      if DateTime = AdoFecha.FieldByName('Data').asDateTime then
        exit;
      if (AdoFecha.RecordCount < 1) then exit;
      if MessageDlg('Confirma Alteração da Data?', mtConfirmation,
        [mbYes, mbNo], 0) = mrNo then
        exit;

      bMark := AdoFecha.GetBookmark;
      AdoFecha.BeforePost := nil;
      AdoFecha.DisableControls;
      try
        adoFecha.First;
        while not AdoFecha.eof do
        begin
          AdoFecha.Edit;
          AdoFecha.FieldByName('Data').asDateTime := DateTime;
          GraveRegistro(AdoFecha,dmadofinan.PATH_TRABALHO,'PFECHA');
          AdoFecha.Post;

          // qrFecha.Post;
          AdoFecha.next;
        end;
        AdoFecha.GoToBookMark(bMark);
        AdoFecha.BeforePost := AdoFechaBeforePost;
      finally
        AdoFecha.EnableControls;
      end;
    end;
  except
    ShowMessage('Alteração Mal Sucedida');
  end;
end;

procedure TFrmOrdemParc.cbFirmaChange(Sender: TObject);
var
  bMark: TBytes;
begin
  // if qrFecha.FieldByName('Firma').isNull then
  // exit;
  try
    with Sender as TComboBox do
    begin
      if ItemIndex < 0 then
        exit;
      if NovoObj(Items.Objects[ItemIndex])
        .cod = copy(AdoFecha.FieldByName('Firma').asString, 1, 2) then
        exit;
      if (AdoFecha.RecordCount < 1) then exit;
      if MessageDlg('Confirma Alteração da Firma?', mtConfirmation,
        [mbYes, mbNo], 0) = mrNo then
        exit;

      bMark := AdoFecha.GetBookmark;
      AdoFecha.BeforePost := nil;
      AdoFecha.DisableControls;
      try
        AdoFecha.First;
        while not AdoFecha.eof do
        begin
          AdoFecha.Edit;
          AdoFecha.FieldByName('Firma').asString :=
            NovoObj(Items.Objects[ItemIndex]).cod;
          GraveRegistro(AdoFecha,dmadofinan.PATH_TRABALHO,'PFECHA');
            AdoFecha.Post;

          AdoFecha.next;
        end;
        AdoFecha.GoToBookMark(bMark);
       // QrFecha.FreeBookMark(bMark);
        AdoFecha.BeforePost := AdoFechaBeforePost;
      finally
        AdoFecha.EnableControls;
      end;
    end;
  except
    ShowMessage('Alteração Mal Sucedida');
  end;

end;

procedure TFrmOrdemParc.edPrecoExit(Sender: TObject);
var
  tpreco: double;
  tpreco2: double;
  bMark: TBytes;

begin
  with Sender as TEdit do
  begin
    if modified = true then
    begin
      try
        tpreco := strtofloat(Text);
      except

        ShowMessage('Numero Invalido');
        raise;
      end;
      if AdoFecha.FieldByName('Valor').isNull then
        exit;
      tpreco2 := (AdoFecha.FieldByName('Valor').asFloat /
        AdoFecha.FieldByName('Quant').asFloat);
      if tpreco = tpreco2 then
        exit;
      if (AdoFecha.RecordCount < 1) then exit;
      if MessageDlg('Confirma Alteração Preco Produto?', mtConfirmation,
        [mbYes, mbNo], 0) = mrNo then
        exit;

      bMark := AdoFecha.GetBookmark;
      AdoFecha.BeforePost := nil;
      AdoFecha.DisableControls;
      try
        AdoFecha.First;
        while not AdoFecha.eof do
        begin
          AdoFecha.Edit;
          AdoFecha.FieldByName('Valor').asFloat :=
            (AdoFecha.FieldByName('Quant').asFloat * tpreco);
          GraveRegistro(adoFecha,dmadofinan.PATH_TRABALHO,'PFECHA');
          AdoFecha.next;
        end;
        AdoFecha.GoToBookMark(bMark);

        AdoFecha.BeforePost := AdoFechaBeforePost;
      finally
        AdoFecha.EnableControls;
      end;
    end;
    // showMessage('Alteração Mal Sucedida');

  end;


end;



procedure TFrmOrdemParc.DataSetDelete1Execute(Sender: TObject);
begin
 if (dsFecha <> nil) and (dsFecha.DataSet.State in [dsBrowse]) then
     dsFecha.DataSet.Delete;

end;

procedure TFrmOrdemParc.DataSetDelete1Update(Sender: TObject);
begin
  if (dsFecha <> nil) and (dsFecha.DataSet <> nil) then
    (Sender as TAction).Enabled :=  dsFecha.DataSet.State in [dsBrowse]
  else
    (Sender as TAction).Enabled := false;

end;

procedure TFrmOrdemParc.DataSetEdit1Execute(Sender: TObject);
begin
 if (dsFecha <> nil) and (not (dsFecha.DataSet.State in [dsInsert])) then
     dsFecha.DataSet.Edit;
end;

procedure TFrmOrdemParc.DataSetEdit1Update(Sender: TObject);
begin
  if (dsFecha <> nil) and (dsFecha.DataSet <> nil) then
    (Sender as TAction).Enabled :=  dsFecha.DataSet.State in [dsBrowse]
  else
    (Sender as TAction).Enabled := false;

end;

procedure TFrmOrdemParc.DataSetInsert1Execute(Sender: TObject);
begin
 if (dsFecha <> nil) and (not (dsFecha.DataSet.State in [dsEdit])) then
     dsFecha.DataSet.Insert;
end;

procedure TFrmOrdemParc.DataSetInsert1Update(Sender: TObject);
begin
  if (dsFecha <> nil) and (dsFecha.DataSet <> nil) then
    (Sender as TAction).Enabled :=  dsFecha.DataSet.State in [dsBrowse]
  else
    (Sender as TAction).Enabled := false;

end;





procedure TFrmOrdemParc.DataSetPost1Execute(Sender: TObject);
begin
 if (dsFecha <> nil) and (dsFecha.DataSet <> nil) then
     dsFecha.DataSet.Post;

end;

procedure TFrmOrdemParc.DataSetPost1Update(Sender: TObject);
begin
  if (dsFecha <> nil) and (dsFecha.DataSet <> nil) then
    (Sender as TAction).Enabled :=  dsFecha.DataSet.State in [dsInsert,dsEdit]
  else
    (Sender as TAction).Enabled := false;

end;


procedure TFrmOrdemParc.DataSetCancel1Execute(Sender: TObject);
begin
 if (dsFecha <> nil) and (dsFecha.DataSet <> nil) then
     dsFecha.DataSet.Cancel;

end;

procedure TFrmOrdemParc.DataSetCancel1Update(Sender: TObject);
begin
  if (dsFecha <> nil) and (dsFecha.DataSet <> nil) then
    (Sender as TAction).Enabled :=  dsFecha.DataSet.State in [dsInsert,dsEdit]
  else
    (Sender as TAction).Enabled := false;

end;



end.
