unit FTransfEst_old;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  uFormPad, Menus, ImgList, DBActns, ActnList, Db, ExtCtrls, ComCtrls,
  Grids, DBGrids, StdCtrls, ToolWin, DBCtrls, funcoes_hist,Funcoes_Edite,
  Mask, NumEdit, funcoes_obj, funcoes_prev,  StdActns, Clipbrd,
  funcoes_estoque,funcoes_server,funcoes_conversao, System.Actions,ntableado,
  System.ImageList;





type
  TFrmTransfEst_old = class(TFrmPadrao1)
    DataSource1: TDataSource;
    ImageList2: TImageList;
    MainMenu1: TMainMenu;
    MenuItem1: TMenuItem;
    MenuItem2: TMenuItem;
    MenuItem3: TMenuItem;
    MenuItem4: TMenuItem;
    MenuItem5: TMenuItem;
    MenuItem6: TMenuItem;
    MenuItem7: TMenuItem;
    Cheques1: TMenuItem;
    Extratos1: TMenuItem;
    GeralAprop1: TMenuItem;
    MenuItem8: TMenuItem;
    ToolBar1: TToolBar;
    tbIncluir: TToolButton;
    ToolButton2: TToolButton;
    tbAltera: TToolButton;
    ToolButton4: TToolButton;
    tbDeleta: TToolButton;
    tbCancela: TToolButton;
    ToolButton14: TToolButton;
    tbConsulta: TToolButton;
    ToolButton12: TToolButton;
    tbSair: TToolButton;
    GbSaida: TGroupBox;
    DBGSaida: TDBGrid;
    sbSaida: TStatusBar;
    PnEditar: TPanel;
    GBEntrada: TGroupBox;
    DBGEntrada: TDBGrid;
    SbEntrada: TStatusBar;
    sbSaldo: TStatusBar;
    PopupMenu1: TPopupMenu;
    VerApropriaes1: TMenuItem;
    GeralApropriaes1: TMenuItem;
    Consulta: TDataSetInsert;
    Sair: TDataSetInsert;
    ToolButton1: TToolButton;
    DBCBItemsMat: TDBComboBox;
    DBCB2ItemsMat: TDBComboBox;
    DBCBDeposito: TDBComboBox;
    DBCB2Deposito: TDBComboBox;
    EditCopy1: TEditCopy;
    EditPaste1: TEditPaste;
    Memo1: TMemo;
    ToolButton7: TToolButton;
    ToolButton8: TToolButton;
    ToolButton3: TToolButton;

    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure DBGSaidaEnter(Sender: TObject);
    procedure DBGEntradaEnter(Sender: TObject);

    procedure DBCbEnterMexido(Sender: TObject);

    procedure ConsultaExecute(Sender: TObject);
    procedure ConsultaUpdate(Sender: TObject);
    procedure SairExecute(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
    procedure EditCopy1Update(Sender: TObject);
    procedure EditCopy1Execute(Sender: TObject);
    procedure EditPaste1Update(Sender: TObject);
    procedure EditPaste1Execute(Sender: TObject);

  private


     procedure tblMovEstCodSetText(Sender: TField;
         const Text: String);
    procedure tblMovEstDepositoSetText(Sender: TField;
         const Text: String);
    procedure MonteEdits;
    procedure Valide_mat(Sender: TField);
    procedure Valide_Deposito(Sender: TField);
    procedure Valide_Valor(Sender: TField);

    procedure SetEdit_AtualTotal(Sender: TField; const Text: String);
    procedure Change_AtualTotal(Sender: TField);

    procedure COlocaSaldo;



   //procedure ConsultaUpdate(Sender: TObject);



//    procedure SairUpdate(Sender: TObject);



    { Private declarations }
  public
    EditeSai, EditeEnt : TArmeEdicao;
    Recomece : Boolean;
    { Public declarations }
  end;



const
  DATA_centro = 0;
  Cod_centro = 1;
  Deposito_Centro = 2;
  quant_Centro = 3;
  Doc_Centro = 4;




var
  FrmTransfEst_old: TFrmTransfEst_old;

implementation

uses U_dmadoFinan, FFiltroEstTransf_old;//,  DmTrabalho;

{$R *.DFM}








procedure TFrmTransfEst_old.FormCreate(Sender: TObject);
  var
OBJguarde : TObjDoc;
i : integer;
objdeposito :TDepositoSdo;

begin




Recomece := true;
EditeSai := TArmeEdicao.Create(self,DBGSaida);
EditeEnt  := TArmeEdicao.Create(self,DBGEntrada);

Menu := MeuMenu;

with frmfiltroEstTransf_old.oEntrada do
begin
  DBGrid  := DBGEntrada;
  sbTotal := sbEntrada;

end;

with frmFiltroEstTRansf_old.oSaida do
begin
   DBGrid  := DBGSaida;
   sbTotal := sbSaida;

end;


with dbCBItemsMat do
begin
 //Sorted := true;
 DataSource := frmFiltroEstTRansf_old.DsSaida;
 DataField := 'COD';
 CharCase := ecuppercase;
 Field.onSetText := tblMovEstCODSetText;
 onEnter := DBCbEnterMexido;
end;

with dbCB2ItemsMat do
begin
 //Sorted := true;
 DataSource := frmFiltroEstTRansf_old.DsEntrada;
 DataField := 'COD';
 CharCase := ecuppercase;
 Field.onSetText := tblMovEstCODSetText;
 onEnter := DBCbEnterMexido;
end;


 dmadofinan.AtualQuery('CADEST');
with  dmadofinan.qrCadMat do
begin
  filtered := false;//if active = false then active := true;
  Sort := 'DESCR';
  First;
  dbCbItemsMat.Items.Clear;
  while not eof do
  begin
     objGuarde := TObjDoc.Create;
     objGuarde.tdoc := fieldbyName('COD').asString;
     dbCbItemsMat.Items.AddObject(fieldbyName('DESCR').asString,OBJguarde);
     dbCb2ItemsMat.Items.AddObject(fieldbyName('DESCR').asString,OBJguarde);
     next;
   end;
end;

with dbCBDeposito do
begin
 //Sorted := true;
 DataSource := frmFiltroEstTRansf_old.Dssaida;
 DataField := 'DEPOSITO';
 CharCase := ecuppercase;
 Field.onSetText := tblMovEstDepositoSetText;
 onEnter := DBCbEnterMexido;
end;
with dbCB2Deposito do
begin
 //Sorted := true;
 DataSource := frmFiltroEstTRansf_old.DsEntrada;
 DataField := 'DEPOSITO';
 CharCase := ecuppercase;
 Field.onSetText := tblMovEstDepositoSetText;
 onEnter := DBCbEnterMexido;
end;


dmadofinan.AtualQuery('ARMAZEM');
with  dmadofinan.QrDeposito do
begin
  First;
  dbCbDeposito.Items.Clear;
  while not eof do
  begin
     objGuarde := TObjDoc.Create;
     objGuarde.tdoc := fieldbyName('COD').asString;
     dbCbDeposito.Items.AddObject(fieldbyName('COD').asString,OBJguarde);
     dbCb2Deposito.Items.AddObject(fieldbyName('COD').asString,OBJguarde);
     next;
   end;
end;








end;

procedure TFrmTransfEst_old.FormDestroy(Sender: TObject);
begin
  EditeSai.Free;
  EditeEnt.Free;
  inherited;



end;

procedure TFrmTransfEst_old.MonteEdits;
begin
   dbCBDeposito.Field.onValidate := Valide_Deposito;
   dbCBItemsMat.Field.onValidate := Valide_Mat;

   dbCB2Deposito.Field.onValidate := Valide_Deposito;
   dbCB2ItemsMat.Field.onValidate := Valide_Mat;



    with EditeSai do
    begin
     Clear;
     Add('');
     Cabecalho[Count-1,0] := DBGSaida.Columns[DATA_centro].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGSaida.Columns[DATA_Centro]);

     Cabecalho[Count-1,1] := DBGSaida.Columns[Cod_Centro].Title.caption;
     OEdite[Count-1,1] := dbCbItemsMat;

     Cabecalho[Count-1,2] := DBGSaida.Columns[Deposito_Centro].Title.caption;
     OEdite[Count-1,2] := dbCbDeposito;

     Add('');
     Cabecalho[Count-1,0] := DBGSaida.Columns[Quant_Centro].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGSaida.Columns[Quant_Centro]);
     with OEdite[Count-1,0] as TDBEdit do
     begin
       Field.onSetText := SetEdit_AtualTotal;
       Field.onChange := Change_AtualTotal;
       Field.OnValidate := Valide_Valor;
     end;



     ArmeEdicao;
    end;

    with EditeEnt do
    begin
     Clear;
     Add('');
     Cabecalho[Count-1,0] := DBGEntrada.Columns[DATA_centro].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGEntrada.Columns[DATA_Centro]);

     Cabecalho[Count-1,1] := DBGEntrada.Columns[Cod_Centro].Title.caption;
     OEdite[Count-1,1] := dbCb2ItemsMat;

     Cabecalho[Count-1,2] := DBGEntrada.Columns[Deposito_Centro].Title.caption;
     OEdite[Count-1,2] := dbCb2Deposito;

     Add('');
     Cabecalho[Count-1,0] := DBGEntrada.Columns[Quant_Centro].Title.caption;
     OEdite[Count-1,0] := CrieDBEDit(DBGEntrada.Columns[Quant_Centro]);
     with OEdite[Count-1,0] as TDBEdit do
     begin
       Field.onSetText := SetEdit_AtualTotal;
       Field.onChange := Change_AtualTotal;

     end;



     ArmeEdicao;
    end;





end;


//Navegação entre browses

procedure TFrmTransfEst_old.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  if not (dsDados.DataSet.state in [dsBrowse]) then
     abort;
  inherited;
 Action := CAFree;
end;


procedure TFrmTransfEst_old.FormActivate(Sender: TObject);

var
i,ind : integer;

begin

 if Recomece = true then
 begin
    with frmFiltroEstTransf_old do
    begin
     OSaida.DbGrid.DataSource := DsSaida;
     OEntrada.DbGrid.DataSource := DsEntrada;

     DBGSaida.DataSource := DsSaida;
     DBGEntrada.DataSource :=  DsEntrada;

     dsDados:= DsSaida;


     oSaida.ConfigureDBGrid;
     oEntrada.ConfigureDBGrid;
    end;
      // configuração do sbSaldo (modelo em configuredbgrid (ntale1))
    sbSaldo.Panels.clear;
    sbSaldo.Width := 14;
    for i:=0 to DBGEntrada.Columns.Count - 1 do
    begin
       if DBGEntrada.Columns[i].Visible then
       begin
          sbSaldo.Panels.Add;
          sbSaldo.Panels.Items[sbSaldo.Panels.Count-1].Width := DBGEntrada.Columns[i].Width;
          sbSaldo.Width := sbSaldo.Width + DBGEntrada.Columns[i].Width;
          ind := frmFiltroEstTRansf_old.oEntrada.Campos.IndexOf(DBGEntrada.Columns[i].FieldName);
          if ind <> -1 then
             if frmFiltroEstTRansf_old.oEntrada.Campos.Soma[ind] then
             begin
               sbSaldo.Panels.Items[sbSaldo.Panels.Count-1].Bevel  := pbLowered;
               sbSaldo.Panels.Items[sbSaldo.Panels.Count-1].Alignment := taRightJustify;
            end
            else
               sbSaldo.Panels.Items[sbSaldo.Panels.Count-1].Bevel := pbNone;
       end;
    end;

    with DBGSaida do
    begin
      if DBGSaida.parent.width < width then
      begin
         width := DBGSaida.parent.width;
         left := 0;
      end
      else
             Left :=  ((DBGSaida.parent.width - width) div 2) - 1;
    end;
    with DBGEntrada do
    begin
         if DBGEntrada.parent.width < width then
         begin
            width := DBGEntrada.parent.width;
            left := 0;
         end
         else
          Left :=  ((DBGEntrada.Parent.width - DBGEntrada.width) div 2) - 1;

    end;

    sbSaldo.Parent := self;
    sbSaldo.Top := GBEntrada.Top + GBEntrada.Height + 2;
    sbSaldo.Left := DBGEntrada.Left+14;


    with frmFiltroEstTransf_old do
    begin
      oSaida.Otable.First;
      oSaida.DbGrid.Refresh;
      oEntrada.oTable.First;
      oEntrada.DBGrid.Refresh;
      oSaida.ColocaTotal;
      oEntrada.ColocaTotal;
      with oSaida.oTable do
      begin
        with FieldbyName('QUANT') as TBCDField do
        begin
          EditFormat := '####,##0.00';
          DisplayFormat := '####,##0.00';
        end;
        with FieldbyName('DATA') as TDateField do
        begin
           EditMask := '99/99/9999;1;'
        end;
     end;

     with oEntrada.oTable do
     begin
        with FieldbyName('QUANT') as TBCDField do
        begin
          EditFormat := '####,##0.00';
          DisplayFormat := '####,##0.00';
        end;
        with FieldbyName('DATA') as TDateField do
        begin
           EditMask := '99/99/9999;1;'
        end;
     end;

    end;
    ColocaSaldo;

    MonteEdits;

    with EditeEnt do
    begin
       EPanel.Parent := PnEditar.Parent;
       Top := PnEditar.top + 5 ;
       Left := PnEditar.Left + ((PnEditar.width - Epanel.width) div 2) - 1;
    end;
    with EditeSai do
    begin
       EPanel.Parent := PnEditar.Parent;
       Top := PnEditar.top + 5 ;
       Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;
    end;



    recomece := false;
    frmFiltroEstTRansf_old.oSaida.DbGrid.SetFocus;
 end;

end;


procedure TFrmTransfEst_old.tblMovEstCodSetText(Sender: TField;
  const Text: String);

var
DBCBComum : TDBComboBox;
begin
  with Sender as TField do
    if UPPERCASE(DataSet.Name) = 'ADOMOVESTSAIDA' then
        DBCBComum := DBCBItemsMat
    else
       if UPPERCASE(DataSet.Name) = 'ADOMOVESTENTRADA' then
        DBCBComum := DBCB2ItemsMat
       else
       begin
         inherited;
         exit;
       end;
  if DBCBComum.Items.IndexOf(Text) <> -1 then
     (Sender as TStringField).value := TObjDoc(DBCBComum.Items.Objects[DBCBComum.Items.IndexOf(Text)]).tdoc
  else
     (Sender as TStringField).value := text;


end;

procedure TFrmTransfEst_old.tblMovEstDepositoSetText(Sender: TField;
  const Text: String);

var
DBCBComum : TDBComboBox;
begin
  with Sender as TField do
    if UPPERCASE(DataSet.Name) = 'ADOMOVESTSAIDA' then
        DBCBComum := DBCBDeposito
    else
       if UPPERCASE(DataSet.Name) = 'ADOMOVESTENTRADA' then
        DBCBComum := DBCB2Deposito
       else
       begin
         inherited;
         exit;
       end;
  if DBCBComum.Items.IndexOf(Text) <> -1 then
     (Sender as TStringField).value := TObjDoc(DBCBComum.Items.Objects[DBCBComum.Items.IndexOf(Text)]).tdoc
  else
     (Sender as TStringField).value := text;


end;
















procedure TFrmTransfEst_old.Valide_Deposito(Sender: TField);
var
DBCBComum : TDBComboBox;
begin
  with sender as TField do
  begin
     if UPPERCASE(DataSet.Name) = 'ADOMOVESTSAIDA' then
        DBCBComum := DBCBDeposito
    else
       if UPPERCASE(DataSet.Name) = 'ADOMOVESTENTRADA' then
        DBCBComum := DBCB2Deposito
       else
       begin
         inherited;
         exit;
       end;
    if (text = '') and  (dbcbComum.Text = '') then exit;
    if dbcbComum.Items.IndexOf(dbcbComum.text) = - 1 then
       raise ERangeError.CreateFmt('Deposito Invalido',[]);

  end;
end;

procedure TFrmTransfEst_old.Valide_mat(Sender: TField);
var
DBCBComum : TDBComboBox;
begin
  with sender as TField do
  begin
     if UPPERCASE(DataSet.Name) = 'ADOMOVESTSAIDA' then
        DBCBComum := DBCBItemsMat
    else
       if UPPERCASE(DataSet.Name) = 'ADOMOVESTENTRADA' then
        DBCBComum := DBCB2ItemsMat
       else
       begin
         inherited;
         exit;
       end;
    if (text = '') and  (dbcbComum.Text = '') then
    begin
      raise ERangeError.CreateFmt('Item Mat. Obrigatorio Preencher',[]);
    end;
    if dbcbComum.Items.IndexOf(dbcbComum.text) = - 1 then
       raise ERangeError.CreateFmt('Item Mat. Invalido',[]);

  end;
end;

procedure TFrmTransfEst_old.Valide_Valor(Sender: TField);
var
 tcod,tdeposito :string;
 objdepsdo : TDepositosdo;
 i : integer;
 tvalor : Double;
begin
with Sender as TBCDField do
           tvalor := value;
  if (tvalor = 0) then exit;
  with sender as TField do
  begin
     if UPPERCASE(DataSet.Name) = 'ADOMOVESTSAIDA' then
     begin
       // DBCBComum := DBCBItemsMat

        if (DBCBItemsMat.Text = '') then
           raise ERangeError.CreateFmt('Ponha material',[]);
        if (DBCBDeposito.Text = '')then
           raise ERangeError.CreateFmt('Ponha Deposito',[]);

        tcod := TObjDoc(DBCBItemsMat.Items.Objects[DBCBItemsMat.Items.IndexOf(DBCBItemsMat.Text)]).tdoc;
        tdeposito :=TObjDoc(DBCBDeposito.Items.Objects[DBCBDeposito.Items.IndexOf(DBCBDeposito.Text)]).tdoc;
        i := frmFiltroEstTRansf_old.ListaDepositoSdo.IndexOf(tdeposito+tcod);
        if (i = -1) then
           raise ERangeError.CreateFmt('Não Existe Saldo neste Deposito',[]);
        with Sender as TBCDField do
           tvalor := value;
        objdepsdo := TDepositosdo(frmFiltroEstTRansf_old.ListaDepositoSdo.Objects[i]);
        if (objdepsdo.Saldo < tvalor) then
            raise ERangeError.CreateFmt('Saldo Insuficiente:'+floattostr(objdepsdo.Saldo),[]);

    end
    else
       if UPPERCASE(DataSet.Name) = 'ADOMOVESTENTRADA' then
        //DBCBComum := DBCB2ItemsMat
       else
       begin
         inherited;
         exit;
       end;
    if (text = '')  then
    begin
      raise ERangeError.CreateFmt('Valor ',[]);
    end;

  end;
end;


procedure TFrmTransfEst_old.SetEdit_AtualTotal(Sender: TField; const Text: String);
var
tvalor : double;
begin
 try
   tvalor := checkstrtofloat(text);
 except
   raise ERangeError.CreateFmt('Não é um número válido',[]);
 end;
  with Sender as TBCDField do
  begin
     if UPPERCASE(DataSet.Name) = 'ADOMOVESTSAIDA' then
       IndFuncaoSoma(frmFiltroEstTRansf_old.oSaida.Campos,'QUANT',value,false,false)
     else
     if UPPERCASE(DataSet.Name) = 'ADOMOVESTENTRADA' then
        IndFuncaoSoma(frmFiltroEstTRansf_old.oEntrada.Campos,'QUANT',value,false,true);



     if UPPERCASE(DataSet.Name) = 'ADOMOVESTSAIDA' then
       IndFuncaoSoma(frmFiltroEstTRansf_old.oSaida.Campos,'QUANT',tvalor,true,false)
     else
     if UPPERCASE(DataSet.Name) = 'ADOMOVESTENTRADA' then
        IndFuncaoSoma(frmFiltroEstTRansf_old.oEntrada.Campos,'QUANT',tvalor,true,true);

     value := tvalor;


  end;

end;

procedure TFrmTransfEst_old.Change_AtualTotal(Sender: TField);
begin

  with Sender as TBCDField do
  begin
     if UPPERCASE(DataSet.Name) = 'ADOMOVESTSAIDA' then
     begin
       with frmFiltroEstTRansf_old.oSaida do
       if (Campos.IndexOf(FieldName) <> -1) and
          Campos.Soma[Campos.IndexOf(FieldName)] then
          ColocaTotal;
     end
     else if UPPERCASE(DataSet.Name) = 'ADOMOVESTENTRADA' then
          begin
          with frmFiltroEstTRansf_old.oEntrada do
          if (Campos.IndexOf(FieldName) <> -1) and
              Campos.Soma[Campos.IndexOf(FieldName)] then
             ColocaTotal;
          end;
     ColocaSaldo;
   //  AtualizeTotal;
  end;
  inherited;

end;






procedure TFrmTransfEst_old.COlocaSaldo;
var
 i : integer;
tsdo : double;
begin
tsdo := 0;
with frmFiltroEstTRansf_old.oSaida do
begin
 if (Campos.IndexOf('QUANT') <> -1) then
     tsdo := Campos.Total[Campos.IndexOf('QUANT')];
end;
with frmFiltroEstTRansf_old.oEntrada do
begin
 if (Campos.IndexOf('QUANT') <> -1) then
     tsdo := tsdo - Campos.Total[Campos.IndexOf('QUANT')];

  for i := 0 to Campos.Count - 1 do
     if Campos.Soma[i] then
     begin
        if (i < sbSaldo.Panels.Count) then
        begin
           sbSaldo.Panels[i].text := trim(floattostrf(tsdo,ffnumber,12,2));
       end;
    end;
end;
end;




procedure TFrmTransfEst_old.DBGSaidaEnter(Sender: TObject);
begin
  EditeDados := EditeSai;
  dsDados := frmFiltroEstTRansf_old.DsSaida;

 (Sender as TDBGrid).color := clwhite;
 // ColocaSaldo;
  frmFiltroEstTRansf_old.oSaida.ColocaTotal;
  ColocaSaldo;

  inherited;


end;


procedure TFrmTransfEst_old.DBGEntradaEnter(Sender: TObject);
begin
  EditeDados := EditeEnt;
  dsDados := frmFiltroEstTRansf_old.DsEntrada;

 (Sender as TDBGrid).color := clwhite;
 // ColocaSaldo;
  frmFiltroEstTRansf_old.oEntrada.ColocaTotal;
  ColocaSaldo;



end;

procedure TFrmTransfEst_old.ConsultaExecute(Sender: TObject);
begin

  if not (dsDados.DataSet.state in [dsBrowse]) then    exit;
  if (EditeDados <> nil) and EditeDados.Focused then EditeDados.Close;
       frmFiltroEstTRansf_old.Show;



end;

procedure TFrmTransfEst_old.ConsultaUpdate(Sender: TObject);
begin

 if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
   (Sender as TAction).enabled := true;

end;

procedure TFrmTransfEst_old.SairExecute(Sender: TObject);
begin

 Close;
end;

procedure TFrmTransfEst_old.SairUpdate(Sender: TObject);
begin
    if dsDados.Dataset <> nil then
  begin
    if (dsDados.Dataset.State in dsEditModes)then
       (Sender as TAction).enabled := false
    else  (Sender as TAction).enabled := true;
  end
  else
   (Sender as TAction).enabled := true;
end;

procedure TFrmTransfEst_old.EditCopy1Update(Sender: TObject);
begin
 if (dsDados <> nil) and (UPPERCASE(dsDados.DataSet.Name) = 'ADOMOVESTSAIDA') then
  begin
     (Sender as TAction).enabled := false;
  end
  else
  begin
    if (dsDados <> nil) and (UPPERCASE(DsDados.DataSet.Name) = 'ADOMOVESTENTRADA') and
        (dbgSaida.SelectedRows.Count > 0) then
               (Sender as TAction).enabled := true;
  end;
end;

procedure TFrmTransfEst_old.EditCopy1Execute(Sender: TObject);
var
  MeuClip : TClipBoard;
  i,j : integer;
  linha, coluna : integer;
begin
 meuClip := ClipBoard;
 meuClip.Open;
 meuClip.Clear;
 Memo1.Clear;
 Memo1.width := 250;
 if (dsDados <> nil) and (UPPERCASE(dsDados.DataSet.Name) = 'ADOMOVESTSAIDA') then
 Begin
 with DBGSAIDA.DataSource.DataSet do
 for i:= 0 to DBGSAIDA.SelectedRows.Count - 1 do
 begin
   GotoBookmark(DBGsaiDA.SelectedRows.Items[i]  );
   Memo1.Lines.Add('');
   for j := 0 to DBGsaiDA.Columns.Count - 1 do
   begin
      Memo1.Lines.Strings[i] := Memo1.Lines.Strings[i]+DBGSAIDA.Columns[j].Field.AsString+'|';
   end;
 end;
 end;
 meuclip.SetComponent(Memo1);
 meuclip.Close;
end;

procedure TFrmTransfEst_old.EditPaste1Update(Sender: TObject);

  var
  MeuClip : TClipBoard;
  i : integer;

begin
  if (dsDados <> nil) and (UPPERCASE(dsDados.DataSet.Name) = 'ADOMOVESTSAIDA') then
  begin
     (Sender as TAction).enabled := false;
  end
  else
  begin
    if (dsDados <> nil) and (UPPERCASE(dsDados.DataSet.Name) = 'ADOMOVESTENTRADA') then
    begin
        meuClip := ClipBoard;
        if MeuClip.HasFormat(CF_COMPONENT) then
          (Sender as TAction).enabled := true;

    end;
  end;

end;

procedure TFrmTransfEst_old.EditPaste1Execute(Sender: TObject);
function RetireString(campo:string):TStringList;
var
 ind,i:integer;
 subcampo : string;
begin
 result := TStringList.Create;
 subcampo := '';
 for i := 1 to length(campo) do
 begin
    if campo[i] = '|' then
    begin
       result.Add(subcampo);
       subcampo := '';
    end
    else
       subcampo := subcampo + campo[i];
 end;
end;

var
  MeuClip : TClipBoard;
  i : integer;
  oMemo : TMemo ;
  ocampos : TStringList;
begin
  meuClip := ClipBoard;
  meuclip.Open;
  oMemo := MeuClip.GetComponent(self,memo1.Parent) as TMemo;
  for i := 0 to oMemo.Lines.Count - 1 do
  begin
    oCampos := RetireString(oMemo.Lines.Strings[i]);
    if (dsDados <> nil) and (UPPERCASE(dsDados.DataSet.Name) = 'ADOMOVESTENTRADA') then
    begin
      frmFiltroEstTRansf_old.oEntrada.oTable.Append;

      with frmFiltroEstTRansf_old.oEntrada.oTable do
      begin
       FieldbyName('COD').onvalidate := nil;
       FieldbyName('DEPOSITO').onvalidate := nil;

       FieldbyName('DATA').asstring := oCampos.Strings[0];
       FieldbyName('COD').asstring := oCampos.Strings[1];
       FieldbyName('DEPOSITO').asstring := '99';//oCampos.Strings[2];
       FieldbyName('QUANT').asstring := oCampos.Strings[3];
       post;
       FieldbyName('DEPOSITO').onvalidate := Valide_Deposito;
       FieldbyName('COD').onvalidate := Valide_Mat;
      end;
    end;
  end;
  meuclip.Close;


end;

procedure TFrmTransfEst_old.DBCbEnterMexido(Sender: TObject);
var
 i : integer;
begin

  with sender as TDBCOmboBox do
  begin
     i := ItemIndex;
     ItemIndex := -1;
  end;
end;

end.


