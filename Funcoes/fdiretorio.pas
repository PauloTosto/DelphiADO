unit fdiretorio;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Db, DBTables, Grids, DBGrids, ExtCtrls, DbFuncoes, Menus, DBCtrls,
  StdCtrls, Mask, DBCGrids,  Buttons, Funcoes_Edite, ComCtrls, DBEdit1,
  U_DMADO;


type
  THackDBGrid = class(TDBGrid); // dica 303
  TFrmDiretorios = class(TForm)
    Panel1: TPanel;
    DBGrid1: TDBGrid;
    DsDiretorio: TDataSource;
    tblDiretori: TTable;
    ProgressBar1: TProgressBar;
    DBEdit11: TDBEdit1;
    tblDiretoriSISTEMA: TStringField;
    tblDiretoriCAMINHO: TStringField;
    procedure FormActivate(Sender: TObject);
    procedure FormDeactivate(Sender: TObject);
    procedure tblDiretoriBeforePost(DataSet: TDataSet);
    procedure FormKeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);
    procedure tblDiretoriCAMINHOSetText(Sender: TField;
      const Text: String);

    procedure tblDiretoriCAMINHOValidate(Sender: TField);
    procedure FormCreate(Sender: TObject);
  private
    { Private declarations }
    campo : TField;
  public
     mudou : Boolean;
     ok : Boolean;
     EditeDir: TArmeEdicao;
     function Verifica:boolean;

    { Public declarations }
  end;


var
  FrmDiretorios: TFrmDiretorios;

implementation


uses DmTrabalho;

{$R *.DFM}

procedure TFrmDiretorios.FormActivate(Sender: TObject);
begin

 if tblDiretori.Active = false then
    tblDiretori.Active := true;

end;

procedure TFrmDiretorios.FormDeactivate(Sender: TObject);

begin
// ok := Verifica;
 tblDiretori.Active := false;
 tblDiretori.Close;
end;


procedure TFrmDiretorios.tblDiretoriBeforePost(DataSet: TDataSet);
var
i : integer;
gDataBase : TDataBase;
begin
 gDataBase := nil;
with  DataSet as TTable do
begin
  if (ProcureDiretorio(UpperCase(FieldbyName('CAMINHO').asString)) = false) then
  begin
    ShowMessage('Diretorio Invalido');
    Abort;
    exit;
  end;
end;
with DataSet do
begin
   if MessageDlg('Confirma Alteração ?',mtConfirmation,[mbYes,mbNo],0) = mrNo
   then begin
      Abort;
      exit;
   end;
end;

end;



procedure TFrmDiretorios.FormKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
  if (key = vk_escape) then
   begin
      if (ActiveControl.ClassName = 'TDBGrid') then
      begin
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


procedure TFrmDiretorios.tblDiretoriCAMINHOSetText(Sender: TField;
  const Text: String);
begin
if text <> '' then
   if copy(text,length(text),1) <> '\' then
      TField(sender).value := uppercase(Text)+'\'
   else
     TField(sender).value := uppercase(Text);
end;

function TFrmDiretorios.Verifica:boolean;
var
teste : Boolean;
i ,num: integer;
gDataBase : TDataBase;
oTable : TTable;
tdir : string;
velhocursor : TCursor;
stringTabelas : TStringList;
fs : TFileStream;
s : string;
retorno : char;
ofield : TField;
begin
//if mudou = true then

velhoCursor := Screen.Cursor;
Screen.Cursor := crHourGlass;
result := false;
with tblDiretori do begin
active := true;
First;
  teste := true;
  while not eof do
  begin
    if (FieldByName('SISTEMA').asString = 'CONTABIL') then
    begin
       next;
       continue;
    end;
{$ifdef RENATO}
    if (FieldByName('SISTEMA').asString = 'FINAN') then
    begin
       next;
       continue;
    end;
    if (FieldByName('SISTEMA').asString = 'ESTOQUE') then
    begin
       next;
       continue;
    end;
    if (FieldByName('SISTEMA').asString = 'CONTABIL') then
    begin
       next;
       continue;
    end;

{$endif}

    if ((FieldByName('CAMINHO').isNull ) or (ProcureDiretorio(FieldByName('CAMINHO').asString) = false)) then
       teste := false;
    next;
  end;
  First;
end;
with dmTRab do
begin
  if teste = false then
  begin
    DbTrabalho.Close;
    DbCampo.Close;
    DbEscritor.Close;
    DbEstoque.Close;
{$ifdef MLSA}
    dbContab.Close;
{$endif}
    result := false;
    Screen.Cursor := VelhoCursor;
    exit;
  end;
//  ChameDosCriaArq;  //entre com os
  DbEstoque.Close;
  DbTrabalho.Close;
  DbCampo.Close;
  DbEscritor.Close;
  DbEstoque.DriverName := 'STANDARD';

{$ifdef MLSA}
    dbContab.Close;
{$endif}

  tblDiretori.First;
  while (tblDiretori.Eof <> true)  do
  begin


    gDataBase := nil;
    if ( tblDiretori.FieldByName('SISTEMA').asString = 'PATRIMONIO') then
       gDataBase := DbCampo;
    if ( tblDiretori.FieldByName('SISTEMA').asString = 'FINAN') then
       gDataBase := DbEscritor;
    if (tblDiretori.FieldByName('SISTEMA').asString = 'TRABALHO') then
       gDataBase := DbTrabalho;


    if (tblDiretori.FieldByName('SISTEMA').asString = 'ESTOQUE') then
       gDataBase := DbEstoque;

{$ifdef MLSA}
   if (tblDiretori.FieldByName('SISTEMA').asString = 'CONTABIL') then
       gDataBase := DbContab;
{$endif}


    if gDataBase <> nil then
    begin
       gDataBase.Close;
       for i := 0 to gDataBase.Params.Count - 1 do
          if Pos('PATH=',gDataBase.PArams[i]) <> 0 then
             if (Copy(gDataBase.PArams[i],6,Length(gDataBase.Params[i])) <>
                tblDiretori.FieldByName('CAMINHO').asString) then
                begin
                  gDataBase.PArams[i] := 'PATH='+ tblDiretori.FieldByName('CAMINHO').asString;
                  break;
                end;
        try
          gDataBase.Open;
        except

        end;
     end;
     tblDiretori.Next;
  end;

  tblDiretori.Close;


  DbEscritor.Open;
  DbTrabalho.Open;
  DbCampo.Open;
  DbEstoque.Open;

{$ifdef MLSA}

   DbContab.Open;
{$endif}



  // verfifica a existencia

 { ProgressBar1.Max := (ComponentCount - 1);
  if (ProgressBar1.Max > 10) then
      // amount to move when StepIt method called
      ProgressBar1.Step := ProgressBar1.Max div 10
  else
     ProgressBar1.Step := ProgressBar1.Max;
  ProgressBar1.visible := true;}

if not FileExists(dbtrabalho.Directory+'GRSERVIC.DBF') then
begin
   try
     otable := ttable.Create(dmtrabalho.dmTrab);
     otable.DatabaseName := 'DBTRABALHO';
     otable.TableName := 'GRSERVIC.DBF';
     otable.Name := 'tblGRSErvic';
     otable.TableType := ttfoxpro;

     DefinaTabelaGRUPOSERVICO(oTable);
     otable.Destroy;
    except
       showmessage('Erro ao criar tabela grservic');
    end;
end;

if not FileExists(dbtrabalho.Directory+'PRODTP.DBF') then
begin
   try
     otable := ttable.Create(dmtrabalho.dmTrab);
     otable.DatabaseName := 'DBTRABALHO';
     otable.TableName := 'PRODTP.DBF';
     otable.Name := 'tblPRODTP';
     otable.TableType := ttfoxpro;

     DefinaCamposProdTipo(oTable);
     otable.Destroy;
    except
       showmessage('Erro ao criar tabela produtotipo');
    end;
end;

if not FileExists(dbtrabalho.Directory+'RAIN_SET.DBF') then
begin
   try
     otable := ttable.Create(dmtrabalho.dmTrab);
     otable.DatabaseName := 'DBTRABALHO';
     otable.TableName := 'RAIN_SET.DBF';
     otable.Name := 'tbRAIN_SET';
     otable.TableType := ttfoxpro;
     DefinaCamposRain_Set(oTable);
     otable.Destroy;
    except
       showmessage('Erro ao criar tabela RAIN_SET');
    end;
end;

if not FileExists(dbtrabalho.Directory+'GRATIF.DBF') then
begin
   try
     otable := ttable.Create(dmtrabalho.dmTrab);
     otable.DatabaseName := 'DBTRABALHO';
     otable.TableName := 'GRATIF.DBF';
     otable.Name := 'tbGRATIF';
     otable.TableType := ttfoxpro;
     DefinaCamposDiariaDiferenciada(oTable);
     otable.Destroy;
    except
       showmessage('Erro ao criar tabela GRATIF');
    end;
end;


  stringTabelas := TStringList.Create;

  for i := 0 to ComponentCount - 1 do
  begin


    if Components[i] is TTable then
    begin
       oTable := TTable(Components[i]);
       if (UpperCase(oTable.DatabaseName) = 'DBTRABALHO') or
          (UpperCase(oTable.DatabaseName) = 'DBESCRITOR') or
           (UpperCase(oTable.DatabaseName) = 'DBESTOQUE') or
           (UpperCase(oTable.DatabaseName) = 'DBCONTAB') or
          (UpperCase(oTable.DatabaseName) = 'DBCAMPO') then
       begin

  {$ifdef RENATO}
         if (UpperCase(oTable.DatabaseName) = 'DBESCRITOR') then
              continue;
         if (UpperCase(oTable.DatabaseName) = 'DBESTOQUE') then
              continue;
        if (UpperCase(oTable.DatabaseName) = 'DBCONTAB') then
              continue;

   {$endif}


          gDataBase := DBCampo;
         // tdir := DBCampo.Directory;
          if (UpperCase(oTable.DatabaseName) = 'DBTRABALHO') then
              gDataBase := DBTrabalho
          else
          if (UpperCase(oTable.DatabaseName) = 'DBESCRITOR') then
              gDataBase :=  DBEscritor
          else
          if (UpperCase(oTable.DatabaseName) = 'DBESTOQUE') then
               gDataBase :=  DBEstoque
          else
          if (UpperCase(oTable.DatabaseName) = 'DBCONTAB') then
{$ifdef MLSA}
             gDataBase :=  DBCONTAB;
{$else}
             continue;
{$endif}

{$ifdef ATUALIZAR}



{$endif}

      if (uppercase(TTable(Components[i]).TableName) = 'COOPMOV.DBF') then
            continue;

{$ifdef RENATO}

      if (uppercase(TTable(Components[i]).TableName) = 'PAMODELO.DBF') then
            continue;              // Verificar se já não preciso dessa tabela em canto nenhum (03/07/2004)

      if (uppercase(TTable(Components[i]).TableName) = 'CUSPARC.DBF') then
            continue;
      if (uppercase(TTable(Components[i]).TableName) = 'MODAPROP.DBF') then
            continue;

      if (uppercase(TTable(Components[i]).TableName) = 'PFECHA.DBF') then
            continue;

      if (uppercase(TTable(Components[i]).TableName) = 'RECPARC.DBF') then
            continue;
        if (uppercase(TTable(Components[i]).TableName) = 'LANCPRG.DBF') then
            continue;

       if (uppercase(TTable(Components[i]).TableName) = 'PRECOPRG.DBF') then
            continue;
       if (uppercase(TTable(Components[i]).TableName) = 'RATEIODB.DBF') then
            continue;

       if (uppercase(TTable(Components[i]).TableName) = 'RATEIOCR.DBF') then
            continue;

    //   if (uppercase(TTable(Components[i]).TableName) = 'CONTRATO.DBF') then
     //       continue;


     if (uppercase(TTable(Components[i]).TableName) = 'INSSERV.DBF') then
            continue;              // Verificar se já não preciso dessa tabela em canto nenhum (03/07/2004)

     if (uppercase(TTable(Components[i]).TableName) = 'TABISERV.DBF') then
            continue;              // Verificar se já não preciso dessa tabela em canto nenhum (03/07/2004)

      if (uppercase(TTable(Components[i]).TableName) = 'COOPCAD.DBF') then
            continue;              // Verificar se já não preciso dessa tabela em canto nenhum (03/07/2004)


      if (uppercase(TTable(Components[i]).TableName) = 'PARCMOV.DBF') then
            continue;              // Verificar se já não preciso dessa tabela em canto nenhum (03/07/2004)




     if (uppercase(TTable(Components[i]).TableName) = 'SEGUE.DBF') then
            continue;        // Dado de Movimento Necessário



     if (uppercase(TTable(Components[i]).TableName) = 'AUXAPROP.DBF') then
            continue;



{$endif}





{$ifdef versao2}
         if (uppercase(TTable(Components[i]).TableName) = 'MOVFIN.DBF') then
            continue;
          if (uppercase(TTable(Components[i]).TableName) = 'AUXFIN.DBF') then
            continue;
{$else}
        if (uppercase(TTable(Components[i]).TableName) = 'MOV_FIN.DBF') then
            continue;
        if (uppercase(TTable(Components[i]).TableName) = 'MOV_APRO.DBF') then
            continue;
        if (uppercase(TTable(Components[i]).TableName) = 'MOV_PGRC.DBF') then
            continue;

{$endif}

{$ifndef MLSA}
        if (uppercase(TTable(Components[i]).TableName) = 'FAZEND.DBF') then
            continue;
        if (uppercase(TTable(Components[i]).TableName) = 'CLTRESC.DBF') then
            continue;
        if (uppercase(TTable(Components[i]).TableName) = 'GERPLANO.DBF') then
            continue;
        if (uppercase(TTable(Components[i]).TableName) = 'AUXAPROP.DBF') then
            continue;
        if (uppercase(TTable(Components[i]).TableName) = 'RATEIOCR.DBF') then
            continue;
        if (uppercase(TTable(Components[i]).TableName) = 'RATEIODB.DBF') then
           continue;
        if (uppercase(TTable(Components[i]).TableName) = 'INDICES.DBF') then
            continue;
        if (uppercase(TTable(Components[i]).TableName) = 'MODAPROP.DBF') then
            continue;


{$endif}


        stringTabelas.Add(gDataBase.Directory+TTable(Components[i]).TableName);


        if ( uppercase(TTable(Components[i]).TableName) = 'CLTCAD.DBF') then
            if ( FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <
               strtoDate('31/05/2011') ) then
               ManejeCLTCAD(gdatabase,oTable);
        if ( uppercase(TTable(Components[i]).TableName) = 'OBSSEFIP.DBF') then
            if ( FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <
               strtoDate('31/12/2013') ) then
               ManejeObsSefip(gdatabase,oTable);

        if ( uppercase(TTable(Components[i]).TableName) = 'CONTRATO.DBF') then
            if ( FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <
               strtoDate('31/12/2013') ) then
               ManejeContrato(gdatabase,oTable);



         if not FileExists(gDataBase.Directory+TTable(Components[i]).TableName) then
         begin
           if MessageDlg('Falta Tabela:'+TTable(Components[i]).TableName+' Cria a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
           begin
                Screen.Cursor := VelhoCursor;
                result := false;
                Exit;
           end
           else
           if not CrieTabelaDBF(TTable(Components[i])) then
           begin
             Screen.Cursor := VelhoCursor;
             result := false;
             exit;
           end;
         end;

          if ( uppercase(TTable(Components[i]).TableName) = 'FERIAS.DBF') then
            if ( FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <
               strtoDate('01/05/2009') ) then
               ManejeFerias(gdatabase,oTable);
         if ( uppercase(TTable(Components[i]).TableName) = 'CLTFOLHA.DBF') then
            if ( FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <
               strtoDate('01/05/2012') ) then
               ManejeCLTFOLHA(gdatabase,oTable);
          if ( uppercase(TTable(Components[i]).TableName) = 'CLTPONTO.DBF') then
            if ( FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <
               strtoDate('09/01/2012') ) then
               ManejeCLTPONTO(gdatabase,oTable);
          if ( uppercase(TTable(Components[i]).TableName) = 'VENDAS.DBF') then
            if ( FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <
               strtoDate('01/01/2012') ) then
               ManejeVendas(gdatabase,oTable);
         if ( uppercase(TTable(Components[i]).TableName) = 'NFISCAL.DBF') then
            if ( FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <
               strtoDate('01/01/2012') ) then
               ManejeNFiscal(gdatabase,oTable);




     if ( uppercase(TTable(Components[i]).TableName) = 'CLTCAD.DBF') then
            if ( FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <
               strtoDate('01/05/2009') ) then
               ManejeCLTCAD(gdatabase,oTable);







{$ifdef MLSA}
              if ( uppercase(TTable(Components[i]).TableName) = 'RATEIODB.DBF') or
      ( uppercase(TTable(Components[i]).TableName) = 'RATEIOCR.DBF')  then
            if ( FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <
               strtoDate('25/07/2003') ) then
               ManejeRateio(gdatabase,oTable);

     if ( uppercase(TTable(Components[i]).TableName) = 'AUXAPROP.DBF')  then
            if ( FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <
               strtoDate('25/07/2003') ) then
               ManejeAuxAprop(gdatabase,oTable);


       if ( uppercase(TTable(Components[i]).TableName) = 'SERVIC.DBF') then
            if ( FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <
               strtoDate('01/12/2007') ) then
               ManejeServic(gdatabase,oTable);

      if ( uppercase(TTable(Components[i]).TableName) = 'PRODUTO.DBF') then
            if ( FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <
               strtoDate('31/12/2007') ) then
               ManejeProduto(gdatabase,oTable);

      if ( uppercase(TTable(Components[i]).TableName) = 'PFECHA.DBF') then
            if ( FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <
               strtoDate('31/12/2007') ) then
               ManejeFecha(gdatabase,oTable);

     if ( uppercase(TTable(Components[i]).TableName) = 'CLTCAD.DBF') then
            if ( FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <
               strtoDate('31/12/2007') ) then
               ManejeCLTCAD(gdatabase,oTable);





          if ( uppercase(TTable(Components[i]).TableName) = 'MOVEST.DBF') then
            if (FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <
               strtoDate('01/05/2008') ) then
               ManejeMovEst(gdatabase,oTable);



         if ( uppercase(TTable(Components[i]).TableName) = 'VENDAS.DBF') or
             ( uppercase(TTable(Components[i]).TableName) = 'MOVEST.DBF') or
           ( uppercase(TTable(Components[i]).TableName) = 'MOV_FIN.DBF') or
           ( uppercase(TTable(Components[i]).TableName) = 'MOV_APRO.DBF') or
           ( uppercase(TTable(Components[i]).TableName) = 'MOV_PGRC.DBF') or
           ( uppercase(TTable(Components[i]).TableName) = 'CTACENTR.DBF')

         then
            if (FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <
               strtoDate('01/06/2005') ) then
               ManejeGeralTrocaFloat_Int(gdatabase,oTable);


          if ( uppercase(TTable(Components[i]).TableName) = 'CTACENTR.DBF') then
            if (FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <
               strtoDate('15/10/2002') ) then
               ManejeCtaCentro(gdatabase,oTable);

          if ( uppercase(TTable(Components[i]).TableName) = 'ITENSFIS.DBF') then
            if (FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <=
               strtoDate('31/12/2011') ) then
               ManejeItensFis(gdatabase,oTable);

{$endif}


         if not VerifiqueIndex(gDataBase,TTable(Components[i])) then
         begin
           RESULT := false;
           Screen.Cursor := VelhoCursor;
           ShowMessage('Problema com indices:'+TTable(Components[i]).TableName);
           exit;
         end;
{$ifdef MLSA}
         if ( uppercase(TTable(Components[i]).TableName) = 'NFISCAL.DBF') then
            if (FileDAtetoDateTime(FileAge(gDataBase.Directory+TTable(Components[i]).TableName)) <=
               strtoDate('25/10/2002') ) then
               ManejeNFiscal(gdatabase,oTable);
{$endif}

          



       end;
    end;
  end;
// Reconstrua_ADODataSource(tblDiretori);
//  ProgressBar1.visible := false;
  result := true;

end;


//
{  fs := TFileStream.Create('C:\Users\Ptosto\Documents\tabelas2.txt', fmOpenWrite or fmCreate);
  //fs.Write(s, Length(s));	// this will give you garbage
  for i := 0 to stringTabelas.Count - 1 do
  begin
     s :=   stringTabelas[i]+'';

     fs.Write(PChar(s)^, Length(s));	// this is the correct way
    // retorno := CHR(13);
    // fs.Write(PChar(retorno)^, Length(retorno));
     retorno := chr(10);
     fs.Write(PChar(retorno)^, Length(retorno));
  end;
  fs.Destroy();
 }
Screen.Cursor := VelhoCursor;
end;


procedure TFrmDiretorios.tblDiretoriCAMINHOValidate(Sender: TField);
begin
with sender as TStringField do
begin
   try
   if ProcureDiretorio(Value) = false then
   begin
     ShowMessage('Diretorio Invalido');
     Abort;
   end;
   finally
   end;
end;


end;

procedure TFrmDiretorios.FormCreate(Sender: TObject);


begin
  inherited;

  if not tblDiretori.Exists then
  begin
     dbgrid1.datasource := nil;
     with tblDiretori do
     begin
       close;
       with FieldDefs do begin
        Clear;
         with AddFieldDef do begin
         Name := 'SISTEMA';
         DataType := ftString;
         Size := 15;
         end;
         with AddFieldDef do begin
         Name := 'CAMINHO';
         DataType := ftString;
         Size := 25;
         end;
       end;
       IndexDefs.Clear;
       CreateTable;

       beforepost := nil;
       active := true;


       append;
       FieldByName('SISTEMA').asString := 'PATRIMONIO';
       post;

       append;
       FieldByName('SISTEMA').asString := 'TRABALHO';
       post;
       append;
       FieldByName('SISTEMA').asString := 'FINAN';
       post;
       append;
       FieldByName('SISTEMA').asString := 'ESTOQUE';
       post;

       append;
       FieldByName('SISTEMA').asString := 'CONTABIL';
       post;
       BeforePOst := tblDiretoriBeforePost;
       active := false;
       active := true;
     end;
     dbgrid1.datasource := DsDiretorio;
  end;


{$ifdef RENATO}
  tblDiretori.Filter := '(SISTEMA <> ''FINAN'') AND (SISTEMA <> ''ESTOQUE'') AND (SISTEMA <> ''CONTABIL'')';
  tblDiretori.Filtered := true;
{$ENDIF}

with tblDiretori do
begin
  active := true;
end;
{  disableCOntrols;
  active := true;
  campo := FindField('CAMINHO');
  if campo <> nil then
  begin
     campo.onSettext :=  tblDiretoriCAMINHOSetText;
     campo.OnValidate :=  tblDiretoriCAMINHOValidate;
  end;

  //dsDiretorio.DataSet := tblDiretori;
  //DBEdit11.datasource := DsDiretorio;
  //DBEdit11.DataField := 'CAMINHO';
  enableControls;

end;}

  THackDBGrid(DBGrid1).FixedCols := 2;
end;

end.
