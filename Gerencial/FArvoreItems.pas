unit FArvoreItems;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ComCtrls, Db, ExtCtrls, funcoes_imprime, Buttons,
       ntableAdo,
  ADODB,  funcoes_server,DBXJSON,funcoes_uti,funcoes_conversao;//, nTable1, DBTables, funcoes
// DBTables, funcoes,

type
  TfrmArvoreItems = class(TForm)
    tvArvore: TTreeView;
    Panel1: TPanel;
    tvServicos: TTreeView;
    dsServico: TDataSource;
    sbImprime: TSpeedButton;
    tblServico: TADODataSet;
    tblModelo: TADODataSet;
    QrServico: TADODataSet;
    tblClassMat: TADODataSet;
    QrModelo: TADODataSet;
    tblModeloid: TIntegerField;
    tblModelonum: TStringField;
    tblModeloprod: TStringField;    tblModelotipo: TStringField;
    tblModelocod: TStringField;
    tblModeloseq: TStringField;
    tblModelodesc: TStringField;
    tblModelocult: TStringField;
    tblClassMatid: TIntegerField;
    tblClassMatcod: TStringField;
    tblClassMatnome_mat: TStringField;
    tblClassMatnome_cont: TStringField;
    tblServicoid: TIntegerField;
    tblServicocod: TStringField;
    tblServicodesc: TStringField;
    tblServicounid: TStringField;
    tblServicotipo: TStringField;
    tblServicoindice: TBCDField;
    tblServicoapagado: TStringField;
    tblServiconindice: TBCDField;
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);

    procedure tvArvoreChange(Sender: TObject; Node: TTreeNode);
    procedure sbImprimeClick(Sender: TObject);
  private
    Recomece : Boolean;
    function TreeStrings:TList;
    { Private declarations }
  public
    { Public declarations }
  end;

TOBJDAta = class(TObject)
 tnum : string;
end;



var
  frmArvoreItems: TfrmArvoreItems;

implementation

uses u_dmadofinan;//DmTrabalho;


{$R *.DFM}

procedure TfrmArvoreItems.FormCreate(Sender: TObject);
var
 tprod, tcult, ttipo : string;
 tlitcultura, tlitProduto, tlitTipo : string;
 nivel0,nivel1,nivel2, nivel3 : TTreeNode;
 velhoCursor : TCursor;
 objData : TObjData;
begin

QrModelo := DevolveQuery('SELECT NUM,PROD,TIPO,MODELO.COD,SEQ,modelo.DESCRI as DESCRICAO,CULT from Modelo '+
   'WHERE (ALLTRIM(SEQ) = '''') AND (ALLTRIM(modelo.DESCRI) <> '''') ORDER BY PROD,CULT,TIPO',dmadofinan.PATH_TRABALHO,
      '',QrModelo);


{with QrModelo do
begin
 Close;
 params.clear;
 With SQL do
 begin
    Clear;
    Add('SELECT NUM,PROD,TIPO,COD,SEQ,modeas DESCRICAO,CULT from Modelo ');
    Add(' where ');
    Add(' ( SEQ is Null) and (model" is not Null) ');
    Add(' order by Prod,Cult,Tipo');
 end;
 prepare;
end;

 with QrServico do
  begin
     Params.CreateParam(ftString,'PNUM',ptunKnown);
     With SQL do
     begin
       Clear;
     C" as Descricao,Serv.Cod as Codserv, SERV.C" as DescServ,TIPO,PROD FROM MODELO ');
       Add('INNER JOIN "SERVIC.DBF" SERV ON (MODELO.COD = SERV.COD)');
       Add(' where ');
       Add(' ( NUM =  :PNUM)');
       Add('and ( COD <> "" )' );
       Add(' order by SERV."');
     end;
     prepare;
  end;
 }


 velhoCursor := Screen.Cursor;
 Screen.Cursor := crHourGlass;
 tvArvore.Visible := false;
 tvArvore.Items.Clear;



 Nivel0 := tvArvore.Items.Add(nil,'Classificação Lancamentos');



 While (not QrModelo.Eof) do
 begin
   tcult := QrModelo.FieldByName('Prod').asString;
   tprod := QrModelo.FieldByName('CULT').asString;
   tlitCultura := CulturaDesc(tcult);
   tlitProduto := ProdutoDesc(tprod);
   if (tlitCultura = '') and (tlitProduto = '') then
      tlitCultura := 'GERAL'
   else
      if (tlitProduto <> '') then
         tlitCultura := trim(tlitCultura)+ '|Prod.:'+ tlitproduto;

   Nivel1 := tvArvore.Items.AddChildObject(Nivel0,tLitCultura,
            nil);

   While (not QrModelo.Eof) and (tprod = QrModelo.FieldByName('CULT').asString)
      and (tcult = QrModelo.FieldByName('PROD').asString) do
   begin
        objData := TObjDAta.Create;
        objDAta.tnum  := QrModelo.FieldbyName('NUM').asString;
      Nivel2 := tvArvore.Items.AddChildObject(Nivel1,QrModelo.FieldbyName('NUM').asString +'  '+
                          QrModelo.FieldbyName('DESCRICAO').asString,
          objDAta  );
        QrModelo.next;
     end;
 end;



 tvArvore.Visible := true;
 Screen.Cursor := velhoCursor;




end;

procedure TfrmArvoreItems.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
 Action := CaFree;
end;

procedure TfrmArvoreItems.tvArvoreChange(Sender: TObject; Node: TTreeNode);

var

nivel0,nivel1 : TTreeNode;
tnum : string;
begin

with Sender as TTreeView do
begin
 if (tvArvore.Selected.HasChildren) or (tvArvore.Selected.Data = nil) then
 begin
    tvServicos.Visible := false;
    exit;
 end;
 try

  tvServicos.Items.Clear;
  Nivel0 := tvServicos.Items.AddObject(nil,'Eventos',nil);

  QrServico := DevolveQuery('SELECT NUM,SEQ,modelo.COD,modelo.DESCRI as Descricao,Serv.Cod as Codserv, SERV.DESCRI as DescServ,modelo.TIPO,PROD FROM MODELO,SERVIC as SERV '+
       ' WHERE (MODELO.COD = SERV.COD) AND'+
        ' ( NUM =  '''+TObjData(tvArvore.Selected.Data).tnum+ ''') AND '+
         ' ( ALLTRIM(modelo.COD) <> '''' )'+
       ' order by SERV.DESCRI',dmadofinan.PATH_TRABALHO,'',QrServico);


  with QrServico do
  begin
     while not eof do
     begin
        Nivel1 := tvArvore.Items.AddChildObject(Nivel0,QrServico.FieldbyName('CODServ').asString +'  '+
                       QrServico.FieldbyName('DESCServ').asString,
             nil);
        next;
     end;
  end;

  tvServicos.Visible := true;


  Nivel0.Expand(true);


 except
    raise;
 end;

end;

end;

function TfrmArvoreItems.TreeStrings:TList;
var
objLinha ,objLinha2: TObjLinha;
nodeOrigem,node0, node1, node2,nodeServ0, nodeServ1 : TTreeNode;
nodetvServ: TTreeNode;
pos : integer;
begin
with tvArvore do
begin
  nodeOrigem := Selected;
  Node0 := Items.GetFirstNode;
  result := TList.Create;
  while (Node0 <> nil) do
  begin
     objLinha := TobjLinha.Create;
     objLinha.pos := (Node0.Level  * 6);
     objLinha.campo := Node0.Text;
     objLinha.oList := nil;
     result.Add(objLinha);
     {if tvServicos.Items.Count > 0 then
     begin
     end;}
     node1 := Node0.getFirstChild;
     while node1 <> nil do
     begin
         objLinha := TobjLinha.Create;
         objLinha.pos := (Node1.Level  * 6);
         objLinha.campo := Node1.Text;
         objLinha.oList := nil;
         result.Add(objLinha);
         node2 := Node1.getFirstChild;
         while node2 <> nil do
         begin
           objLinha := TobjLinha.Create;
           objLinha.pos := (Node2.Level  * 6);
           objLinha.campo := Node2.Text;
           objLinha.oList := nil;
           Selected := Node2;
           with tvServicos do begin
              if Items.Count > 0 then
              begin
                objLinha.oList := Tlist.Create;
                nodeServ0 := Items.GetFirstNode;
                nodeServ1 := NodeServ0.getFirstChild;
                while (nodeServ1 <> nil) do
                begin
                  objLinha2 := TobjLinha.Create;
                  objLinha2.pos := objLinha.pos + (nodeServ1.Level  * 6);
                  objLinha2.campo := NodeServ1.Text;
                  objLinha2.oList := nil;
                  objLinha.oList.Add(objLinha2);
                  nodeServ1 := NodeServ1.GetNextSibling;
                end;
              end;
           end;
           result.Add(objLinha);
           Node2 := Node2.GetNextSibling;
         end;
         Node1 := Node1.GetNextSibling;
     end;
     Node0 := Node0.getNextSibling;
  end;
  Selected := NodeOrigem;
end;

end;

procedure TfrmArvoreItems.sbImprimeClick(Sender: TObject);
var
objImp : TObjImprime;
begin

objImp := TObjImprime.Create;

objimp.TipoRelatorio := 'T';
objimp.cabecalho := 'MODELOS E EVENTOS (CÓDIGOS)';
objImp.objTree.oString := TreeStrings;
objImp.Imprime;




end;

end.
