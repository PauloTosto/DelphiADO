unit u_XML_Cliente;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Data.DB, Vcl.Grids, Vcl.DBGrids,
  Vcl.ExtCtrls, Vcl.Buttons, ComObj, MSXML, Xml.xmldom, Xml.XMLIntf,
  Xml.Win.msxmldom, Xml.XMLDoc, Vcl.StdCtrls, adodb, ntableado, funcoes_server,
  funcoes_transf_DBF;

type

  TClassXmlCliente = class(TObject)
  private
    oformatado: TFormatSettings;
    Fdiretorio: string;
    procedure TabelaNCM_XmlparaDBf;
    Function CrievtCliente: TadoDataSet;
    Function CrievtProduto: TadoDataSet;

    // ListaCargos: TStrings;
    // private
    // OpenDialog1: TOpenDialog;
  public
    vtClientes: TadoDataSet;
    vtProduto : TadoDataSet;
    vtTransportadora: TadoDataSet;

    constructor Create(diretorio: string);
    destructor Destroy; override;

    // Function CrievtMov_PgRc: boolean;
    // function CrievtMovFin: boolean;
    procedure Execute(chavetabela: string;AdoVirtual:TadoDataSet);

  end;

implementation

uses u_dmadofinan;

{ TClassXml }

constructor TClassXmlCliente.Create(diretorio: string);
begin
  Fdiretorio := diretorio;
  { OpenDialog1 := TOpenDialog.Create(self);
    with OpenDialog1 do
    begin
    Options := Options + [ofAllowMultiSelect];
    FileName := '';
    Filter := 'Documentos do XML|*.XML;Todos Arquivos|*.*';
    DefaultExt := 'XML';
    Title := 'N.F. em XML';
    end; }
  CrievtCliente();
  CrievtProduto();

  // CrievtMov_PgRc();
  // CrievtMovFin();

end;

destructor TClassXmlCliente.Destroy;
begin
  // OpenDialog1.Destroy;
  inherited;
end;

procedure TClassXmlCliente.Execute(chavetabela: String;AdoVirtual:TadoDataSet);

  procedure recorrente(nodeChild: IXMLDomNode;adoVirtual:TAdoDataSet);
  var
    node :IXMLDomNode;
   // tipoOle : LongWord;
   tem_child:WordBool;
   datatype : OleVariant;
   numero : integer;
   texto:string;
   i : integer;
  begin

   // vtClientes.Insert;
   if nodeChild.childNodes.length > 0 then
      node := nodeChild.firstChild;
    while node <> nil do
    begin
        //tem_child := node.hasChildNodes;
 //     numero := node.attributes.length;
 //     datatype := node.Get_dataType;
       // and ( node.nodeTypeString <> 'element')
    //  texto := node.nodeTypeString;
    //  i := node.attributes.length;
      if (node.childNodes.length = 1) and (node.firstChild.nodeTypeString = 'text')  then
      begin
        if (adoVirtual.FieldDefs.Find(node.nodeName) <> nil) then
        begin
       //    tipoOle := node.nodeType;
          if adoVirtual.FieldDefs.Find(node.nodeName).DataType = ftString then
             adoVirtual.FieldByName(node.nodeName).AsString := node.text
          else
            if adoVirtual.FieldDefs.Find(node.nodeName).DataType = ftInteger then
            begin    try
                  adoVirtual.FieldByName(node.nodeName).AsInteger := strtoint(node.text);
                except
                  adoVirtual.FieldByName(node.nodeName).AsInteger := 0;
                end;
            end
           else
            if adoVirtual.FieldDefs.Find(node.nodeName).DataType = ftBCD then
            begin
                try
                  adoVirtual.FieldByName(node.nodeName).AsFloat := strtoFloat(node.text,oformatado);
                except
                  adoVirtual.FieldByName(node.nodeName).AsFloat := 0;
                end;
            end


        end
        else
        begin
          ShowMessage('Falta campo tabela:' + node.nodeName)
        end;
      end
      else
      begin
          recorrente(node,AdoVirtual);
      end;

      node := node.nextSibling;
    end;
  //result := true;
  end;

var
  tfile: string;
  Xml: IXMLDOMDocument;
  node: IXMLDomNode;
  node_ver: IXMLDomNode;
  nodes_row, nodes_detalhe: IXMLDomNodeList;
  i, j, numarq: Integer;
  url: string;
  idmestre, idctacentr, idmovfin: Integer;
  data_emi: TDate;
  strdata_emi: string;
  total, desconto: double;
//  oform: TFormatSettings;
  id_ENF, versao: string;
  // qrNF : TadoDataSet;
  SR: TSearchRec;
  Lista: TStrings;
  xnome, CNPJ: string;

begin
  // url := tfile;

  Xml := CreateOleObject('Microsoft.XMLDOM') as IXMLDOMDocument;
  Xml.async := false;
  GetLocaleFormatSettings(GetThreadLocale, oformatado);
  oformatado.ThousandSeparator := ',';
  oformatado.DecimalSeparator := '.';
  oformatado.ShortDateFormat := 'yyyy-mm-dd';

  Lista := TStringList.Create;

  if FindFirst(Fdiretorio + '\' + '*.XML', faAnyFile, SR) = 0 then

  begin

    repeat
      if SR.Attr <> 0 then
      begin
        // incremento := 0;
        if (POS(chavetabela, SR.Name) <> 0) then
        begin
          Lista.Add(Fdiretorio + '\' + SR.Name)
        end;
      end;
    until FindNext(SR) <> 0;

    FindClose(SR);

  end;

  for numarq := 0 to Lista.count - 1 do
  begin
    url := Lista[numarq];

    Xml.load(url);
    // or use loadXML to load XML document using a supplied string
    if Xml.parseError.errorCode <> 0 then
      raise Exception.Create('XML Load error:' + Xml.parseError.reason);

    id_ENF := '';
    versao := ''; // Xml.
  //  nodes_detalhe := Xml.selectNodes('sistema/dest');
     nodes_detalhe := Xml.selectNodes('sistema');

    if (nodes_detalhe.length > 0) then
    begin
        node_ver := nodes_detalhe[0].FirstChild;
        if node_ver = nil then
        continue;
       AdoVirtual.Insert;
       recorrente(node_ver,AdoVirtual);


     { node_ver := nodes_detalhe[0].FirstChild;
      if node_ver = nil then
        continue;
      vtClientes.Insert;
      while node_ver <> nil do
      begin
        if node_ver.childNodes.length = 1 then
        begin
          if (vtClientes.FieldDefs.Find(node_ver.nodeName) <> nil) then
            vtClientes.FieldByName(node_ver.nodeName).AsString := node_ver.text
          else
          begin
            ShowMessage('Falta campo tabela:' + node_ver.nodeName)
          end;
        end
        else
        begin
          recorrente(node_ver);

        end;

        node_ver := node_ver.nextSibling;
      end;
     }
     { nodes_row := Xml.selectNodes('sistema/dest/enderDest');
      if (nodes_row.length > 0) then
      begin
        node_ver := nodes_row[0].FirstChild;
        while node_ver <> nil do
        begin
          vtClientes.FieldByName(node_ver.nodeName).AsString := node_ver.text;
          node_ver := node_ver.nextSibling;
        end;

        [ try
          strdata_emi := copy(node.selectSingleNode('dhEmi').text, 1, 10);
          strdata_emi := copy(strdata_emi, 9, 2) + '/' + copy(strdata_emi, 6, 2) +
          '/' + copy(strdata_emi, 1, 4);
          except
          // oldfashion
          strdata_emi := copy(node.selectSingleNode('dEmi').text, 1, 10);
          strdata_emi := copy(strdata_emi, 9, 2) + '/' + copy(strdata_emi, 6, 2) +
          '/' + copy(strdata_emi, 1, 4);
          end;

          try
          data_emi := strtodate(strdata_emi);
          except
          data_emi := date;
          end; ]

      end;}
      adoVirtual.post;

    end;

  end;

  GetLocaleFormatSettings(GetThreadLocale, oformatado);
  oformatado.ThousandSeparator := '.';
  oformatado.DecimalSeparator := ',';

end;

Function TClassXmlCliente.CrievtCliente(): TadoDataSet;
begin

  vtClientes := TadoDataSet.Create(nil);

  with vtClientes.FieldDefs do
  begin
    Add('CNPJ', ftString, 14, false);
    Add('xNOME', ftString, 65, false);
    Add('xLgr', ftString, 65, false);
    Add('nro', ftString, 10, false);
    Add('xCpl', ftString, 30, false);
    Add('xBairro', ftString, 40, false);
    Add('cMun', ftString, 20, false);
    Add('xMun', ftString, 30, false);
    Add('UF', ftString, 2, false);
    Add('CEP', ftString, 12, false);
    Add('cPais', ftString, 5, false);
    Add('xPais', ftString, 25, false);
    Add('fone', ftString, 15, false);
    Add('IE', ftString, 15, false);
    Add('email', ftString, 25, false);

  end;
  vtClientes.CreateDataSet;
  result := vtClientes;
end;


Function TClassXmlCliente.CrievtProduto(): TadoDataSet;
begin

  vtProduto := TadoDataSet.Create(nil);

  with vtProduto.FieldDefs do
  begin
    Add('cProd', ftString, 4, false);
    Add('xProd', ftString, 45, false);
    Add('uCom', ftString, 10, false);
    Add('uTrib', ftString, 10, false);
    Add('vUnCom', ftBCD, 0, false);
    Add('vUnTrib', ftBCD, 0, false);
    Add('orig', ftInteger, 0, false);
    Add('CST', ftInteger, 0, false);
    Add('pICMS', ftBCD, 2, false);

  end;
  vtProduto.CreateDataSet;
  result := vtProduto;
end;



{<cProd>001</cProd>

<xProd>Cacau seco em amendoas</xProd>

<uCom>kg</uCom>

<uTrib>kg</uTrib>

<vUnCom>2.0000</vUnCom>

<vUnTrib>2.0000</vUnTrib>
</prod>
-<imposto>
-<ICMS>
<orig>0</orig>

<CST>51</CST>

<pICMS>17.00</pICMS>

</ICMS>

</imposto>

</det>

 }

procedure TClassXmlCliente.TabelaNCM_XmlparaDBf;
var
  tfile: string;
  Xml: IXMLDOMDocument;
  node: IXMLDomNode;
  nodes_table, nodes_row, nodes_se: IXMLDomNodeList;
  i, j, z, numarq: Integer;
  url: string;
  idmestre, idctacentr, idmovfin: Integer;
  data_emi: TDate;
  strdata_emi: string;
  total, desconto: double;
  oform: TFormatSettings;
begin
  url := tfile;
  Xml := CreateOleObject('Microsoft.XMLDOM') as IXMLDOMDocument;
  Xml.async := false;

  if FileExists(dmadofinan.UD_MAPCLIENTE + '\DADOS\' + 'NCM.DBF') then
    DeleteFile(dmadofinan.UD_MAPCLIENTE + '\DADOS\' + 'NCM.DBF');

  // CrieTabelaNCM;

  idmestre := 0;

  GetLocaleFormatSettings(GetThreadLocale, oform);
  oform.ThousandSeparator := ',';
  oform.DecimalSeparator := '.';
  // oForm.ShortDateFormat := 'yyyy-mm-dd';
  // for numarq := 0 to OpenDialog1.Files.count - 1 do
  // begin
  // url := OpenDialog1.FileName; // .Files.strings[numarq];

  Xml.load(url);
  // or use loadXML to load XML document using a supplied string
  if Xml.parseError.errorCode <> 0 then
    raise Exception.Create('XML Load error:' + Xml.parseError.reason);

  nodes_table := Xml.selectNodes('TaggedPDF-doc/Table');
  for i := 0 to nodes_table.length - 1 do
  begin
    node := nodes_table.item[i];
    nodes_row := node.selectNodes('TR');
    for j := 0 to nodes_row.length - 1 do
    begin
      node := nodes_row.item[j];
      nodes_se := node.selectNodes('TD');
      if nodes_se.length > 1 then
      begin
        if (nodes_se[0].text = 'NCM') then
          continue;
        if trim(nodes_se[0].text) = '' then
          continue;

        if not((length(trim(nodes_se[0].text)) = 5) and
          (copy(nodes_se[0].text, 3, 1) = '.')) then
          continue;
        //adoNCM.Insert;
        idmestre := idmestre + 1;
        //adoNCM.FieldByName('ID').AsInteger := idmestre;
        //adoNCM.FieldByName('CODIGO').AsString := nodes_se[0].text;
       // adoNCM.FieldByName('DESCRICAO').AsString := nodes_se[1].text;
        // end;

       // adoNCM.post;
      end
      else
        numarq := 1;
    end;

  end;

  // end;
end;

end.
