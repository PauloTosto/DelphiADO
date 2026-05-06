unit class_Xml;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Data.DB, Vcl.Grids, Vcl.DBGrids,
  Vcl.ExtCtrls, Vcl.Buttons, ComObj, MSXML, Xml.xmldom, Xml.XMLIntf,
  Xml.Win.msxmldom, Xml.XMLDoc, Vcl.StdCtrls, adodb, ntableado, funcoes_server,
  funcoes_transf_DBF;

type

  TClassXml = class(TWinControl)

    // ListaCargos: TStrings;
  private
    OpenDialog1: TOpenDialog;
  public
    // oFinPagar, oFinReceber: TAdoFiltroEspecial;
    // Data0Fin, Data1Fin, Data2Fin: Tdate;
    vtCtaCentr, vtMov_Pgrc, vtMovFin: TAdoDataSet;

    adoNCM: TAdoDataSet;

    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    Function CrievtCtaCentr: boolean;
    Function CrievtMov_PgRc: boolean;
    function CrievtMovFin: boolean;
    procedure Execute;
    Procedure BusqueContaPlacon;

    procedure TabelaNCM_XmlparaDBf;
    Function CrieTabelaNCM: boolean;
  end;

implementation

uses u_dmadofinan;

{ TClassXml }

procedure TClassXml.BusqueContaPlacon;
var
  cnpj: string;
  desc2: string;
  numconta: string;
begin
  if (vtMov_Pgrc = nil) or (vtMov_Pgrc.RecordCount = 0) then
    exit;

  // dmadofinan.
  vtMov_Pgrc.Sort := 'CNPJ';
  vtMov_Pgrc.First;
  dmadofinan.AtualQuery('FORN_CLI');
  with dmadofinan.QrFornCli do
  begin
    // open;
    filtered := false;
    while (not vtMov_Pgrc.Eof) do
    begin
      cnpj := vtMov_Pgrc.FieldByName('CNPJ').AsString;
      Filter := 'CGC = ' + QuotedStr(trim(cnpj));
      filtered := true;
      numconta := '';
      desc2 := '';
      if RecordCount > 0 then
      begin
        numconta := FieldByName('NUMCONTA').AsString;
        desc2 := FieldByName('DESC2').AsString;
      end;
      while (not vtMov_Pgrc.Eof) and
        (cnpj = vtMov_Pgrc.FieldByName('CNPJ').AsString) do
      begin
        if (numconta <> '') or (desc2 <> '') then
        begin
          vtMov_Pgrc.Edit;
          // vtMov_Pgrc.FieldByName('NUMCONTA').AsString := numconta;
          vtMov_Pgrc.FieldByName('CREDITO').AsString := desc2;
          if (desc2 = '') then
            vtMov_Pgrc.FieldByName('CREDITO').AsString := numconta;
          vtMov_Pgrc.FieldByName('EMISSOR').AsString := numconta;

          vtMov_Pgrc.Post;
        end;
        vtMov_Pgrc.Next;
      end;

    end;

    filtered := false;
  end;

end;

constructor TClassXml.Create(AOwner: TComponent);
begin
  inherited;
  OpenDialog1 := TOpenDialog.Create(self);
  with OpenDialog1 do
  begin
    Options := Options + [ofAllowMultiSelect];
    FileName := '';
    Filter := 'Documentos do XML|*.XML;Todos Arquivos|*.*';
    DefaultExt := 'XML';
    Title := 'N.F. em XML';
  end;
  CrievtCtaCentr();
  CrievtMov_PgRc();
  CrievtMovFin();

end;

destructor TClassXml.Destroy;
begin
  OpenDialog1.Destroy;
  inherited;
end;

procedure TClassXml.Execute;
var
  tfile: string;
  Xml: IXMLDOMDocument;
  node: IXMLDomNode;
  atributo: IXMLDomNode;
  nodes_row, nodes_se: IXMLDomNodeList;
  i, j, numarq: Integer;
  url: string;
  idmestre, idctacentr, idmovfin: Integer;
  data_emi: TDate;
  strdata_emi: string;
  total, desconto: double;
  oform: TFormatSettings;
  id_ENF, versao: string;
  qrNF : TadoDataSet;
begin
   qrNF := TadoDataSet.Create(self);
   qrNF := DevolveQuery('SELECT * FROM NF_REFER',dmadofinan.PATH_ESCRITOR,'',QrNF);
  with OpenDialog1 do
  begin
    // Options  := Options + [ofAllowMultiSelect];
    FileName := '';
    Filter := 'Documentos do XML|*.XML;Todos Arquivos|*.*';
    DefaultExt := 'XML';
    Title := 'N.F. em XML';
    if not Execute then
      exit;
  end;
  // tfile:= 'X:\RECEPÇÃO\Notas Fiscais\Coopag\NF-e JAN e FEV\29110213735600000140550010000014572452101890-nfe-sign.xml';
  // put url or file name
  // url := 'http://softez.pp.ua/gg.xml';
  url := tfile;
  Xml := CreateOleObject('Microsoft.XMLDOM') as IXMLDOMDocument;
  Xml.async := false;
  vtMov_Pgrc.Sort := 'ID DESC';
  idmestre := 0;
  if (vtMov_Pgrc.RecordCount > 0) then
  begin
    vtMov_Pgrc.First;
    idmestre := vtMov_Pgrc.FieldByName('ID').AsInteger;
  end;

  idmovfin := 0;
  if (vtMovFin.RecordCount > 0) then
  begin
    vtMovFin.First;
    idmestre := vtMovFin.FieldByName('ID').AsInteger;
  end;
  GetLocaleFormatSettings(GetThreadLocale, oform);
  oform.ThousandSeparator := ',';
  oform.DecimalSeparator := '.';
  // oForm.ShortDateFormat := 'yyyy-mm-dd';
  idctacentr := 0;
  if (vtCtaCentr.RecordCount > 0) then
  begin
    vtCtaCentr.First;
    idmestre := vtMov_Pgrc.FieldByName('ID').AsInteger;
  end;

  for numarq := 0 to OpenDialog1.Files.count - 1 do
  begin
    url := OpenDialog1.Files.strings[numarq];

    Xml.load(url);
    // or use loadXML to load XML document using a supplied string
    if Xml.parseError.errorCode <> 0 then
      raise Exception.Create('XML Load error:' + Xml.parseError.reason);

    id_ENF := '';
    versao := ''; // Xml.
    nodes_row := Xml.selectNodes('nfeProc/NFe/infNFe');
    if (nodes_row.length > 0) then
    begin
      atributo := nodes_row[0].attributes.getNamedItem('Id');
      if Assigned(atributo) then
      begin
        id_ENF := atributo.nodeValue;
      end;
      try
        if (nodes_row[0].attributes.length > 1) then
        begin
          atributo := nodes_row[0].attributes.getNamedItem('versao');
          if Assigned(atributo) then
          begin
            versao := atributo.nodeValue;
          end;
        end;
      finally
      end;
    end;

    qrNf.Filtered := false;

    qrNf.Filter := 'ID_ENF = '+QuotedStr(id_ENF);
    qrNf.Filtered := true;
    if (qrNf.RecordCount > 0)  then
    begin
       qrNf.Filtered := false;
       ShowMessage('Nota Fiscal já Lancada:'+id_ENF);
       continue;
    end;


    nodes_row := Xml.selectNodes('nfeProc/NFe/infNFe/ide');
    if (nodes_row.length > 0) then
    begin
      vtMov_Pgrc.Insert;
      idmestre := idmestre + 1;
      vtMov_Pgrc.FieldByName('ID').AsInteger := idmestre;
      vtMov_Pgrc.FieldByName('ID_ENF').AsString := id_ENF;
      vtMov_Pgrc.FieldByName('versao').AsString := versao;

      node := nodes_row.item[0];

      vtMov_Pgrc.FieldByName('DOC_FISC').AsString :=
        node.selectSingleNode('nNF').text + '/' + node.selectSingleNode
        ('serie').text;
      vtMov_Pgrc.FieldByName('DOC').AsString :=
        node.selectSingleNode('nNF').text;
      try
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
      end;
      vtMov_Pgrc.FieldByName('DATA_EMI').AsDateTime := data_emi;
      vtMov_Pgrc.FieldByName('DATA').AsDateTime := data_emi;
    end;

    nodes_row := Xml.selectNodes('nfeProc/NFe/infNFe/emit');
    for i := 0 to nodes_row.length - 1 do
    begin
      node := nodes_row.item[i];
      vtMov_Pgrc.FieldByName('NOME').AsString :=
        node.selectSingleNode('xNome').text;
      try
      vtMov_Pgrc.FieldByName('FORN').AsString :=
        node.selectSingleNode('xFant').text;
      except

      end;
      vtMov_Pgrc.FieldByName('CNPJ').AsString :=
        node.selectSingleNode('CNPJ').text;

    end;

    nodes_row := Xml.selectNodes('nfeProc/NFe/infNFe/total/ICMSTot');
    for i := 0 to nodes_row.length - 1 do
    begin
      node := nodes_row.item[i];
      total := strtofloat(node.selectSingleNode('vProd').text, oform);
      desconto := strtofloat(node.selectSingleNode('vDesc').text, oform);
    end;
    if vtMov_Pgrc.State in [dsInsert,dsEdit]  then
    begin
       vtMov_Pgrc.FieldByName('VALOR').AsFloat := total - desconto;
       vtMov_Pgrc.FieldByName('DESCONTO').AsFloat := desconto;
       vtMov_Pgrc.Post;

    end;
    nodes_row := Xml.selectNodes('nfeProc/NFe/infNFe/det');
    for i := 0 to nodes_row.length - 1 do
    begin
      node := nodes_row.item[i];
      nodes_se := node.selectNodes('prod');
      for j := 0 to nodes_se.length - 1 do
      begin
        vtCtaCentr.Insert;
        INC(idctacentr, 1);
        vtCtaCentr.FieldByName('ID').AsInteger := idctacentr;
        vtCtaCentr.FieldByName('MOV_ID').AsInteger := idmestre;
        vtCtaCentr.FieldByName('MOV_ID_ORIG').AsInteger := idmestre;
        vtCtaCentr.FieldByName('DATA').AsDateTime := data_emi;
        node := nodes_se.item[j];
        vtCtaCentr.FieldByName('HISTORICO').AsString :=
          node.selectSingleNode('xProd').text;
        vtCtaCentr.FieldByName('NCM').AsString :=
          node.selectSingleNode('NCM').text;

        vtCtaCentr.FieldByName('UNID').AsString :=
          node.selectSingleNode('uCom').text;
        vtCtaCentr.FieldByName('QUANT').AsFloat :=
          strtofloat(node.selectSingleNode('qCom').text, oform);
        // vtCtaCentr.FieldByName('QUANT_NOVO').AsFloat := 0;
        vtCtaCentr.FieldByName('PUNIT').AsFloat :=
          strtofloat(node.selectSingleNode('vUnCom').text, oform);
        vtCtaCentr.FieldByName('VALOR').AsFloat :=
          strtofloat(node.selectSingleNode('vProd').text, oform);
        vtCtaCentr.FieldByName('SDOVALOR').AsFloat :=
          vtCtaCentr.FieldByName('VALOR').AsFloat;
        vtCtaCentr.FieldByName('SDOQUANT').AsFloat :=
          vtCtaCentr.FieldByName('QUANT').AsFloat;
        vtCtaCentr.Post;
      end;
    end;

  end;
  GetLocaleFormatSettings(GetThreadLocale, oform);
  oform.ThousandSeparator := '.';
  oform.DecimalSeparator := ',';

  BusqueContaPlacon;
end;

Function TClassXml.CrievtCtaCentr: boolean;
var
  oquery: TAdoDataSet;
begin
  result := false;

  oquery := TAdoDataSet.Create(self);
  vtCtaCentr := TAdoDataSet.Create(self);
  oquery := Devolvequery('SELECT * FROM CTACENTR WHERE ID = null',
    dmadofinan.PATH_ESCRITOR, '', oquery);
  vtCtaCentr.Clone(oquery);
  vtCtaCentr.RecordSet := nil;
  vtCtaCentr.Fields.Clear;
  with vtCtaCentr.FieldDefs do
  begin
    Add('UNID', ftString, 10, false);
    Add('PUNIT', ftFloat, 0, false);
    Add('UNID_NOVO', ftString, 10, false);
    Add('NCM', ftString, 20, false);
    Add('QUANT_NOVO', ftFloat, 0, false);
    Add('SDOQUANT', ftFloat, 0, false);
    Add('SDOVALOR', ftFloat, 0, false);
    Add('MOV_ID_ORIG', ftFloat, 0, false);
  end;
  vtCtaCentr.CreateDataSet;

  result := true;
end;

function TClassXml.CrievtMov_PgRc: boolean;
var
  oquery: TAdoDataSet;
begin
  result := false;

  oquery := TAdoDataSet.Create(self);
  vtMov_Pgrc := TAdoDataSet.Create(self);
  oquery := Devolvequery('SELECT * FROM MOV_PGRC WHERE ID = null',
    dmadofinan.PATH_ESCRITOR, '', oquery);
  vtMov_Pgrc.Clone(oquery);
  vtMov_Pgrc.RecordSet := nil;
  vtMov_Pgrc.Fields.Clear;
  with vtMov_Pgrc.FieldDefs do
  begin
    Add('CNPJ', ftString, 20, false);
    Add('NOME', ftString, 70, false);
    Add('ID_ENF', ftString, 60, false);
    Add('VERSAO', ftString, 10, false);
    Add('DESCONTO', ftFloat, 0, false);
  end;

  vtMov_Pgrc.CreateDataSet;
  result := true;
  oquery.Destroy;
end;

function TClassXml.CrievtMovFin: boolean;
var
  oquery: TAdoDataSet;
begin
  result := false;

  oquery := TAdoDataSet.Create(self);
  vtMovFin := TAdoDataSet.Create(self);
  oquery := Devolvequery('SELECT * FROM Mov_Fin WHERE ID = null',
    dmadofinan.PATH_ESCRITOR, '', oquery);
  vtMovFin.Clone(oquery);
  vtMovFin.RecordSet := nil;
  vtMovFin.Fields.Clear;
  vtMovFin.CreateDataSet;
  result := true;
  oquery.Destroy;
end;

procedure TClassXml.TabelaNCM_XmlparaDBf;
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
  with OpenDialog1 do
  begin
    // Options  := Options + [ofAllowMultiSelect];
    FileName := '';
    Filter := 'Documentos do XML|*.XML;Todos Arquivos|*.*';
    DefaultExt := 'XML';
    Title := 'NMC em XML';
    if not Execute then
      exit;
  end;
  // tfile:= 'X:\RECEPÇÃO\Notas Fiscais\Coopag\NF-e JAN e FEV\29110213735600000140550010000014572452101890-nfe-sign.xml';
  // put url or file name
  // url := 'http://softez.pp.ua/gg.xml';
  url := tfile;
  Xml := CreateOleObject('Microsoft.XMLDOM') as IXMLDOMDocument;
  Xml.async := false;

  if FileExists(dmadofinan.UD_MAPCLIENTE + '\DADOS\' + 'NCM.DBF') then
    DeleteFile(dmadofinan.UD_MAPCLIENTE + '\DADOS\' + 'NCM.DBF');

  CrieTabelaNCM;

  idmestre := 0;

  GetLocaleFormatSettings(GetThreadLocale, oform);
  oform.ThousandSeparator := ',';
  oform.DecimalSeparator := '.';
  // oForm.ShortDateFormat := 'yyyy-mm-dd';
  // for numarq := 0 to OpenDialog1.Files.count - 1 do
  // begin
  url := OpenDialog1.FileName; // .Files.strings[numarq];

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
        { if trim(nodes_se[0].text) = '' then
          begin
          // adoNCM.Edit;
          // adoNCM.FieldByName('EXEMPLO').AsString := nodes_se[1].text;
          // adoNCM.Post;
          continue;
          end; }
        adoNCM.Insert;
        idmestre := idmestre + 1;
        adoNCM.FieldByName('ID').AsInteger := idmestre;

        { if copy(nodes_se[0].text,1,3) = 'NCM' then
          begin
          adoNCM.FieldByName('CODIGO').AsString := copy(nodes_se[0].text,4);
          adoNCM.FieldByName('DESCRICAO').AsString := copy(nodes_se[1].text,10);
          end
          else
          begin }

        adoNCM.FieldByName('CODIGO').AsString := nodes_se[0].text;
        adoNCM.FieldByName('DESCRICAO').AsString := nodes_se[1].text;
        // end;

        adoNCM.Post;
      end
      else
        numarq := 1;
    end;

  end;

  // end;
end;

function TClassXml.CrieTabelaNCM: boolean;
begin
  result := false;
  if FileExists(dmadofinan.UD_MAPCLIENTE + '\DADOS\' + 'NCM.DBF') then

    exit;

  adoNCM := TAdoDataSet.Create(self);
  with adoNCM.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;
  with adoNCM.FieldDefs.AddFieldDef do
  begin
    Name := 'CODIGO';
    DataType := ftString;
    Size := 25;
  end;

  with adoNCM.FieldDefs.AddFieldDef do
  begin
    Name := 'DESCRICAO';
    DataType := ftString;
    Size := 150;
  end;
  with adoNCM.FieldDefs.AddFieldDef do
  begin
    Name := 'EXEMPLO';
    DataType := ftString;
    Size := 150;
  end;

  with adoNCM.FieldDefs.AddFieldDef do
  begin
    Name := 'ICODSER'; // desconto
    DataType := ftInteger;
  end;

  adoNCM.CreateDataSet;
  Crie_Nova_Tabela_DBF('NCM.DBF', adoNCM)

end;

end.
{

http://stackoverflow.com/questions/18587670/selectsinglenode-ixmldomnode
  uses
  MSXML;

  procedure ListValues(const FileName: string; Strings: TStrings);
  var
  I, J: Integer;
  Document: IXMLDOMDocument;
  AttributeNode: IXMLDOMNode;
  ReportSubnodes: IXMLDOMNodeList;
  OperationNodes: IXMLDOMNodeList;
  ParameterNodes: IXMLDOMNodeList;
  begin
  Document := CoDOMDocument.Create;
  if Assigned(Document) and Document.load(FileName) then
  begin
  // select all direct child nodes of the redlineaudit/report/ node
  ReportSubnodes := Document.selectNodes('//redlineaudit/report/node()');
  // check if the redlineaudit/report/ node was found and if so, then...
  if Assigned(ReportSubnodes) then
  begin
  // lock the output string list for update
  Strings.BeginUpdate;
  try
  // iterate all direct children of the redlineaudit/report/ node
  for I := 0 to ReportSubnodes.length - 1 do
  begin
  // try to find the "index" attribute of the iterated child node
  AttributeNode := ReportSubnodes[I].attributes.getNamedItem('index');
  // and if the "index" attribute is found, add a line to the list
  if Assigned(AttributeNode) then
  Strings.Add(Format('%s index = %s', [ReportSubnodes[I].nodeName, AttributeNode.nodeValue]));
  // select all "operation" child nodes of the iterated child node
  OperationNodes := ReportSubnodes[I].selectNodes('.//operation');
  // if some were found, then...
  if Assigned(OperationNodes) then
  begin
  // iterate those "operation" nodes
  for J := 0 to OperationNodes.length - 1 do
  begin
  // and again, try to find the the "index" attribute
  AttributeNode := OperationNodes[J].attributes.getNamedItem('index');
  // if there is an "index" attribute, then...
  if Assigned(AttributeNode) then
  begin
  // add an item to the output list
  Strings.Add(Format('%s index = %s', [OperationNodes[J].nodeName, AttributeNode.nodeValue]));
  // if the "index" attribute value is "1", then...
  if AttributeNode.nodeValue = '1' then
  begin
  // find the "value" attribute
  AttributeNode := OperationNodes[J].attributes.getNamedItem('value');
  // if there is a "value" attribute, add an item to the output list
  if Assigned(AttributeNode) then
  Strings.Add(Format('%s value = ''%s''', [OperationNodes[J].nodeName, AttributeNode.nodeValue]));
  end;
  end;
  end;
  end;
  // select all "sourceparaid" child nodes of the iterated child node
  ParameterNodes := ReportSubnodes[I].selectNodes('.//sourceparaid');
  // if some were found, then...
  if Assigned(ParameterNodes) then
  begin
  // iterate those "sourceparaid" nodes
  for J := 0 to ParameterNodes.length - 1 do
  begin
  // and again, try to find the the "index" attribute
  AttributeNode := ParameterNodes[J].attributes.getNamedItem('index');
  // if there is an "index" attribute and this attribute has value "0",
  // add an item to the output list
  if Assigned(AttributeNode) and (AttributeNode.nodeValue = '0') then
  Strings.Add(Format('%s index = %s', [ParameterNodes[J].nodeName, AttributeNode.nodeValue]));
  end;
  end;
  end;
  finally
  // unlock the output string list for update
  Strings.EndUpdate;
  end;
  end;
  end;
  end;

}
