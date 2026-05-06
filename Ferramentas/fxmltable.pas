unit fxmltable;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Data.DB, Vcl.Grids, Vcl.DBGrids,
  Vcl.ExtCtrls, Vcl.Buttons, ComObj, MSXML, Xml.xmldom, Xml.XMLIntf,
  Xml.Win.msxmldom, Xml.XMLDoc, Vcl.StdCtrls, adodb, ntableado, funcoes_server,
  funcoes_transf_DBF;

type



  TClassXmlTable = class(TWinControl)

    // ListaCargos: TStrings;
  private
    Datarecord:string;
    DataList : TStringList;
   // OpenDialog1: TOpenDialog;
  public

    adoOrigem,AdoDestino: TAdoDataSet;
    Memo1 : TMemo;
   tabelanome : string;
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    function makexml(): Integer;
     function CarregaXml(): boolean;

  end;



implementation

constructor TClassXmlTable.Create(AOwner: TComponent);
begin
  inherited;
  Memo1 := TMemo.Create(self);
  Memo1.Visible := false;
end;

destructor TClassXmlTable.Destroy;
begin
  Memo1.Destroy;
  inherited;
end;

function TClassXmlTable.makexml(): Integer;

var
  i: Integer;
  Xml, temp: String;
  doc: IXMLDomDocument;
  root, child, child1 : IXMLDomElement;
  BMark : TBytes;
  begin
  try
    {if (adoOrigem = null) then
    begin
       ShowMessage('Tabela de Origem???');
       exit;
    end;
    if (adoOrigem.RecordCount = 0) then
    begin
       ShowMessage('Tabela de Origem Vazia???');
       exit;
    end;
     }


    Xml := tabelanome;
    doc := CreateOleObject('Microsoft.XMLDOM') as IXMLDomDocument;
    // Set the root name of the xml
    // file as that of the table name.
    // In this case "country"
    root := doc.createElement(Xml);
    doc.appendchild(root);
    // This while loop will go through the
    // entire table to generate the xml file
    BMark := adoOrigem.GetBookmark;
    adoOrigem.First;
    while not adoOrigem.eof do
    begin
      // adds the first level children , Records
      child := doc.createElement('Records');
      root.appendchild(child);
      for i := 0 to adoOrigem.FieldCount - 1 do
      begin
        // adds second level children
        child1 := doc.createElement(adoOrigem.Fields[i].FieldName);
        child.appendchild(child1);
        // Check field types
        case TFieldType(Ord(adoOrigem.Fields[i].DataType)) of
          ftString:
            begin
              if adoOrigem.Fields[i].AsString = '' then
                temp := '' // 'null'  //Put a default string
              else
                temp := adoOrigem.Fields[i].AsString;
            end;

          ftInteger, ftWord, ftSmallint:
            begin
              if adoOrigem.Fields[i].AsInteger > 0 then
                temp := IntToStr(adoOrigem.Fields[i].AsInteger)
              else
                temp := '0';
            end;

          ftFloat, ftCurrency, ftBCD:
            begin
              if adoOrigem.Fields[i].AsFloat > 0 then
                temp := FloatToStr(adoOrigem.Fields[i].AsFloat)
              else
                temp := '0';
            end;

          ftBoolean:
            begin
              if adoOrigem.Fields[i].Value then
                temp := 'True'
              else
                temp := 'False';
            end;

          ftDate:
            begin
              if (not adoOrigem.Fields[i].IsNull) or
                (Length(Trim(adoOrigem.Fields[i].AsString)) > 0) then
                temp := FormatDateTime('MM/DD/YYYY',
                  adoOrigem.Fields[i].AsDateTime)
              else
                // put a valid default date
                temp := '01/01/2000';
            end;

          ftDateTime:
            begin
              if (not adoOrigem.Fields[i].IsNull) or
                (Length(Trim(adoOrigem.Fields[i].AsString)) > 0) then
                temp := FormatDateTime('MM/DD/YYYY hh:nn:ss',
                  adoOrigem.Fields[i].AsDateTime)
              else
                // Put a valid default date and time
                temp := '01/01/2000 00:00:00';
            end;

          ftTime:
            begin
              if (not adoOrigem.Fields[i].IsNull) or
                (Length(Trim(adoOrigem.Fields[i].AsString)) > 0) then
                temp := FormatDateTime('hh:nn:ss',
                  adoOrigem.Fields[i].AsDateTime)
              else
                // Put a valid default time
                temp := '00:00:00';
            end;
        end;
        child1.appendchild(doc.createTextNode(temp));
      end;
      adoOrigem.Next;
    end;
    adoOrigem.GotoBookmark(bMark);

    doc.save(Xml + '.xml');
    Result := 1;
  except
    on e: Exception do
      Result := -1;
  end;
end;


function TClassXmlTable.CarregaXml(): boolean;
function insertintotable(stpt: TStringList): Integer;
var
  i: Integer;
begin
  // adotable1.close;
  // table1.open;
  adoDestino.insert;
  for i := 0 to stpt.count - 1 do
  begin
    adoDestino.Fields[i].AsVariant := stpt[i];
  end;
  try
    adoDestino.post;
    Result := 1;
  except
    on e: Exception do
      Result := -1;
  end;
end;


procedure travelChildren(nlist1: IXMLDOMNodeList);

var
  j: Integer;
  temp: String;

begin

  for j := 0 to nlist1.Get_length - 1 do
  begin
    // node type 1 means an entity
    // and node type 5 means EntityRef
    if ((nlist1.Get_item(j).Get_nodeType = 1) or
      (nlist1.Get_item(j).Get_nodeType = 5)) then
      travelChildren(nlist1.Get_item(j).Get_childNodes)
      // node Type 3 means a text node,
      // ie you find the data
    else if (nlist1.Get_item(j).Get_nodeType = 3) then
    begin
      temp := Trim(nlist1.Get_item(j).Get_nodeValue);
      // this is for displaying a
      // single record on the memo
      dataRecord := dataRecord + ',' + temp;
      // Datalist will contain one record
      // after completing one full travel
      // through the node list
      DataList.Add(temp);
    end
  end;
end;

var
count : integer;

doc, root, child, child1: IXMLDomDocument;
i ,ret_val: integer;
nlist : IXMLDOMNodeLIst;
strData:string;
begin
  try
    if (AdoDestino = nil) then
    begin
       ShowMessage('Erro Tabela Destino');
       exit;
    end;
    count := 1;
    DataList := TStringList.Create;
    memo1.Clear;
    doc := CreateOleObject('Microsoft.XMLDOM') as IXMLDomDocument;
    // Load country.xml file
    doc.load(tabelanome+'.xml');
    nlist := doc.getElementsByTagName('Records');
  //  memo1.lines.append('Table Name  :country');
   // memo1.lines.append('---------------------');
    for i := 0 to nlist.Get_Length   - 1 do
    begin
      travelChildren(nlist.Get_item(i).Get_childNodes);
      // Removes the first character(,)
      // from dataRecord
      strData := copy(dataRecord, 2, Length(dataRecord));
     // memo1.lines.append(strData);
      dataRecord := '';
      ret_val := insertintotable(DataList);
      if ret_val = 1 then
        memo1.lines.append('Data inserted successfully.............!')
      else if ret_val = -1 then
        memo1.lines.append('Error while updating.....Try again.....!');
     // memo1.lines.append('=======(Record no. :' + IntToStr(count) + ')');

      DataList.Clear;
      count := count + 1;
    end;
  except
    on e: Exception do
      Showmessage(e.message);
  end;
  if Memo1.Lines.Count > 0 then
  begin
     ShowMessage('Insucesso ao gerar tabela');
  end;
end; { Note: nlist variable

  contains a list of nodes.In our case the first node list is as follows:

  .. .<Records><Name> Argentina < / Name > <Capital> Buenos Aires < / Capital
  > <Continent> South America < / Continent > <Area>2777815 < / Area
  > <Population>32300003 < / Population > < / Records >
  .. .We are passing this node list to a recursive function travelChildren.
  this will recursively travel through the node list until it finds a text
  node(Data).this text Data will be added to a TStringList(DataList)
  variable.When the travelChildren completes the first travel through the node
  list(nlist), DataList will contain the strings Argentina, Buenos Aires,
  South America, 2777815,
  32300003. Finally We pass this stringlist(DataList)
  to the function insertintotable,
  which will insert one record in to the selected(Country)
  table.this will be repeated for the whole Xml file.
}


end.

{
  function TForm1.makeXml(table: TTable): Integer;
  var
  i   : Integer;
  xml,temp : String;
  begin
  try
  table.close;
  table.open;
  xml  := table.TableName;
  doc  := CreateOleObject('Microsoft.XMLDOM')
  as IXMLDomDocument;
  //Set the root name of the xml
  file as that of the table name.
  //In this case "country"
  root := doc.createElement(xml);
  doc.appendchild(root);
  //This while loop will go through the
  entire table to generate the xml file
  while not table.eof do begin
  //adds the first level children , Records
  child:= doc.createElement('Records');
  root.appendchild(child);
  for i:=0 to table.FieldCount-1 do begin
  //adds second level children
  child1 := doc.createElement
  (table.Fields[i].FieldName);
  child.appendchild(child1);
  //Check field types
  case TFieldType
  (Ord(table.Fields[i].DataType)) of
  ftString:
  begin
  if Table.Fields[i].AsString ='' then
  temp :='null'  //Put a default string
  else
  temp := table.Fields[i].AsString;
  end;

  ftInteger, ftWord, ftSmallint:
  begin
  if Table.Fields[i].AsInteger > 0 then
  temp := IntToStr(table.Fields[i].AsInteger)
  else
  temp := '0';
  end;

  ftFloat, ftCurrency, ftBCD:
  begin
  if table.Fields[i].AsFloat > 0 then
  temp := FloatToStr(table.Fields[i].AsFloat)
  else
  temp := '0';
  end;

  ftBoolean:
  begin
  if table.Fields[i].Value then
  temp:= 'True'
  else
  temp:= 'False';
  end;

  ftDate:
  begin
  if (not table.Fields[i].IsNull) or
  (Length(Trim(table.Fields[i].AsString))
  > 0) then
  temp := FormatDateTime
  ('MM/DD/YYYY',
  table.Fields[i].AsDateTime)
  else
  //put a valid default date
  temp:= '01/01/2000';
  end;

  ftDateTime:
  begin
  if (not table.Fields[i].IsNull) or
  (Length(Trim(table.Fields[i].AsString))
  > 0) then
  temp := FormatDateTime
  ('MM/DD/YYYY hh:nn:ss',
  table.Fields[i].AsDateTime)
  else
  //Put a valid default date and time
  temp := '01/01/2000 00:00:00';
  end;

  ftTime:
  begin
  if (not table.Fields[i].IsNull) or
  (Length(Trim(table.Fields[i].AsString))
  > 0) then
  temp := FormatDateTime
  ('hh:nn:ss',
  table.Fields[i].AsDateTime)
  else
  //Put a valid default time
  temp := '00:00:00';
  end;
  end;
  child1.appendChild(doc.createTextNode(temp));
  end;
  table.Next;
  end;
  doc.save(xml+'.xml');
  memo1.lines.Append(doc.xml);
  Result:=1;
  except
  on e:Exception do
  Result:=-1;
  end;
  end;
  Call the above function in Button1's OnClick event handler:

  procedure TForm1.Button1Click(Sender: TObject);
  begin
  if makeXml(table1)=1 then
  showmessage('XML Generated')
  else
  showmessage('Error while generating XML File');
  end;
  If you open the generated XML file (country.xml) in IE, it should look something like:

  <country>
  <Records>
  <Name>Argentina</Name>
  <Capital>Buenos Aires</Capital>
  <Continent>South America</Continent>
  <Area>2777815</Area>
  <Population>32300003</Population>
  </Records>
  <Records>
  <Name>Bolivia</Name>
  <Capital>La Paz</Capital>
  <Continent>South America</Continent>
  <Area>1098575</Area>
  <Population>7300000</Population>
  </Records>
  ...
  <Records>
  <Name>Venezuela</Name>
  <Capital>Caracas</Capital>
  <Continent>South America</Continent>
  <Area>912047</Area>
  <Population>19700000</Population>
  </Records>
  </country>
  From XML to Database
  You have created the XML file from the existing data in the country table. So the data in the generated XML file and the country table are same. If you try to insert the data into the country table from the generated XML file without deleting the existing data in the country table it will show the error "Primary key violation". Therefore you must delete all the existing data from the table before going on with the following actions/code.

  Add another Button control (Button2) and a Memo to the main form. Add the next code to the OnClick event of Button2. The Memo is for displaying the status of insertion (sussess/failure).

  procedure TForm1.Button2Click(Sender: TObject);
  var
  i,ret_val,count : Integer;
  strData : String;
  begin
  {
  Before inserting data in to the country table,
  make sure that the data in the generated xml
  file (country.xml) and country table (DBDEMOS)
  are different.
}
{ try count := 1; DataList := TStringList.Create; memo1.Clear;
  doc := CreateOleObject
  ('Microsoft.XMLDOM') as IXMLDomDocument;
  // Load country.xml file
  doc.load
  ('country.xml'); nlist := doc.getElementsByTagName
  ('Records'); memo1.lines.append
  ('Table Name  :country'); memo1.lines.append
  ('---------------------');
  for i := 0 to nlist.Get_length - 1 do begin travelChildren
  (nlist.Get_item(i).Get_childNodes);
  // Removes the first character(,)
  // from dataRecord
  strData := copy
  (dataRecord, 2, Length(dataRecord)); memo1.lines.append
  (strData); dataRecord := ''; ret_val := insertintotable
  (DataList); if ret_val = 1 then memo1.lines.append
  ('Data inserted successfully.............!') else if ret_val = -1
  then memo1.lines.append
  ('Error while updating.....Try again.....!'); memo1.lines.append
  ('=======(Record no. :' + IntToStr(count) + ')'); DataList.Clear;
  count := count + 1; end; except on e: Exception do Showmessage
  (e.message); end; end; Note: nlist variable

  contains a list of nodes.In our case the first node list is as follows:

  .. .<Records><Name> Argentina < / Name > <Capital> Buenos Aires < / Capital
  > <Continent> South America < / Continent > <Area>2777815 < / Area
  > <Population>32300003 < / Population > < / Records >
  .. .We are passing this node list to a recursive function travelChildren.
  this will recursively travel through the node list until it finds a text
  node(Data).this text Data will be added to a TStringList(DataList)
  variable.When the travelChildren completes the first travel through the node
  list(nlist), DataList will contain the strings Argentina, Buenos Aires,
  South America, 2777815,
  32300003. Finally We pass this stringlist(DataList)
  to the function insertintotable,
  which will insert one record in to the selected(Country)
  table.this will be repeated for the whole Xml file.

  procedure TForm1.travelChildren(nlist1: IXMLDOMNodeList);

  var
  j: Integer;
  temp: String;

  begin
  for j := 0 to nlist1.Get_length - 1 do
  begin
  // node type 1 means an entity
  // and node type 5 means EntityRef
  if ((nlist1.Get_item(j).Get_nodeType = 1) or
  (nlist1.Get_item(j).Get_nodeType = 5)) then
  travelChildren(nlist1.Get_item(j).Get_childNodes)
  // node Type 3 means a text node,
  // ie you find the data
  else if (nlist1.Get_item(j).Get_nodeType = 3) then
  begin
  temp := Trim(nlist1.Get_item(j).Get_nodeValue);
  // this is for displaying a
  // single record on the memo
  dataRecord := dataRecord + ',' + temp;
  // Datalist will contain one record
  // after completing one full travel
  // through the node list
  DataList.Add(temp);
  end
  end;
  end;

  Conclusion the code from this article is available
  for download.You can generalize this program for any database,
  so that Data can be transfered through Xml files
  in a network(or over the Internet) and
  update a database at the other end.i have not consider the special characters
  like &, < , > ,
  ','', etc. while generating the XML files from tables. You can change this program in such a way to replace this special characters with corresponding XML equivilents while generating XML file.

  Don 't forget to post your questions, concerns, views and comments to this article on the Delphi Programming Forum.

}
