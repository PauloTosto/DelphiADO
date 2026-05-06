unit AdoParsePt;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Data.DB,
  Data.Win.AdoDB,
  Winapi.ADOInt, DBXJSON,System.JSON;

type
  ClassAdoParse = Class(TObject)
    public
      function JSontoAdoDataSet(var adodataset: TAdoDataSet;
        arrayJSon: TJSONArray): TAdoDataSet;
    public
      function AdoDataSettoJson(const recordset: TAdoDataSet): TJSONArray;
    public
      function AdoDataSettoJsonPadrao(const recordset: TAdoDataSet): TJSONArray;
  End;

  ClassNotifyField = Class(TObject)
    public
      name: string;
    public
      onchange: TFieldNotifyEvent;
    public
      onsetText: TFieldSetTextEvent;
    public
      ongetText: TFieldGetTextEvent;
    public
      onValidate: TFieldNotifyEvent;
  End;

  ClassDisplayField = Class(TObject)
    public
      name: string;
    public
      Display: string;
    public
      Edit: string;
  End;

  TcampoCalculado = Class(TObject)
    name: string;
    tipo: TFieldType;
    size: integer;
  End;

function FieldTypeToInt(tipo: TFieldType): integer;
function IntToTFieldType(tipo: integer): TFieldType;

{ function FieldAttributeToInt(tipo: TFieldAttribute):Integer;
  function IntToFieldAttribute(tipo: integer):TFieldAttribute;
}
const
  Name_ = 0; // string
  DataType_ = 1; // TOleEnum
  Size_ = 2; // NativeInt
  Precision_ = 3; // byte
  Attributes_ = 4; // Integer
  NumericScale_ = 5; // byte

implementation

{ ClassAdoParse }

function ClassAdoParse.AdoDataSettoJson(const recordset: TAdoDataSet)
  : TJSONArray;
var
  // variantes : array of variant;
  obj: TJSONObject;
  pair: TJSONPAIR;
  // valor : TJSOnValue;
  i, j: integer;
  numero: TJSONNumber;
  valor, ocampo: string;
  arrayfielddef: TJSONArray;
  arrayfields: TJSONArray;
  deffields: TJSONArray;
  arrayrecords: TJSONArray;
  afieldvalues: TJSONArray;
  tipodelphi: TFieldType;
  // tipoado :DataTypeEnum;
  // tam:integer;

begin

  result := TJSONArray.Create;

  // o primeiro array será descrevendo os dados dos fields..
  // // para cada field um objeto com 5 um pares composto de
  arrayfields := TJSONArray.Create;
  for i := 0 to recordset.Fields.Count - 1 do
    begin
      deffields := TJSONArray.Create;
      deffields.Add(recordset.FieldDefs[i].name);
      deffields.Add(IntToStr(FieldTypeToInt(recordset.FieldDefs[i].DataType)));
      deffields.Add(IntToStr(recordset.Fields[i].size));
      deffields.Add(IntToStr(recordset.FieldDefs[i].Precision));
      // defFields.Add(IntToStr(FieldAttributeToInt(recordset.FieldDefs[i].Attributes)) );
      // defFields.Add(IntToStr(recordset.FieldDefs[i].) );
      arrayfields.AddElement(deffields);
    end;
  result.AddElement(arrayfields);

  arrayrecords := TJSONArray.Create;
  // tam := 0;
  // if not recordset.EOF then
  // begin
  recordset.First;
  while not recordset.EOF do
    begin
      afieldvalues := TJSONArray.Create;
      // tam := tam+1;

      for i := 0 to recordset.Fields.Count - 1 do
        begin
          try
            if recordset.Fields[i].DataType = ftDate then
            begin
                try
                valor := recordset.Fields[i].asString;
                except
                   valor := '30/12/1899';
                end;
                afieldvalues.Add(valor);
                continue;
            end;
            if (recordset.Fields[i].Value = null) then
                valor := ''
            else
                valor := recordset.Fields[i].Value;
          except
            if recordset.Fields[i].DataType = ftDate then
              valor := '30/12/1899';

          end;
          afieldvalues.Add(valor);
        end;
      // tam :=   afieldvalues.Size;
      arrayrecords.AddElement(afieldvalues);
      recordset.Next;
    end;
  // end;
  result.AddElement(arrayrecords);

end;

function ClassAdoParse.AdoDataSettoJsonPadrao(const recordset: TAdoDataSet)
  : TJSONArray;
var
  // variantes : array of variant;
  obj: TJSONObject;
  pair: TJSONPAIR;
  // valor : TJSOnValue;
  i, j: integer;
  numero: TJSONNumber;
  valor, ocampo: string;
  arrayfielddef: TJSONArray;
  arrayfields: TJSONArray;
  deffields: TJSONArray;
  arrayrecords: TJSONArray;
  afieldvalues: TJSONArray;
  tipodelphi: TFieldType;
  // tipoado :DataTypeEnum;
  // tam:integer;
  oFielddef: TFieldDef;
begin

  result := TJSONArray.Create;

  { arrayfields := TJSONArray.create;
    for i := 0 to recordset.Fields.Count - 1 do
    begin
    defFields := TJSONArray.Create;
    defFields.Add(recordset.FieldDefs[i].Name );
    defFields.Add( IntToStr(FieldTypeToInt(recordset.FieldDefs[i].DataType)) );
    defFields.Add(IntToStr(recordset.Fields[i].Size) );
    defFields.Add(IntToStr(recordset.FieldDefs[i].Precision) );
    //  defFields.Add(IntToStr(FieldAttributeToInt(recordset.FieldDefs[i].Attributes)) );
    //  defFields.Add(IntToStr(recordset.FieldDefs[i].) );
    arrayfields.AddElement(defFields);
    end;
    result.AddElement(arrayfields);
  }

  // arrayrecords := TJSONArray.Create;
  // tam := 0;
  // if not recordset.EOF then
  // begin
  recordset.First;
  while not recordset.EOF do
    begin
      afieldvalues := TJSONArray.Create;
      // tam := tam+1;
      for i := 0 to recordset.Fields.Count - 1 do
        begin
          try
            valor := recordset.recordset.Fields[i].Value;
          except
            if recordset.Fields[i].DataType = ftDate then
              valor := '30/12/1899';

          end;

          afieldvalues.Add(valor);
        end;
      // tam :=   afieldvalues.Size;
      arrayrecords.AddElement(afieldvalues);
      recordset.Next;
    end;
  // end;
  result.AddElement(arrayrecords);

end;

function ClassAdoParse.JSontoAdoDataSet(var adodataset: TAdoDataSet;
  arrayJSon: TJSONArray): TAdoDataSet;
var
  // Recordset : _REcordSet;
  obj: TJSONObject;
  pair: TJSONPAIR;
  arrayfields: TJSONArray;
  arrayrecords: TJSONArray;
  arrayfielddef: TJSONArray;
  fieldDef: TJSONArray;
  fieldvalues: TJSONArray;

  valor, campo: string;
  i, j, tam: integer;
  numero: TJSONNumber;
  ovalor, ocampo: string;
  odouble: double;
  oint: integer;
  oformat: TFormatSettings;
  datadefault: TDateTime;

  beforeinsert: TDataSetNotifyEvent;
  afterinsert: TDataSetNotifyEvent;
  beforeedit: TDataSetNotifyEvent;
  afteredit: TDataSetNotifyEvent;
  beforepost: TDataSetNotifyEvent;
  afterpost: TDataSetNotifyEvent;
  beforedelete: TDataSetNotifyEvent;
  afterdelete: TDataSetNotifyEvent;
  onnewrecord: TDataSetNotifyEvent;
  beforescroll: TDataSetNotifyEvent;
  afterscroll: TDataSetNotifyEvent;
  oncalcFields: TDataSetNotifyEvent;

  ListCalcFields: TStrings;
 // ListFields: TStrings;
 // ListFieldsNotify, ListFieldsDisplay: TStrings;
  oField: TField;

 // oclassfieldnotify: ClassNotifyField;
 // oclassdisplayfield: ClassDisplayField;
  // CalcFields : TList;
  objCampoCalculado: TcampoCalculado;
  oFielddef: TFieldDef;
  ret: boolean;
  z :integer;
  begin


  datadefault := strtodate('30/12/1899');

  arrayfields := TJSONArray(arrayJSon.Get(0));

  ListCalcFields := TStringList.Create;
 if (adodataset.FieldDefs <> nil) then
    begin
      for i := 0 to adodataset.FieldDefs.Count - 1 do
        begin
          ret := false;
          for j := 0 to arrayfields.size - 1 do
            begin
              arrayfielddef := TJSONArray(arrayfields.Get(j));
              if UPPERCASE(arrayfielddef.Get(Name_).Value)
                = UPPERCASE(adodataset.FieldDefs[i].DisplayName) then
                begin
                  ret := true;
                  break;
                end;
            end;
          if ret then
            continue;

         oFielddef := adodataset.FieldDefs[i];
         if (adodataset.Fields <> nil)  then
         begin
            try
            oField := adodataset.Fields.FindField(oFielddef.DisplayName);
            if (oField <> nil) then
               if oField.FieldKind = fkData then
                  continue
               else
                  continue;
            except
            end;
         end;
          objCampoCalculado := TcampoCalculado.Create;
          objCampoCalculado.name := oFielddef.DisplayName;
          objCampoCalculado.tipo := oFielddef.DataType;
          objCampoCalculado.size := oFielddef.size;
          ListCalcFields.AddObject(oFielddef.DisplayName, objCampoCalculado);
        end;
    end;


  if ListCalcFields.Count = 0 then
    begin
      if (adodataset.Fields <> nil) and (adodataset.Fields.Count > 0) then
        begin
          for i := 0 to adodataset.Fields.Count - 1 do
            begin
              oField := adodataset.Fields[i];
              if oField.FieldKind = fkCalculated then
                begin
                  objCampoCalculado := TcampoCalculado.Create;
                  objCampoCalculado.name := oField.DisplayName;
                  objCampoCalculado.tipo := oField.DataType;
                  objCampoCalculado.size := oField.size;
                  ListCalcFields.AddObject(oField.DisplayName,
                    objCampoCalculado);
                end;
            end;
        end
    end;


  adodataset.recordset := nil;
  // reserve as regras...
  if Assigned(adodataset.onnewrecord) then
    begin
      onnewrecord := adodataset.onnewrecord;
      adodataset.onnewrecord := nil;
    end;

  if Assigned(adodataset.beforeinsert) then
    begin
      beforeinsert := adodataset.beforeinsert;
      adodataset.beforeinsert := nil;
    end;
  if Assigned(adodataset.afterinsert) then
    begin
      afterinsert := adodataset.afterinsert;
      adodataset.afterinsert := nil;
    end;
  if Assigned(adodataset.beforeedit) then
    begin
      beforeedit := adodataset.beforeedit;
      adodataset.beforeedit := nil;
    end;
  if Assigned(adodataset.afteredit) then
    begin
      afteredit := adodataset.afteredit;
      adodataset.afteredit := nil;
    end;
  if Assigned(adodataset.beforedelete) then
    begin
      beforedelete := adodataset.beforedelete;
      adodataset.beforedelete := nil;
    end;
  if Assigned(adodataset.afterdelete) then
    begin
      afterdelete := adodataset.afterdelete;
      adodataset.afterdelete := nil;
    end;

  if Assigned(adodataset.beforepost) then
    begin
      beforepost := adodataset.beforepost;
      adodataset.beforepost := nil;
    end;
  if Assigned(adodataset.afterpost) then
    begin
      afterpost := adodataset.afterpost;
      adodataset.afterpost := nil;
    end;
  if Assigned(adodataset.beforescroll) then
    begin
      beforescroll := adodataset.beforescroll;
      adodataset.beforescroll := nil;
    end;
  if Assigned(adodataset.afterscroll) then
    begin
      afterscroll := adodataset.afterscroll;
      adodataset.afterscroll := nil;
    end;

  if Assigned(adodataset.oncalcFields) then
    begin
      oncalcFields := adodataset.oncalcFields;
      adodataset.oncalcFields := nil;
    end;

  // pega só os fields do campo pesquisado
  // adodataset.Fields.Clear;

  // CalcFields := TList.Create;
  adodataset.Fields.Clear;

  adodataset.FieldDefs.Clear;
  for i := 0 to arrayfields.size - 1 do
    begin
      arrayfielddef := TJSONArray(arrayfields.Get(i));
      adodataset.FieldDefs.Add(
          arrayfielddef.Get(Name_).Value,
          IntToTFieldType
            (StrToInt(arrayfielddef.Get(DataType_).Value)),
          StrToInt(arrayfielddef.Get(Size_).Value));

    end;
  if (ListCalcFields.Count > 0) then
    begin
      for i := 0 to ListCalcFields.Count - 1 do
        begin
          adodataset.FieldDefs.Add(
              TcampoCalculado(ListCalcFields.Objects[i]).name,
              TcampoCalculado(ListCalcFields.Objects[i]).tipo,
              TcampoCalculado(ListCalcFields.Objects[i]).size);
        end;
    end;

  adodataset.CreateDataSet;

  arrayrecords := TJSONArray(arrayJSon.Get(1));

  for i := 0 to arrayrecords.size - 1 do
    begin
      // Recordset.AddNew(EmptyParam, EmptyParam);
      if (i=27) then
          z := 27;
      adodataset.Append;
      fieldvalues := TJSONArray(arrayrecords.Get(i));
      // tam :=   fieldvalues.Size;

      for j := 0 to fieldvalues.size - 1 do
        begin
          arrayfielddef := TJSONArray(arrayfields.Get(j));
          valor := fieldvalues.Get(j).Value;
          if (trim(valor) = '') then
            continue;

          campo := arrayfielddef.Get(Name_).Value;
          //oField.Size
          //ofield.DataType
          oField := adodataset.Fields.FindField(campo);
          if (oField = nil) then
            continue;
          if (oField.FieldKind <> fkData) then
            continue;

          case oField.DataType of
            ftstring, ftFixedChar:
            begin
              if (Uppercase(valor) = 'NULL') then
                  valor := '';
              oField.Value := valor;
            end;
            ftDate, ftDateTime:
            begin
//               if (Uppercase(valor) = 'NULL') then
  //                valor := '';


               if (valor.Contains('-')) then
               begin
                     valor :=valor.Substring(8,2)+'/'+ valor.Substring(5,2)+'/'+ valor.Substring(0,4);
                    if (valor.Substring(6,4) < '1000') then
                         valor := 'null';
               end;
                 try
                 oField.AsDateTime := StrToDateDef(valor, datadefault);
                 except                  //'30/12/1899'
                    oField.AsDateTime := StrToDateDef('30/12/1899', datadefault);
                 end;
            end;
            ftInteger, ftSmallInt,ftShortInt:
            begin
                if (Uppercase(valor) = 'NULL') then
                   valor := '0';
                oField.AsInteger := StrToInt64(valor);
            end;
            ftLargeInt:
            begin
                if (Uppercase(valor) = 'NULL') then
                   valor := '0';
                oField.AsLargeInt := StrToInt64(valor);
            end;

            ftBoolean:
            begin
              if (Uppercase(valor) = 'NULL') then
                 valor:='false';
              if (valor = 'false') then
                oField.AsBoolean := false
              else
                oField.AsBoolean := true;
            end;
            ftFloat, ftCurrency, ftBCD, ftFMTBCD:
            begin
              if (Uppercase(valor) = 'NULL') then
                   valor := '0';

               oField.AsFloat := StrtoFloat(valor);
            end;
          end;
        end;
      try
      adodataset.Post;
      Except
        z := i;
      end;
    end;
  adodataset.First;
  if Assigned(onnewrecord) then
    adodataset.onnewrecord := onnewrecord;
  if Assigned(beforeinsert) then
    adodataset.beforeinsert := beforeinsert;
  if Assigned(afterinsert) then
    adodataset.afterinsert := afterinsert;
  if Assigned(beforeedit) then
    adodataset.beforeedit := beforeedit;
  if Assigned(afteredit) then
    adodataset.afteredit := afteredit;
  if Assigned(beforedelete) then
    adodataset.beforedelete := beforedelete;
  if Assigned(afterdelete) then
    adodataset.afterdelete := afterdelete;
  if Assigned(beforepost) then
    adodataset.beforepost := beforepost;
  if Assigned(afterpost) then
    adodataset.afterpost := afterpost;
  if Assigned(beforescroll) then
    adodataset.beforescroll := beforescroll;
  if Assigned(afterscroll) then
    adodataset.afterscroll := afterscroll;
  if Assigned(oncalcFields) then
    adodataset.oncalcFields := oncalcFields;

  result := adodataset;
end;

function FieldTypeToInt(tipo: TFieldType): integer;
begin
  case tipo of
    ftUnknown:
      result := 0;
    ftstring:
      result := 1;
    ftSmallInt:
      result := 2;
    ftInteger:
      result := 3;
    ftWord:
      result := 4; // 0..4
    ftBoolean:
      result := 5;
    ftFloat:
      result := 6;
    ftCurrency:
      result := 7;
    ftBCD:
      result := 8;
    ftDate:
      result := 9;
    ftTime:
      result := 10;
    ftDateTime:
      result := 11; // 5..11
    ftBytes:
      result := 12;
    ftVarBytes:
      result := 13;
    ftAutoInc:
      result := 14;
    ftBlob:
      result := 15;
    ftMemo:
      result := 16;
    ftGraphic:
      result := 17;
    ftFmtMemo:
      result := 18; // 12..18
    ftParadoxOle:
      result := 19;
    ftDBaseOle:
      result := 20;
    ftTypedBinary:
      result := 21;
    ftCursor:
      result := 22;
    ftFixedChar:
      result := 23;
    ftWideString:
      result := 24; // 19..24
    ftLargeint:
      result := 25;
    ftADT:
      result := 26;
    ftArray:
      result := 27;
    ftReference:
      result := 28;
    ftDataSet:
      result := 29;
    ftOraBlob:
      result := 30;
    ftOraClob:
      result := 31; // 25..31
    ftVariant:
      result := 32;
    ftInterface:
      result := 33;
    ftIDispatch:
      result := 34;
    ftGuid:
      result := 35;
    ftTimeStamp:
      result := 36;
    ftFMTBCD:
      result := 37; // 32..37
    ftFixedWideChar:
      result := 38;
    ftWideMemo:
      result := 39;
    ftOraTimeStamp:
      result := 40;
    ftOraInterval:
      result := 41; // 38..41
    ftLongWord:
      result := 42;
    ftShortint:
      result := 43;
    ftByte:
      result := 44;
    ftExtended:
      result := 45;
    ftConnection:
      result := 46;
    ftParams:
      result := 47;
    ftStream:
      result := 48; // 42..48
    ftTimeStampOffset:
      result := 49;
    ftObject:
      result := 50;
    ftSingle:
      result := 51;
  end;

end;

function IntToTFieldType(tipo: integer): TFieldType;
begin
  case tipo of
    0:
      result := ftUnknown;
    1:
      result := ftstring;
    2:
      result := ftSmallInt;
    3:
      result := ftInteger;
    4:
      result := ftWord; // 0..4
    5:
      result := ftBoolean;
    6:
      result := ftFloat;
    7:
      result := ftCurrency; // : result := 7;
    8:
      result := ftBCD;
    9:
      result := ftDate;
    10:
      result := ftTime; //
    11:
      result := ftDateTime; // 5..11
    12:
      result := ftBytes;
    13:
      result := ftVarBytes;
    14:
      result := ftAutoInc;
    15:
      result := ftBlob; //
    16:
      result := ftMemo; //
    17:
      result := ftGraphic; //
    18:
      result := ftFmtMemo;
    /// / 12..18
    19:
      result := ftParadoxOle;
    20:
      result := ftDBaseOle;
    21:
      result := ftTypedBinary;
    22:
      result := ftCursor;
    23:
      result := ftFixedChar;
    24:
      result := ftWideString; // 19..24
    25:
      result := ftLargeint; //
    26:
      result := ftADT;
    27:
      result := ftArray; //
    28:
      result := ftReference;
    29:
      result := ftDataSet;
    30:
      result := ftOraBlob;
    31:
      result := ftOraClob; // 25..31}
    32:
      result := ftVariant; // : result := 32;
    33:
      result := ftInterface;
    34:
      result := ftIDispatch;
    35:
      result := ftGuid;
    36:
      result := ftTimeStamp;
    37:
      result := ftFMTBCD; // 32..37
    38:
      result := ftFixedWideChar;
    39:
      result := ftWideMemo;
    40:
      result := ftOraTimeStamp;
    41:
      result := ftOraInterval; // 38..41
    42:
      result := ftLongWord;
    43:
      result := ftShortint; //
    44:
      result := ftByte; //
    45:
      result := ftExtended;
    46:
      result := ftConnection;
    47:
      result := ftParams;
    48:
      result := ftStream; // 42..48
    49:
      result := ftTimeStampOffset;
    50:
      result := ftObject;
    51:
      result := ftSingle;

  end;
end;

function FieldAttributeToInt(tipo: TFieldAttribute): integer;
begin
  case tipo of
    faHiddenCol:
      result := 0;
    faReadonly:
      result := 1;
    faRequired:
      result := 2;
    faLink:
      result := 3;
    faUnNamed:
      result := 4;
    faFixed:
      result := 5;
  end;
end;

function IntToFieldAttribute(tipo: integer): TFieldAttribute;
begin
  case tipo of
    0:
      result := faHiddenCol;
    1:
      result := faReadonly;
    2:
      result := faRequired;
    3:
      result := faLink;
    4:
      result := faUnNamed;
    5:
      result := faFixed;
  end;
end;

end.

