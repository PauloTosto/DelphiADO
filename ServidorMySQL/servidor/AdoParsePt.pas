unit AdoParsePt;
interface
uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Data.DB,
   Data.Win.AdoDB,
  Winapi.ADOInt, DBXJSON;

type
  ClassAdoParse = Class(TObject)
     public function JSontoAdoDataSet(var adodataset:TAdoDataSet;arrayJSon:TJSONArray):TAdoDataSet;
     public function AdoDataSettoJson(const recordset:TAdoDataSet):TJSONArray;

  End;

function FieldTypeToInt(tipo: TFieldType):Integer;
function IntToTFieldType(tipo: integer ):TFieldType;
{function FieldAttributeToInt(tipo: TFieldAttribute):Integer;
function IntToFieldAttribute(tipo: integer):TFieldAttribute;
 }
const Name_ = 0;  // string
      DataType_ = 1; // TOleEnum
      Size_ = 2; //NativeInt
      Precision_ = 3; // byte
      Attributes_ = 4; //Integer
      NumericScale_ = 5; //byte



implementation

{ ClassAdoParse }



function ClassAdoParse.AdoDataSettoJson(const recordset:TAdoDAtaSet):TJSONArray;
var
//variantes : array of variant;
obj : TJSONObject;
pair : TJSONPAIR;
//valor : TJSOnValue;
i,j :integer;
numero : TJSONNumber;
valor,ocampo :string;
arrayfielddef : TJSONArray;
arrayfields : TJSONArray;
deffields : TJSONArray;
arrayrecords : TJSONArray;
afieldvalues : TJSONArray;
tipodelphi :      TFieldType;
//tipoado :DataTypeEnum;
//tam:integer;

begin

result := TJSONArray.Create;

// o primeiro array será descrevendo os dados dos fields..
//      // para cada field um objeto com 5 um pares composto de
arrayfields := TJSONArray.create;
for i := 0 to recordset.Fields.Count - 1 do
begin
     defFields := TJSONArray.Create;
     defFields.Add(recordset.FieldDefs[i].Name );
     defFields.Add( IntToStr(FieldTypeToInt(recordset.FieldDefs[i].DataType)) );
     defFields.Add(IntToStr(recordset.Fields[i].Size) );
     defFields.Add(IntToStr(recordset.FieldDefs[i].Precision) );
   //  defFields.Add(IntToStr(FieldAttributeToInt(recordset.FieldDefs[i].Attributes)) );
   //  defFields.Add(IntToStr(recordset.FieldDefs[i].) );



  //   defFields.Add(recordset.Fields[i] );
  //   defFields.Add(recordset.Fields[i].Precision );
    // defFields.Add( ADOTypeToFieldType(recordset.Fields[i].Type_,recordset.Fields[i].Precision,
     //         recordset.Fields[i].NumericScale));
     arrayfields.AddElement(defFields);
end;
result.AddElement(arrayfields);


arrayrecords := TJSONArray.Create;
//tam := 0;
recordset.First;
while not recordset.EOF do
begin
  afieldvalues := TJSONArray.Create;
 // tam := tam+1;
  for i := 0 to recordset.Fields.Count - 1 do
  begin
     try
       valor := recordset.Recordset.Fields[i].Value;
     except
       if recordset.Fields[i].DataType = ftDate then
           valor :='30/12/1899';

     end;

      afieldvalues.Add(valor);
  end;
 // tam :=   afieldvalues.Size;
  arrayrecords.AddElement(afieldvalues);
  recordset.Next;
end;
result.AddElement(arrayrecords);


end;



function ClassAdoParse.JSontoAdoDataSet(var adodataset:TAdoDataSet; arrayJSon:TJSONArray):TAdoDataSet;
var
//Recordset : _REcordSet;
obj : TJSONObject;
pair : TJSONPAIR;
arrayfields : TJSONArray;
arrayrecords : TJSONArray;
arrayfieldDef : TJSONArray;
fieldDef : TJSONArray;
fieldvalues : TJSONArray;

valor,campo : string;
i,j,tam :integer;
numero : TJSONNumber;
ovalor,ocampo :string;
odouble : double;
oint : integer;
oformat :TFormatSettings;
datadefault : TDateTime;

beforeinsert :TDataSetNotifyEvent;
afterinsert :TDataSetNotifyEvent;
beforeedit :TDataSetNotifyEvent;
afteredit :TDataSetNotifyEvent;
beforepost :TDataSetNotifyEvent;
afterpost :TDataSetNotifyEvent;
beforedelete :TDataSetNotifyEvent;
afterdelete :TDataSetNotifyEvent;
onnewrecord :TDataSetNotifyEvent;
beforescroll :TDataSetNotifyEvent;
afterscroll :TDataSetNotifyEvent;
ListFields : TStrings;
begin


   //  recordset := CoRecordSet.Create;
   //  recordset.CURSORLOCATION := ADUSECLIENT;
    // recordset.OPEN(EmptyParam,EmptyParam,ADOPENSTATIC, ADLOCKBATCHOPTIMISTIC,0);

     datadefault := strtodate('30/12/1899');
     arrayfields := TJSonArray(arrayJSon.Get(0));


     if (AdoDAtaSet.Active = true) then
         AdoDAtaSet.Active := false;
     AdoDataSet.Recordset := nil;
     // reserve as regras...
     if Assigned(AdoDataSet.OnNewRecord) then
     begin
         onNewRecord := AdoDataSet.OnNewRecord;
         AdoDataSet.OnNewRecord := nil;
     end;

     if Assigned(AdoDataSet.BeforeInsert) then
     begin
         BeforeInsert := AdoDataSet.BeforeInsert;
         AdoDataSet.BeforeInsert := nil;
     end;
     if Assigned(AdoDataSet.AfterInsert) then
     begin
         afterInsert := AdoDataSet.afterInsert;
         AdoDataSet.afterInsert := nil;
     end;
     if Assigned(AdoDataSet.BeforeEdit) then
     begin
         BeforeEdit := AdoDataSet.BeforeEdit;
         AdoDataSet.BeforeEdit := nil;
     end;
     if Assigned(AdoDataSet.AfterEdit) then
     begin
         afterEdit := AdoDataSet.afterEdit;
         AdoDataSet.afterEdit := nil;
     end;
     if Assigned(AdoDataSet.BeforeDelete) then
     begin
         BeforeDelete := AdoDataSet.BeforeDelete;
         AdoDataSet.BeforeDelete := nil;
     end;
     if Assigned(AdoDataSet.AfterDelete) then
     begin
         afterDelete := AdoDataSet.afterDelete;
         AdoDataSet.afterDelete := nil;
     end;

     if Assigned(AdoDataSet.BeforePost) then
     begin
         BeforePost := AdoDataSet.BeforePost;
         AdoDataSet.BeforePost := nil;
     end;
     if Assigned(AdoDataSet.AfterPost) then
     begin
         afterPost := AdoDataSet.afterPost;
         AdoDataSet.afterPost := nil;
     end;
   if Assigned(AdoDataSet.Beforescroll) then
     begin
         Beforescroll := AdoDataSet.Beforescroll;
         AdoDataSet.Beforescroll := nil;
     end;
     if Assigned(AdoDataSet.Afterscroll) then
     begin
         afterscroll := AdoDataSet.afterscroll;
         AdoDataSet.afterscroll := nil;
     end;
      ListFields := TStringList.Create;
      AdoDataSet.FieldDefs.GetItemNames(ListFields);

    // if AdoDataSet.
     for i := 0 to arrayfields.Size - 1 do
     begin
         arrayfieldDef := TJSONArray( arrayfields.Get(i));
         if (ListFields.IndexOf(arrayfieldDef.Get(NAME_).Value) > -1)  then continue;
         with AdoDataSet.FieldDefs.AddFieldDef do
         begin
              Name := arrayfieldDef.Get(NAME_).Value;
              DataType := IntToTFieldType(StrToInt(arrayfieldDef.Get(DATATYPE_).Value));
              Size :=  StrtoInt(arrayfieldDef.Get(SIZE_).Value);
              Precision :=  StrtoInt(arrayfieldDef.Get(Precision_).Value);
           //   Attributes := IntToTFieldAttribute(StrtoInt(arrayfieldDef.Get(Attributes_).Value));
         end;
     end;
     AdoDataSet.CreateDataSet;


     arrayrecords:= TJSonArray(arrayJSon.Get(1));

     for i := 0 to arrayrecords.Size-1 do
     begin
        //Recordset.AddNew(EmptyParam, EmptyParam);
         AdoDataSet.Append;
        fieldvalues :=  TJSONArray(arrayrecords.Get(i));
        tam :=   fieldvalues.Size;

        for j := 0 to fieldvalues.Size - 1 do
        begin
           arrayfieldDef := TJSONArray( arrayfields.Get(j));
           valor := fieldvalues.Get(j).Value;
           if (valor = '') then continue;
           campo := arrayfieldDef.Get(NAME_).Value;

           case  AdoDataSet.Fields[j].DataType of
              ftstring,ftFixedChar:
                AdoDataSet.Fields[j].Value := valor;
              ftDate,ftDateTime:
                 AdoDataSet.Fields[j].AsDateTime := StrToDateDef(valor,datadefault);//StrToDate(fieldvalues.Get(j).Value);

              ftInteger,ftSmallInt:
                  AdoDataSet.Fields[j].AsInteger := strtoInt(valor);
              ftBoolean :
                    AdoDataSet.Fields[j].AsBoolean := StrToBool(valor);
              ftFloat, ftCurrency, ftBCD, ftFMTBCD:
                 AdoDataSet.Fields[j].AsFloat := StrtoFloat(valor);
            end;
        end;
        AdoDataSet.Post;
      end;

      if Assigned(OnNewRecord) then
         AdoDataSet.OnNewRecord := OnNewRecord;
     if Assigned(BeforeInsert) then
         AdoDataSet.BeforeInsert := BeforeInsert;
     if Assigned(AfterInsert) then
         AdoDataSet.afterInsert := afterInsert;
     if Assigned(BeforeEdit) then
         AdoDataSet.BeforeEdit := BeforeEdit;
     if Assigned(AfterEdit) then
         AdoDataSet.afterEdit := AfterEdit;
     if Assigned(BeforeDelete) then
         AdoDataSet.BeforeDelete := BeforeDelete;
     if Assigned(AfterDelete) then
         AdoDataSet.afterDelete := afterDelete;
     if Assigned(BeforePost) then
         AdoDataSet.BeforePost := BeforePost;
     if Assigned(AfterPost) then
         AdoDataSet.afterPost := afterPost;
     if Assigned(Beforescroll) then
          AdoDataSet.Beforescroll := Beforescroll;
     if Assigned(Afterscroll) then
         AdoDataSet.afterscroll := afterscroll;

      result := AdoDataSet;
end;


function FieldTypeToInt(tipo: TFieldType):Integer;
begin
  case tipo of
     ftUnknown: result := 0;
     ftString: result := 1;
     ftSmallint: result := 2;
     ftInteger: result := 3;
     ftWord: result := 4;    // 0..4
    ftBoolean: result := 5;
    ftFloat: result := 6;
    ftCurrency: result := 7;
    ftBCD: result := 8;
    ftDate: result := 9;
    ftTime: result := 10;
    ftDateTime: result := 11;// 5..11
    ftBytes: result := 12;
    ftVarBytes: result := 13;
    ftAutoInc: result := 14;
    ftBlob: result := 15;
    ftMemo: result := 16;
    ftGraphic: result := 17;
    ftFmtMemo: result := 18;// 12..18
    ftParadoxOle: result := 19;
    ftDBaseOle: result := 20;
    ftTypedBinary: result := 21;
    ftCursor: result := 22;
    ftFixedChar: result := 23;
    ftWideString: result := 24;// 19..24
    ftLargeint: result := 25;
    ftADT: result := 26;
    ftArray: result := 27;
    ftReference: result := 28;
    ftDataSet: result := 29;
    ftOraBlob: result := 30;
    ftOraClob: result := 31;// 25..31
    ftVariant: result := 32;
    ftInterface: result := 33;
    ftIDispatch: result := 34;
    ftGuid: result := 35;
    ftTimeStamp: result := 36;
    ftFMTBcd: result := 37;// 32..37
    ftFixedWideChar: result := 38;
    ftWideMemo: result := 39;
    ftOraTimeStamp: result := 40;
    ftOraInterval: result := 41;// 38..41
    ftLongWord: result := 42;
    ftShortint: result := 43;
    ftByte: result := 44;
    ftExtended: result := 45;
    ftConnection: result := 46;
    ftParams: result := 47;
    ftStream: result := 48;//42..48
    ftTimeStampOffset: result := 49;
    ftObject:result :=50;
    ftSingle:result :=51;
  end;

end;

function IntToTFieldType(tipo: integer ):TFieldType;
begin
  case tipo of
     0: result := ftUnknown;
     1 :  result := ftString;
     2 : result := ftSmallint;
     3 : result := ftInteger;
     4 : result := ftWord;    // 0..4
     5 : result :=ftBoolean;
     6 : result := ftFloat;
     7 : result := ftCurrency;//: result := 7;
     8 : result := ftBCD;
     9: result := ftDate;
    10: result := ftTime;//
    11 : result := ftDateTime;// 5..11
    12 : result := ftBytes;
    13 :  result := ftVarBytes;
    14 : result := ftAutoInc;
    15 : result := ftBlob;//
    16 : result := ftMemo;//
    17 : result := ftGraphic;//
    18 : result := ftFmtMemo;//// 12..18
    19 : result := ftParadoxOle;
    20 : result := ftDBaseOle;
    21 : result := ftTypedBinary;
    22 : result := ftCursor;
    23 : result := ftFixedChar;
    24 : result := ftWideString;// 19..24
    25 : result :=ftLargeint;//
    26 : result := ftADT;
    27 : result := ftArray;//
    28 : result :=  ftReference;
    29 : result := ftDataSet;
    30 : result := ftOraBlob;
    31 : result := ftOraClob;// 25..31}
    32 : result := ftVariant;//: result := 32;
    33 : result :=  ftInterface;
    34 : result :=  ftIDispatch;
    35 : result := ftGuid;
    36 : result := ftTimeStamp;
    37 : result := ftFMTBcd;// 32..37
    38 : result := ftFixedWideChar;
    39 : result :=  ftWideMemo;
    40 : result := ftOraTimeStamp;
    41 : result :=  ftOraInterval;// 38..41
    42 : result := ftLongWord;
    43 : result := ftShortint;//
    44 : result := ftByte;//
    45 : result :=  ftExtended;
    46 : result := ftConnection;
    47 : result := ftParams;
    48 : result := ftStream;//42..48
    49 : result := ftTimeStampOffset;
    50 : result := ftObject;
    51 : result :=ftSingle;

  end;
end;

function FieldAttributeToInt(tipo: TFieldAttribute):Integer;
begin
  case tipo of
     faHiddenCol : result := 0;
     faReadonly : result:=1;
     faRequired: result:=2;
     faLink : result:=3;
     faUnNamed : result:=4;
     faFixed : result:=5;
  end;
end;
function IntToFieldAttribute(tipo: integer):TFieldAttribute;
begin
  case tipo of
     0 : result :=faHiddenCol;
     1 : result :=faReadonly;
     2: result :=faRequired;
     3: result :=faLink;
     4: result :=faUnNamed;
     5: result :=faFixed;
  end;
end;

end.
{
function FieldTypeToADOType(const FieldType: TFieldType): DataTypeEnum;
begin
  case FieldType of
    ftUnknown: Result := adEmpty;
    ftString: Result := adVarChar;
   ftWideString: Result := adVarWChar;
    ftSmallint: Result := adSmallint;
    ftInteger, ftAutoInc: Result := adInteger;
    ftWord: Result := adUnsignedSmallInt;
    ftBoolean: Result := adBoolean;
    ftFloat: Result := adDouble;
    ftCurrency, ftBCD, ftFMTBCD: Result := adCurrency;
    ftDate: Result := adDBDate;
    ftTime: Result := adDBTime;
    ftDateTime: Result := adDBTimeStamp;
    ftBytes: Result := adBinary;
    ftVarBytes: Result := adVarBinary;
    ftMemo: Result := adLongVarChar;
    ftWideMemo: Result := adLongVarWChar;
    ftBlob, ftGraphic..ftTypedBinary: Result := adLongVarBinary;
    ftFixedChar: Result := adChar;
    ftFixedWideChar: Result := adWChar;
    ftLargeint: Result := adBigInt;
    ftVariant: Result := adVariant;
    ftInterface: Result := adIUnknown;
    ftIDispatch: Result := adIDispatch;
    ftGuid: Result := adGUID;
  else
   // DatabaseErrorFmt(SNoMatchingADOType, [FieldTypeNames[FieldType]]);
    Result := adEmpty;
  end;
end;

function ADOTypeToFieldType(const ADOType: DataTypeEnum;
  Precision, Scale: Integer; EnableBCD: Boolean = True): TFieldType;
begin
  case ADOType of
    adEmpty: Result := ftUnknown;
    adTinyInt, adSmallInt: Result := ftSmallint;
    adError, adInteger, adUnsignedInt: Result := ftInteger;
    adBigInt, adUnsignedBigInt: Result := ftLargeInt;
    adUnsignedTinyInt, adUnsignedSmallInt: Result := ftWord;
    adSingle, adDouble: Result := ftFloat;
    adCurrency: Result := ftBCD;
    adBoolean: Result := ftBoolean;
    adDBDate: Result := ftDate;
    adDBTime: Result := ftTime;
    adDate, adDBTimeStamp, adFileTime, adDBFileTime: Result := ftDateTime;
    adChar: Result := ftFixedChar;
    adVarChar: Result := ftString;
    adWChar: Result := ftFixedWideChar;
    adBSTR, adVarWChar: Result := ftWideString;
    adLongVarChar: Result := ftMemo;
    adLongVarWChar: Result := ftWideMemo;
    adLongVarBinary: Result := ftBlob;
    adBinary: Result := ftBytes;
    adVarBinary: Result := ftVarBytes;
    adChapter: Result := ftDataSet;
    adPropVariant, adVariant: Result := ftVariant;
    adIUnknown: Result := ftInterface;
    adIDispatch: Result := ftIDispatch;
    adGUID: Result := ftGUID;
    adDecimal, adNumeric, adVarNumeric:
      if EnableBCD then
      begin
        // Use TFMTBcd for precision and numeric scale values that are out of
        // the range of what is supported by TBCDField and the Currency type.
        if (Scale > 4) or (Precision > 19) then
          Result := ftFMTBcd else
          Result := ftBcd;
      end
      else
      begin
        Result := ftFloat;
       // if (Precision = 0) then
         //   Result := ftInteger;
      end;

  else
    Result := ftUnknown;
  end;
end;

}
{
    {
      adFldUnspecified = $FFFFFFFF;
  //$EXTERNALSYM adFldUnspecified//
  adFldMayDefer = $00000002;
  {$EXTERNALSYM adFldMayDefer
  adFldUpdatable = $00000004;
  {$EXTERNALSYM adFldUpdatable
  adFldUnknownUpdatable = $00000008;
  {$EXTERNALSYM adFldUnknownUpdatable
  adFldFixed = $00000010;
  {$EXTERNALSYM adFldFixed
  adFldIsNullable = $00000020;
  }

      //* add 3 fields





{

procedure TJSONParser.DoProcess(val: TJSONValue; aTokenProc: TJSONTokenProc);
var i: integer;
begin
  if val is TJSONNumber then
    aTokenProc(jsNumber, TJSONNumber(val).Value)

  else if val is TJSONString then
    aTokenProc(jsString, TJSONString(val).Value)

  else if val is TJSONTrue then
    aTokenProc(jsTrue, 'true')

  else if val is TJSONFalse then
    aTokenProc(jsFalse, 'false')

  else if val is TJSONNull then
    aTokenProc(jsNull, 'null')

  else if val is TJSONArray then
  begin
    aTokenProc(jsArrayStart, '');
    with val as TJSONArray do
      for i := 0 to Size - 1 do
        DoProcess(Get(i), aTokenProc);
    aTokenProc(jsArrayEnd, '');
  end

  else if val is TJSONObject then
  begin
    aTokenProc(jsObjectStart, '');
    with val as TJSONObject do
     for i := 0 to Size - 1 do
       begin
         aTokenProc(jsPairStart, Get(i).JsonString.ToString);
         DoProcess(Get(i).JsonValue, aTokenProc);
         aTokenProc(jsPairEnd, '');
       end;
    aTokenProc(jsObjectEnd, '');
  end

  else
    raise EUnknownJsonValueDescendant.Create;
end;


}


