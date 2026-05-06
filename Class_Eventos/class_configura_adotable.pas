unit class_configura_adotable;

interface

uses Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  mask, DB, DBCtrls, STdCtrls, AdoDb,
  funcoes_server, funcoes_conversao, system.UITypes, funcoes_prev,eventos_SetGet_Text;

type

ClassNotifyField = Class(TObject)
    public
      mudou : boolean;
      name: string;
      onchange: TFieldNotifyEvent;
      onsetText: TFieldSetTextEvent;
      ongetText: TFieldGetTextEvent;
      onValidate: TFieldNotifyEvent;
      constructor create();

  End;


Tconfigura_adoTable = class(Tobject)
private

  ListaCampos : TList;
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

  onchange: TFieldNotifyEvent;
  onsetText: TFieldSetTextEvent;
  ongetText: TFieldGetTextEvent;
  onValidate: TFieldNotifyEvent;

  tfilter,tsort: string;
  filtered : boolean;
  bMark :TBytes;

  controlsdisabled : boolean;
  nometabela:string;


public
   constructor Create();
   destructor Destroy; override;
   procedure PegTable(adoDataset:TAdoDataSet;onometabela:string);
   procedure DevolveTable(adoDAtaSet:TAdoDAtaSet;onometabela:string);
end;






implementation

{ Tconfigura_adoTable }

constructor Tconfigura_adoTable.Create;
begin
//
ListaCampos := TList.Create;

end;

destructor Tconfigura_adoTable.Destroy;
begin

  inherited;
end;

procedure Tconfigura_adoTable.DevolveTable(adoDAtaSet: TAdoDAtaSet;onometabela:string);
var
i : integer;
oField : TField;
oClassNotifyField:ClassNotifyField;
begin

  if Uppercase(nometabela) <> Uppercase(onometabela) then
     exit;
  if filtered then
  begin
     adodataset.Filter := tfilter;
     adodataset.Filtered := true;
  end
  else
  begin
     adodataset.Filter := '';
     adodataset.Filtered := false;
  end;
  adodataset.sort := tsort;
  try
     adodataset.GotoBookmark(bMark);
  except
  end;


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

  for i := 0 to listaCampos.Count - 1 do
  begin
      oClassNotifyField  := ClassNotifyField(listaCampos[i]);
     ofield := adodataset.Fields.FindField(oclassNotifyField.name);
     if (ofield <> nil) then
     begin
       ofield.onchange := oClassNotifyField.onchange;
      ofield.onsettext:= oClassNotifyField.onsetText;
      ofield.ongettext:= oClassNotifyField.ongetText;
      ofield.onvalidate:= oClassNotifyField.onValidate;
     end;
  end;

 if not controlsdisabled then
    adodataset.EnableControls;


end;

procedure Tconfigura_adoTable.PegTable(adoDataset: TAdoDataSet;onometabela:string);
var
i : integer;
oClassNotifyField:ClassNotifyField;
begin
  nometabela := onometabela;
 controlsdisabled := adodataset.ControlsDisabled;
 if not controlsdisabled then
    adodataset.DisableControls;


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
  for i := 0 to adodataset.Fields.Count - 1 do
  begin
      oClassNotifyField :=ClassNotifyField.Create;
      oClassNotifyField.name := adodataset.Fields[i].DisplayName;
      oClassNotifyField.onchange := adodataset.Fields[i].OnChange;
      oClassNotifyField.onsetText := adodataset.Fields[i].OnSetText;
      oClassNotifyField.ongetText := adodataset.Fields[i].ongetText;
      oClassNotifyField.onValidate := adodataset.Fields[i].OnValidate;
      with oClassNotifyField do
      begin
        if (Assigned(onchange) or Assigned(onSetText) or Assigned(onGetText) or
              Assigned(onValidate)) then
           mudou := true;
      end;
      if oClassNotifyField.mudou then
      begin
         adodataset.Fields[i].OnChange := nil;
         adodataset.Fields[i].OnSetText := nil;
         adodataset.Fields[i].OnGetText := nil;
         adodataset.Fields[i].OnValidate := nil;
         ListaCampos.Add(oClassNotifyField);
      end;
  end;

  filtered := adodataset.Filtered;
  tfilter := adodataset.Filter;
  tsort := adodataset.Sort;
  bMark := adodataset.GetBookmark;


end;




{ ClassNotifyField }

constructor ClassNotifyField.create;
begin
mudou := false;
onchange := nil;
onsetText := nil;
ongetText := nil;
onValidate := nil;
name:='';

end;

end.
