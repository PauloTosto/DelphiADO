unit ftransf_sqlite;

interface

uses
  Winapi.Windows,  System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, System.Rtti, System.Bindings.Outputs,
  Data.Bind.EngExt,  Data.Bind.Components,
  Data.Bind.DBScope, Vcl.StdCtrls, Data.DB, Data.Win.ADODB,
  Vcl.Grids, Vcl.DBGrids, FireDAC.Stan.Intf, FireDAC.Stan.Option,
  FireDAC.Stan.Error, FireDAC.UI.Intf, FireDAC.Phys.Intf, FireDAC.Stan.Def,
  FireDAC.Stan.Pool, FireDAC.Stan.Async, FireDAC.Phys, FireDAC.Comp.Client,
  FireDAC.Phys.SQLite, FireDAC.Stan.ExprFuncs, FireDAC.Phys.SQLiteWrapper,
  FireDAC.Stan.Param, FireDAC.DatS, FireDAC.DApt.Intf, FireDAC.DApt,
  FireDAC.Comp.DataSet, FireDAC.Comp.UI,funcoes_server, FireDAC.VCLUI.Wait,
  Vcl.Bind.DBEngExt, Vcl.Bind.Editors, Vcl.ComCtrls, Vcl.ExtCtrls;

type
  TFrmTransfSqlite = class(TForm)
    Button1: TButton;
    FDConnection1: TFDConnection;
    FDQuery1: TFDQuery;
    FDGUIxWaitCursor1: TFDGUIxWaitCursor;
    FDTable1: TFDTable;
    FDSQLiteValidate1: TFDSQLiteValidate;
    FDPhysSQLiteDriverLink1: TFDPhysSQLiteDriverLink;
    ListView1: TListView;
    BindSourceDB1: TBindSourceDB;
    BindingsList1: TBindingsList;
    LinkFillControlToField1: TLinkFillControlToField;
    Button2: TButton;
    Image1: TImage;
    Button3: TButton;
    ADODataSet_Paradox: TADODataSet;
    ADOConnection_Paradox: TADOConnection;
    procedure Button1Click(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure Button2Click(Sender: TObject);
    procedure Button3Click(Sender: TObject);
  private
    { Private declarations }
    function Pf4bit():TbitMap;
  public
    { Public declarations }
  end;

var
  FrmTransfSqlite: TFrmTransfSqlite;

implementation
uses u_dmadofinan;

{$R *.dfm}

procedure TFrmTransfSqlite.Button1Click(Sender: TObject);
var
  adoVaried: TADODataSet;
//  FDSQLiteValidate1:TFDSQLiteValidate;
MemStream : TMemoryStream;
BitMap : TBitMap;
begin

     BitMap :=    Pf4bit;
    MemStream := TMemoryStream.Create;

  try
    BitMap.SaveToStream(MemStream);
    MemStream.Seek(0, 0);


     FDConnection1.Connected := true;
// try


  // FDSQLiteValidate1:=TFDSQLiteValidate.Create(nil);
  FDSQLiteValidate1.Database := 'C:\sqlite_meudatabase\sqlite_plantio.sdb';
  FDSQLiteValidate1.Sweep;
  //FDSQLiteValidate1.Destroy;

  adoVaried := TADODataSet.Create(self);
  adoVaried := DevolveQuery('Select * from VARIED ', dmadofinan.PATH_TRABALHO,
    '', adoVaried);

  FDConnection1.Connected := true;
  fdtable1.active := true;

  with adoVaried do
  begin
     while not eof do
     begin
        if adovaried.FieldByName('CULTURA').AsString <> '  1' then
        begin
          next;
          continue;
        end;
        if adovaried.FieldByName('CODNOVO').AsInteger = 0 then
        begin
          next;
          continue;
        end;
        fdtable1.Append;

        MemStream.Seek(0, 0);

         (fdtable1.FieldbyName('FOTO1') as TBlobField).LoadFromStream(MemStream);


        fdtable1.FieldByName('ID').AsInteger :=  adovaried.FieldByName('ID').AsInteger;
        fdtable1.FieldByName('CODIGO').AsInteger := adovaried.FieldByName('CODNOVO').AsInteger;
        fdtable1.FieldByName('DESCR').AsString := adovaried.FieldByName('DESCR').AsString;
        fdtable1.FieldByName('CULTURA').AsInteger := 1;
        fdtable1.Post;
        NEXT;
     end;
  end;
  fdtable1.active := false;

  FdQuery1.Active := true;

finally
  FreeandNil(MemStream);
  FreeandNil(BitMap);

 end;

//adoconnection1.Connected := true;
//'DRIVER=SQLite3 ODBC Driver;Database=C:\\Users\\Public\\Documents\\Embarcadero\\Studio\\14.0\\Samples\\Data\\Employees.s3db;LongNames=0;Timeout=1000;NoTXN=0;'+
 //  'SyncPragma=NORMAL;StepAPI=0;'
//  C:\Users\Public\Documents\Embarcadero\Studio\14.0\Samples\Data\Employees.s3db
end;

function TFrmTransfSqlite.Pf4bit():TBitMap;
  VAR
   Bitmap:  TBitmap;
    i,j   :  INTEGER;
    m     :  INTEGER;
    row   :  pByteArray;    // each pixel is a "nibble" (that is, a half byte)
begin

  Bitmap := TBitmap.Create;
  TRY
    Bitmap.Width  := 32;
    Bitmap.Height := 32;  // Should be multiple of 16
    Bitmap.PixelFormat := Vcl.Graphics.TPixelFormat.pf4bit;    // 16 colors

    FOR j := 0 TO Bitmap.Height-1 DO
    BEGIN
      m := j DIV 2;      // 16 bands:  0 .. 15
      row := Bitmap.Scanline[j];
      FOR i := 0 TO Bitmap.Width DIV 2 - 1 DO  // 2 pixels per byte
      BEGIN
        row[i] := m         + //low  nibble pixel
                  (m SHL 4);  //high nibble pixe
      END
    END;

    //Image1.Picture.Graphic := BitMap;
  FINALLY
    result := Bitmap;

  END

end;

{

procedure TFrmTransfSqlite.Pf1bit;
  VAR
    Bitmap: TBitmap;
    i     : INTEGER;
    j     : INTEGER;
    Row   : pByteArray;
    Value : BYTE;
begin
  // Value = $00 = 00000000 binary for black
  // Value = $FF = 11111111 binary for white
  // Value = $55 = 01010101 binary for black & white stripes

  Bitmap := TBitmap.Create;
  TRY
    WITH Bitmap DO
    BEGIN
      Width := 32;
      Height := 32;

      // Unclear why this must follow width/height to work correctly.
      // If PixelFormat precedes width/height, bitmap will always be black.
      PixelFormat := Vcl.Graphics.TPixelFormat.pf1bit;

 //     IF        CheckBoxPalette.Checked
   //   Bitmap.Palette := GetTwoColorPalette;
    //END;

    FOR j := 0 TO Bitmap.Height-1 DO
    BEGIN
      Row := pByteArray(Bitmap.Scanline[j]);
      FOR i := 0 TO (Bitmap.Width DIV BitsPerPixel)-1 DO
      BEGIN
        Row[i] := Value
      END
    END;

    Image1.Picture.Graphic := Bitmap
  FINALLY
    Bitmap.Free
  END
end;

 }



procedure TFrmTransfSqlite.Button2Click(Sender: TObject);
var
BitMap : TBitMap;
FDQueryInsert : TFDQuery;
MemStream : TMemoryStream;
begin
BitMap :=    Pf4bit;
    MemStream := TMemoryStream.Create;
     FDConnection1.Connected := true;
 try
    FDQueryInsert := TFDQuery.Create(nil);//WHERE (FOTO1 is not  x''0000'') and codigo <> 685
      FDQueryInsert.Connection := FDConnection1;
    FDQueryInsert.SQL.Text :=
      'UPDATE CLONES SET FOTO1 = :IMAGE1  '  ;
  try
    BitMap.SaveToStream(MemStream);
    MemStream.Seek(0, 0);
    FDQueryInsert.ParamByName('IMAGE1').LoadFromStream(MemStream, ftBlob);
    FDQueryInsert.ExecSQL();
    ShowMessage('Salvei Imagems');

    except
      ShowMessage('Erro ao salvar temporário');
    end;
    // sobre blob e streams..
    //http://stackoverflow.com/questions/9825513/delphi-loading-timage-from-createblobstream-ado-query

  finally
   FreeandNil(MemStream);
  FDQueryInsert.Destroy;
  FreeandNil(BitMap);

  end;


end;

procedure TFrmTransfSqlite.Button3Click(Sender: TObject);
begin

  ADOConnection_Paradox.Connected := true;
  ADODataSet_Paradox.Connection := ADOConnection_Paradox;
  ADODataSet_Paradox.CommandText := 'SELECT   *       ' +
    ' FROM TABCLONE ORDER BY CODIGO';
  ADODataSet_Paradox.Active := true;
  FDConnection1.Connected := true;
  FDSQLiteValidate1.Database := 'C:\sqlite_meudatabase\sqlite_plantio.sdb';
  FDSQLiteValidate1.Sweep;
  //FDSQLiteValidate1.Destroy;
try
  fdtable1.active := true;

  while (not AdoDAtaSet_paradox.Eof) do
  begin
   //
     if AdoDAtaSet_paradox.FieldByName('COR').AsInteger = 0  then
     begin
        AdoDAtaSet_paradox.next;
        continue;
     end;
     if fdtable1.Locate('CODIGO',AdoDAtaSet_paradox.FieldByName('CODIGO').AsInteger,[ 	]) then  //AdoDAtaSet_paradox.FieldByName('CODIGO').AsInteger
     begin
        fdtable1.Edit;
        fdtable1.FieldbyName('COR').AsInteger :=  AdoDAtaSet_paradox.FieldByName('COR').AsInteger;
        fdtable1.FieldbyName('CORFRENTE').AsInteger :=  AdoDAtaSet_paradox.FieldByName('CORFRENTE').AsInteger;
        fdtable1.FieldbyName('ESTILO').AsInteger :=  AdoDAtaSet_paradox.FieldByName('ESTILO').AsInteger;
        fdtable1.FieldbyName('SELECTION').AsInteger := 0;
        fdtable1.Post;
     end;
     AdoDAtaSet_paradox.next;
  end;
finally
  FDConnection1.Connected := false;
  ADOConnection_Paradox.Connected := false;
end;

 { with adoVaried do
  begin
     while not eof do
     begin
        if adovaried.FieldByName('CULTURA').AsString <> '  1' then
        begin
          next;
          continue;
        end;
        if adovaried.FieldByName('CODNOVO').AsInteger = 0 then
        begin
          next;
          continue;
        end;
        fdtable1.Append;

        MemStream.Seek(0, 0);

         (fdtable1.FieldbyName('FOTO1') as TBlobField).LoadFromStream(MemStream);


        fdtable1.FieldByName('ID').AsInteger :=  adovaried.FieldByName('ID').AsInteger;
        fdtable1.FieldByName('CODIGO').AsInteger := adovaried.FieldByName('CODNOVO').AsInteger;
        fdtable1.FieldByName('DESCR').AsString := adovaried.FieldByName('DESCR').AsString;
        fdtable1.FieldByName('CULTURA').AsInteger := 1;
        fdtable1.Post;
        NEXT;
     end;
  end;
  }


end;

procedure TFrmTransfSqlite.FormClose(Sender: TObject; var Action: TCloseAction);
begin
action := cafree;
end;

end.


{

http://www.efg2.com/Lab/ImageProcessing/Scanline.htm

procedure TFormPf1bit.ButtonTagFillClick(Sender: TObject);
  VAR
    Bitmap: TBitmap;
    i     : INTEGER;
    j     : INTEGER;
    Row   : pByteArray;
    Value : BYTE;
begin
  // Value = $00 = 00000000 binary for black
  // Value = $FF = 11111111 binary for white
  // Value = $55 = 01010101 binary for black & white stripes
  Value := (Sender AS TButton).Tag;

  Bitmap := TBitmap.Create;
  TRY
    WITH Bitmap DO
    BEGIN
      Width := 32;
      Height := 32;

      // Unclear why this must follow width/height to work correctly.
      // If PixelFormat precedes width/height, bitmap will always be black.
      PixelFormat := pf1bit;

      IF        CheckBoxPalette.Checked
      THEN Bitmap.Palette := GetTwoColorPalette
    END;

    FOR j := 0 TO Bitmap.Height-1 DO
    BEGIN
      Row := pByteArray(Bitmap.Scanline[j]);
      FOR i := 0 TO (Bitmap.Width DIV BitsPerPixel)-1 DO
      BEGIN
        Row[i] := Value
      END
    END;

    ImageBits.Picture.Graphic := Bitmap
  FINALLY
    Bitmap.Free
  END
end;


// Display 16 color bars in a pf4bit bitmap
// efg, 6 October 1998

procedure TForm1.ButtonPf4bitClick(Sender: TObject);
  VAR
    Bitmap:  TBitmap;
    i,j   :  INTEGER;
    m     :  INTEGER;
    row   :  pByteArray;    // each pixel is a "nibble" (that is, a half byte)
begin
  Bitmap := TBitmap.Create;
  TRY
    Bitmap.Width  := Image1.Width;
    Bitmap.Height := Image1.Height;  // Should be multiple of 16
    Bitmap.PixelFormat := pf4bit;    // 16 colors

    FOR j := 0 TO Bitmap.Height-1 DO
    BEGIN
      m := j DIV 16;      // 16 bands:  0 .. 15
      row := Bitmap.Scanline[j];
      FOR i := 0 TO Bitmap.Width DIV 2 - 1 DO  // 2 pixels per byte
      BEGIN
        row[i] := m         + {low  nibble pixel
                  (m SHL 4);  {high nibble pixe
      END
    END;

    Image1.Picture.Graphic := Bitmap
  FINALLY
    Bitmap.Free
  END
end;


Listing 6. Creating a "Yellow" pf15bit Bitmap
VAR
  Bitmap: TBitmap;
  i     : INTEGER;
  j     : INTEGER;

  R     : 0..31; // each RGB component has 5 bits
  G     : 0..31;
  B     : 0..31;

  RGB   : WORD;
  Row   : pWordArray; // from SysUtils
...
Bitmap := TBitmap.Create;
TRY
  Bitmap.Width  := Image1.Width;
  Bitmap.Height := Image1.Height;
  Bitmap.PixelFormat := pf15bit;

  R := 31; // Max Red
  G := 31; // Max Green
  B :=  0; // No Blue

  // "FillRect" using Scanline
  // The bits in each pixel (WORD) are as follows:
  // 0rrrrrgggggbbbbb. The high order bit is ignored.
  RGB := (R SHL 10) OR (G SHL 5) OR B; // "yellow"

  FOR j := 0 TO Bitmap.Height-1 DO
  BEGIN
    Row := Bitmap.Scanline[j];
    FOR i := 0 TO Bitmap.Width-1 DO
      Row[i] := RGB
  END;

  Image1.Picture.Graphic := Bitmap
FINALLY
  Bitmap.Free
END

// Example of using Scanline with pf16bit Bitmap
// efg, Sept 98

procedure TForm1.ButtonFillYellowPf16bitClick(Sender: TObject);

  VAR
    Bitmap:  TBitmap;
    i     :  INTEGER;
    j     :  INTEGER;

    R     :  0..31;  // 5 bits
    G     :  0..63;  // 6 bits (eye is most sensitive to green)
    B     :  0..31;  // 5 bits

    RGB   :  WORD;
    Row   :  pWordArray;   // from SysUtils
begin
  Bitmap := TBitmap.Create;
  TRY
    Bitmap.Width  := Image1.Width;
    Bitmap.Height := Image1.Height;
    Bitmap.PixelFormat := pf16bit;

    R := 31;    // Max Red
    G := 63;    // Max Green
    B :=  0;    // No Blue

    // "FillRect" using Scanline
    RGB := (R SHL 11) OR (G SHL 5) OR B;  // "yellow"

    FOR j := 0 TO Bitmap.Height-1 DO
    BEGIN
      Row := Bitmap.Scanline[j];
      FOR  i := 0 TO Bitmap.Width-1 DO
        Row[i] := RGB
    END;

    Image1.Picture.Graphic := Bitmap
  FINALLY
    Bitmap.Free
  END
end;
}
