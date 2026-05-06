unit funcoes_stream;

interface
uses  SysUtils,  windows,Dialogs,
   Classes;

 function WriteLista(Lista: TStrings; tarquivo: string): Boolean;


 implementation
 function WriteLista(Lista: TStrings; tarquivo: string): Boolean;
var
  FileStream: TFileStream;
  Buffer: System.RawByteString;
  escritos: int64;
  i: integer;
begin

  result := true;
  // caracteres de fim de linha implicito:  #$D #$A
  FileStream := TFileStream.Create(tarquivo, fmCreate);
  // or fmOpenWrite); //OpenTextFileDialog1

  try

    for i := 0 to Lista.Count - 1 do
      begin
        Buffer := Lista[i];
        escritos := FileStream.Write(Pchar(Buffer)^, Length(Lista[i]));
        if (escritos <> Length(Lista[i])) then
          begin
            ShowMessage('Linha ' + inttostr(i) + ' não gravada direito');
            result := false;
          end;
      end;
  except
    result := false
  end;
  FileStream.Destroy;
end;

end.
