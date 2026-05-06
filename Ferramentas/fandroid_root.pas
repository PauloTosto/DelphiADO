unit fandroid_root;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.StdCtrls, math;

const
  BOOT_MAGIC = 'ANDROID!';
  BOOT_MAGIC_SIZE = 8;
  BOOT_NAME_SIZE = 16;
  BOOT_ARGS_SIZE = 512;
  BOOT_EXTRA_ARGS_SIZE = 1024;

  // Unsigned integers are 4 bytes
  UNSIGNED_SIZE = 4;

type


  header_old_cpio = record{
		   unsigned short   c_magic;
		   unsigned short   c_dev;
		   unsigned short   c_ino;
		   unsigned short   c_mode;
		   unsigned short   c_uid;
		   unsigned short   c_gid;
		   unsigned short   c_nlink;
		   unsigned short   c_rdev;
		   unsigned short   c_mtime[2];
		   unsigned short   c_namesize;
		   unsigned short   c_filesize[2];
	   }
      c_magic : word; // unsigned int16
      c_dev : word;
      c_ino : word;
      c_mode : word;
      c_uid : word;
      c_gid: word;
		  c_nlink:word;
		  c_rdev : word;
       c_mtime: array[0..1] of word;
      c_namesize:word;
      c_filesize: array [0..1] of word;

    end ;

    cpio_odc_header = record {
		   char    c_magic[6];
		   char    c_dev[6];
		   char    c_ino[6];
		   char    c_mode[6];
		   char    c_uid[6];
		   char    c_gid[6];
		   char    c_nlink[6];
		   char    c_rdev[6];
		   char    c_mtime[11];
		   char    c_namesize[6];
		   char    c_filesize[11];
	   }
      c_magic : array[0..5] of char; //
      c_dev : array[0..5] of char;
      c_ino : array[0..5] of char;
      c_mode : array[0..5] of char;
      c_uid : array[0..5] of char;
      c_gid: array[0..5] of char;
		  c_nlink:array[0..5] of char;
		  c_rdev : array[0..5] of char;
       c_mtime: array[0..10] of char;
      c_namesize:array[0..5] of char;
      c_filesize: array [0..10] of char;

     end;

      cpio_newc_header = record{
		   char    c_magic[6];
		   char    c_ino[8];
		   char    c_mode[8];
		   char    c_uid[8];
		   char    c_gid[8];
		   char    c_nlink[8];
		   char    c_mtime[8];
		   char    c_filesize[8];
		   char    c_devmajor[8];
		   char    c_devminor[8];
		   char    c_rdevmajor[8];
		   char    c_rdevminor[8];
		   char    c_namesize[8];
		   char    c_check[8];
	   }
      c_magic : array[0..5] of char; //
      c_ino : array[0..7] of char;
      c_mode : array[0..7] of char;
      c_uid : array[0..7] of char;
      c_gid: array[0..7] of char;
		  c_nlink:array[0..7] of char;
      c_mtime: array[0..7] of char;
      c_filesize: array [0..7] of char;

      c_devmajor: array[0..7] of char;
		  c_devminor:array[0..7] of char;
      c_rdevmajor: array[0..7] of char;
      c_rdevminor: array [0..7] of char;
      c_namesize: array [0..7] of char;
      c_check: array [0..7] of char;
     end;





           // cardinal = unsigned integer


  boot_img_hdr = record
    magic: array [0 .. (BOOT_MAGIC_SIZE - 1)] of char;
    // unsigned char magic[BOOT_MAGIC_SIZE];
    kernel_size: cardinal; // /* size in bytes */
    kernel_addr: cardinal;
    /// * physical load addr */

    ramdisk_size: cardinal;
    /// * size in bytes */
    ramdisk_addr: cardinal;
    /// * physical load addr */

    second_size: cardinal;
    /// * size in bytes */
    second_addr: cardinal;
    /// * physical load addr */

    tags_addr: cardinal;
    /// * physical addr for kernel tags */
    ///
    page_size: cardinal; // /* flash page size we assume */

    unused: array [0 .. 1] of cardinal;
    // unsigned unused[2];    /* future expansion: should be 0 */

    name: array [0 .. (BOOT_NAME_SIZE - 1)] of char;
    // unsigned char name[BOOT_NAME_SIZE]; /* asciiz product name */
    cmdline: array [0 .. (BOOT_ARGS_SIZE - 1)] of char;
    // unsigned char cmdline[BOOT_ARGS_SIZE];
    id: array [0 .. 7] of cardinal;
    // unsigned id[8]; /* timestamp / checksum / sha1 / etc */

    extra_cmdline: array [0 .. (BOOT_EXTRA_ARGS_SIZE - 1)] of char;
    // supplental command line

  end;

  { ** +-----------------+
    ** | boot header     | 1 page
    ** +-----------------+
    ** | kernel          | n pages
    ** +-----------------+
    ** | ramdisk         | m pages
    ** +-----------------+
    ** | second stage    | o pages
    ** +-----------------+
    **
    ** n = (kernel_size + page_size - 1) / page_size
    ** m = (ramdisk_size + page_size - 1) / page_size
    ** o = (second_size + page_size - 1) / page_size


    0. all entities are page_size aligned in flash
    1. kernel and ramdisk are required (size =! 0)
    2. second is optional (second_size = 0 -> no second)
    3. load each element (kernel,randisk,second) at the specified
    phisical address(kernel_add,etc)
    4. prepare tags at tag_addr, kernel_args[] is appended to the
    kernel commandline is tags
    5. r0 = 0, r1 = MACHINE_TYPE, r2 =tags_addr
    6. if second_size != 0 : jump to second_addr
    else: jump to kernel_addr

    //////////////////
    #if 0
    typedef struct ptentry ptentry;

    struct ptentry {
    char name[16]; // asciiz partition name
    unsigned start; // starting block number
    unsigned lenght; // lenght in blocks
    unsigned flags;  // set to zero
    ]

    MSM Partition Table ATAG
    **
    length: 2 + 7 * n
    atag : 0x4d53d70
    <ptentry> x n


  }

  TfrmAndroid_Root = class(TForm)
    Button1: TButton;
    SaveDialog1: TSaveDialog;
    Memo1: TMemo;
    Edit1: TEdit;
    Button2: TButton;
    procedure Button1Click(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure Button2Click(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

  {
    unsigned char magic[BOOT_MAGIC_SIZE];

    unsigned kernel_size;  /* size in bytes */
    unsigned kernel_addr;  /* physical load addr */

    unsigned ramdisk_size; /* size in bytes */
    unsigned ramdisk_addr; /* physical load addr */

    unsigned second_size;  /* size in bytes */
    unsigned second_addr;  /* physical load addr */

    unsigned tags_addr;    /* physical addr for kernel tags */
    unsigned page_size;    /* flash page size we assume */
    unsigned unused[2];    /* future expansion: should be 0 */

    unsigned char name[BOOT_NAME_SIZE]; /* asciiz product name */

    unsigned char cmdline[BOOT_ARGS_SIZE];

    unsigned id[8]; /* timestamp / checksum / sha1 / etc */
  }

function BytePosEx(const Pattern, Buffer: array of byte;
  offset: integer = 0): integer;

var
  frmAndroid_Root: TfrmAndroid_Root;

  {

    =format (from bootimg.h)
    ** +-----------------+
    ** | boot header     | 1 page
    ** +-----------------+
    ** | kernel          | n pages
    ** +-----------------+
    ** | ramdisk         | m pages
    ** +-----------------+
    ** | second stage    | o pages
    ** +-----------------+
    **
    ** n = (kernel_size + page_size - 1) / page_size
    ** m = (ramdisk_size + page_size - 1) / page_size
    ** o = (second_size + page_size - 1) / page_size
    =cut

  }

  // struct boot_img_hdr
  {
    unsigned char magic[BOOT_MAGIC_SIZE];

    unsigned kernel_size;  /* size in bytes */
    unsigned kernel_addr;  /* physical load addr */

    unsigned ramdisk_size; /* size in bytes */
    unsigned ramdisk_addr; /* physical load addr */

    unsigned second_size;  /* size in bytes */
    unsigned second_addr;  /* physical load addr */

    unsigned tags_addr;    /* physical addr for kernel tags */
    unsigned page_size;    /* flash page size we assume */
    unsigned unused[2];    /* future expansion: should be 0 */

    unsigned char name[BOOT_NAME_SIZE]; /* asciiz product name */

    unsigned char cmdline[BOOT_ARGS_SIZE];

    unsigned id[8]; /* timestamp / checksum / sha1 / etc */
  }

implementation

{$R *.dfm}

function BytePosEx(const Pattern, Buffer: array of byte;
  offset: integer = 0): integer;
var
  LoopMax: integer;
  OK: Boolean;
  patternP: PByte;
  patStart: byte;
  i, j: NativeUInt;
begin
  LoopMax := High(Buffer) - High(Pattern);
  if (offset <= LoopMax) and (High(Pattern) >= 0) and (offset >= 0) then
  begin
    patternP := @Pattern[0];
    patStart := patternP^;
    for i := NativeUInt(@Buffer[offset]) to NativeUInt(@Buffer[LoopMax]) do
    begin
      if (PByte(i)^ = patStart) then
      begin
        OK := true;
        for j := 1 to High(Pattern) do
          if (PByte(i + j)^ <> patternP[j]) then
          begin
            OK := false;
            Break;
          end;
        if OK then
          Exit(i - NativeUInt(@Buffer[0]));
      end;
    end;
  end;
  Result := -1;
end;

procedure TfrmAndroid_Root.Button1Click(Sender: TObject);

var
  tarquivo: string;
  // Writer: TStreamWriter;//TFileStream;
  Stream: TFileStream;
  // Buffer: system.RawByteString;
  escritos: int64;
  // streamleitura: TStringStream;
  ind: integer;
  olinha: string;
  vlr, j: integer;
  oLista: TStrings;
  Buffer: array [0 .. 2047] of byte;
  TempStr: string;
  i: integer;
  padrao_byte: array [0 .. 5] of byte;
  retorno: integer;
begin

  begin
    //
    SaveDialog1.DefaultExt := 'IMG';
    // SaveDialog1.Filter := 'Documentos do Texto|*.txt;Todos Arquivos|*.*';

    if SaveDialog1.Execute() then
    begin
      tarquivo := SaveDialog1.FileName;
    end
    else
      Exit;

    if (Trim(tarquivo) = '') then
      Exit;

    { $bootimg = substr($bootimg,2048);

      # we'll check how many ramdisks are embedded in this image
      my $numfiles = 0;

      # we look for the hex 00 00 00 00 1F 8B because we expect some trailing padding zeroes from the kernel or previous ramdisk, followed by 1F 8B (the gzip magic number)
      while ($bootimg =~ m/\x00\x00\x00\x00\x1F\x8B/g) {
      $numfiles++;
      ]

      if ($numfiles == 0) {
      die "Could not find any embedded ramdisk images. Are you sure this is a full boot image?\n";
      elsif ($numfiles > 1) {
      die "Found a secondary file after the ramdisk image.  According to the spec (mkbootimg.h) this file can exist, but this script is not designed to deal with this scenario.\n";
      ]

      $bootimg =~ /(.*\x00\x00\x00\x00)(\x1F\x8B.*)/s;

    }
    padrao_byte[0] := $00;
    padrao_byte[1] := $00;
    padrao_byte[2] := $00;
    padrao_byte[3] := $00;
    padrao_byte[4] := $1F;
    padrao_byte[5] := $8B;

    // padrao_byte[2] := $0;
    // padrao_byte[3] := $0;

    Memo1.Clear;
    // Populate buffer elements
    Stream := TFileStream.Create(tarquivo, fmOpenRead);
    try
      escritos := 0;
      retorno := -1;
      while (retorno = -1) and (Stream.Position < Stream.Size) do
      begin
        Stream.Read(Buffer[0], SizeOf(Buffer));
        retorno := BytePosEx(padrao_byte, Buffer);
        if retorno > -1 then

        begin
          Memo1.Lines.Add('Endereço:' + inttostr(Stream.Position - 2048 +
            retorno));
          {inc(escritos, 1);
          TempStr := '';
          if (retorno - 4) > 0 then
            retorno := retorno - 4;
          for i := retorno to High(Buffer) do
          begin
            if Buffer[i] = null then
              TempStr := TempStr + CHR(20)
            else
              TempStr := TempStr + CHR(Buffer[i]);
            // else
            // TempStr := TempStr + 'Ø';
            // if ramdisk_buffer[i] = #0 then
            if TempStr.Length > 150 then
            begin
              Memo1.Lines.Add(TempStr);
              TempStr := '';
            end;
          end;
          if TempStr.Length > 0 then
            Memo1.Lines.Add(TempStr);
           }
        end;
        retorno := -1;
      end;
      Memo1.Lines.Add('Encontrados ' + inttostr(escritos));

    finally
      Stream.Free;
    end;
    // Replace null (#0) values with #216 (Ø)

  end;



  // := File.CreateText(tarquivo);
  // Writer := TStreamWriter.Create(TFileStream.Create(tarquivo, fmCreate), TEncoding.ANSI
  // );
  // Do not flush after each writing, it is done automatically.
  // Writer.AutoFlush := false;

end;

procedure TfrmAndroid_Root.Button2Click(Sender: TObject);
var
  tarquivo: string;
  // Writer: TStreamWriter;//TFileStream;
  Stream: TFileStream;
  // Buffer: system.RawByteString;
  escritos: int64;
  // streamleitura: TStringStream;
  ind: integer;
  olinha: string;
  vlr, j: integer;
  oLista: TStrings;
  Buffer: array [0 .. 2047] of byte;

  TempStr: string;
  i: integer;
  magic: array [0 .. (BOOT_MAGIC_SIZE - 1)] of char;
  // unsigned char magic[BOOT_MAGIC_SIZE];
  kernel_size: int64; // /* size in bytes */
  kernel_addr: int64;
  /// * physical load addr */

  ramdisk_size: int64;
  /// * size in bytes */
  ramdisk_addr: int64;
  /// * physical load addr */

  second_size: int64;
  /// * size in bytes */
  second_addr: int64;
  /// * physical load addr */

  tags_addr: int64;
  /// * physical addr for kernel tags */
  page_size: int64; // /* flash page size we assume */
  unused: array [0 .. 1] of integer;
  // unsigned unused[2];    /* future expansion: should be 0 */
  name: array [0 .. (BOOT_NAME_SIZE - 1)] of char;
  // unsigned char name[BOOT_NAME_SIZE]; /* asciiz product name */
  cmdline: array [0 .. (BOOT_ARGS_SIZE - 1)] of char;
  // unsigned char cmdline[BOOT_ARGS_SIZE];
  id: array [0 .. 7] of integer;
  //

  a: array [0 .. 3] of byte;
  ramdisk_buffer: array of byte;
  // Buffer_novo,Buffer_novo2: array  of Byte;
  posicao: integer;

  n, m: integer;
  k_offset, r_offset: integer;
  padrao_buffer: array of byte;
  retorno: integer;
  cchar: char;
begin
  //
  SaveDialog1.DefaultExt := 'IMG';
  // SaveDialog1.Filter := 'Documentos do Texto|*.txt;Todos Arquivos|*.*';

  if SaveDialog1.Execute() then
  begin
    tarquivo := SaveDialog1.FileName;
  end
  else
    Exit;

  if (Trim(tarquivo) = '') then
    Exit;

  // Populate buffer elements
  Memo1.Clear;
  Stream := TFileStream.Create(tarquivo, fmOpenRead);
  try

    // # Read the Magic
    // read(INF, $buf, BOOT_MAGIC_SIZE);
    // unless ($buf eq BOOT_MAGIC)
    // leia o buffer de uma vez|||||
    Stream.Read(Buffer, 2048);
    // Stream.Read(Buffer[0], BOOT_MAGIC_SIZE);

    TempStr := '';
    for i := Low(Buffer) to BOOT_MAGIC_SIZE - 1 do
      TempStr := TempStr + CHR(Buffer[i]);
 //   if (TempStr <> BOOT_MAGIC) then
   //   Exit;

    Memo1.Lines.Add(TempStr);
    kernel_size := 0;
    kernel_addr := 0;
    // # Read kernel size and address (assume little-endian)
    // Stream.Read(a, UNSIGNED_SIZE);
    { kernel_size := a[0] + (a[1] * Round(IntPower(256, 1))) +
      (a[2] * Round(IntPower(256, 2))) + (a[3] * Round(IntPower(256, 3)));

      // System.BitConverter.ToInt256( bytes , startIndex);
      Stream.Read(a, UNSIGNED_SIZE);
      kernel_addr := a[0] + (a[1] * Round(IntPower(256, 1))) +
      (a[2] * Round(IntPower(256, 2))) + (a[3] * Round(IntPower(256, 3)));
    }

    posicao := BOOT_MAGIC_SIZE;
    kernel_size := Buffer[posicao + 0] +
      (Buffer[posicao + 1] * Round(IntPower(256, 1))) +
      (Buffer[posicao + 2] * Round(IntPower(256, 2))) +
      (Buffer[posicao + 3] * Round(IntPower(256, 3)));

    posicao := posicao + 4;

    // Stream.Read(a, UNSIGNED_SIZE);
    kernel_addr := Buffer[posicao + 0] +
      (Buffer[posicao + 1] * Round(IntPower(256, 1))) +
      (Buffer[posicao + 2] * Round(IntPower(256, 2))) +
      (Buffer[posicao + 3] * Round(IntPower(256, 3)));

    Memo1.Lines.Add('Tamanho Kernel :' + inttostr(kernel_size));
    Memo1.Lines.Add('Endereço Kernel :' + inttostr(kernel_addr));
    posicao := posicao + 4;

    ramdisk_size := 0;
    ramdisk_addr := 0;
    ramdisk_size := Buffer[posicao + 0] +
      (Buffer[posicao + 1] * Round(IntPower(256, 1))) +
      (Buffer[posicao + 2] * Round(IntPower(256, 2))) +
      (Buffer[posicao + 3] * Round(IntPower(256, 3)));

    posicao := posicao + 4;

    // Stream.Read(a, UNSIGNED_SIZE);
    ramdisk_addr := Buffer[posicao + 0] +
      (Buffer[posicao + 1] * Round(IntPower(256, 1))) +
      (Buffer[posicao + 2] * Round(IntPower(256, 2))) +
      (Buffer[posicao + 3] * Round(IntPower(256, 3)));

    posicao := posicao + 4;
    { Stream.Read(a, UNSIGNED_SIZE);
      ramdisk_size := a[0] + (a[1] * Round(IntPower(256, 1))) +
      (a[2] * Round(IntPower(256, 2))) + (a[3] * Round(IntPower(256, 3)));

      Stream.Read(a, UNSIGNED_SIZE);
      ramdisk_addr := a[0] + (a[1] * Round(IntPower(256, 1))) +
      (a[2] * Round(IntPower(256, 2))) + (a[3] * Round(IntPower(256, 3)));
    }

    Memo1.Lines.Add('Tamanho ramdisk :' + inttostr(ramdisk_size));
    Memo1.Lines.Add('Endereço ramdisk :' + inttostr(ramdisk_addr));

    second_size := 0;
    second_addr := 0;
    // Stream.Read(a, UNSIGNED_SIZE);
    second_size := Buffer[posicao + 0] +
      (Buffer[posicao + 1] * Round(IntPower(256, 1))) +
      (Buffer[posicao + 2] * Round(IntPower(256, 2))) +
      (Buffer[posicao + 3] * Round(IntPower(256, 3)));

    posicao := posicao + 4;

    // Stream.Read(a, UNSIGNED_SIZE);
    second_addr := Buffer[posicao + 0] +
      (Buffer[posicao + 1] * Round(IntPower(256, 1))) +
      (Buffer[posicao + 2] * Round(IntPower(256, 2))) +
      (Buffer[posicao + 3] * Round(IntPower(256, 3)));

    posicao := posicao + 4;
    {
      second_size := a[0] + (a[1] * Round(IntPower(256, 1))) +
      (a[2] * Round(IntPower(256, 2))) + (a[3] * Round(IntPower(256, 3)));

      Stream.Read(a, UNSIGNED_SIZE);
      second_addr := a[0] + (a[1] * Round(IntPower(256, 1))) +
      (a[2] * Round(IntPower(256, 2))) + (a[3] * Round(IntPower(256, 3))); }

    Memo1.Lines.Add('Tamanho second :' + inttostr(second_size));
    Memo1.Lines.Add('Endereço second :' + inttostr(second_addr));

    // # Ignore tags_addr
    // read(INF, $buf, UNSIGNED_SIZE);
    // Ignore
    // Stream.Read(a, UNSIGNED_SIZE); tags addd

    tags_addr := Buffer[posicao + 0] +
      (Buffer[posicao + 1] * Round(IntPower(256, 1))) +
      (Buffer[posicao + 2] * Round(IntPower(256, 2))) +
      (Buffer[posicao + 3] * Round(IntPower(256, 3)));
    Memo1.Lines.Add('Tags_addr :' + inttostr(tags_addr));
    // page size
    // Stream.Read(a, UNSIGNED_SIZE);
    posicao := posicao + 4;

    // posicao := posicao + 3;

    page_size := Buffer[posicao + 0] +
      (Buffer[posicao + 1] * Round(IntPower(256, 1))) +
      (Buffer[posicao + 2] * Round(IntPower(256, 2))) +
      (Buffer[posicao + 3] * Round(IntPower(256, 3)));

    { a[0] + (a[1] * Round(IntPower(256, 1))) +
      (a[2] * Round(IntPower(256, 2))) + (a[3] * Round(IntPower(256, 3))); }
    Memo1.Lines.Add('Page Size :' + inttostr(page_size));

    // # get the page size (assume little-endian)
    // read(INF, $buf, UNSIGNED_SIZE);
    // my ($p_size) = unpack("V", $buf);
    // SetLength(Buffer_novo,BOOT_NAME_SIZE);

    posicao := posicao + 4;

    // Stream.Read(Buffer[0], BOOT_NAME_SIZE);
    TempStr := '';
    for i := posicao to BOOT_NAME_SIZE - 1 do
      if CHR(Buffer[i]) = null then
        TempStr := TempStr + CHR(20)
      else
        TempStr := TempStr + CHR(Buffer[i]);

    if TempStr <> '' then
      Memo1.Lines.Add('Boot Name Size' + TempStr);
    posicao := posicao + BOOT_NAME_SIZE;
    // Buffer_novo2
    // SetLength(Buffer_novo2,BOOT_ARGS_SIZE);
    // Stream.Read(Buffer[0], BOOT_ARGS_SIZE);
    TempStr := '';
    for i := posicao to BOOT_ARGS_SIZE - 1 do
      if Buffer[i] = null then
        TempStr := TempStr + 'Ø'
      else
        TempStr := TempStr + CHR(Buffer[i]);

    if TempStr <> '' then
      Memo1.Lines.Add('Boot Args Size' + TempStr);

    n := Round(((kernel_size + page_size - 1) / page_size));
    m := Round((ramdisk_size + page_size - 1) / page_size);
    k_offset := page_size;
    r_offset := k_offset + (n * page_size);
    Memo1.Lines.Add('n :' + inttostr(n));
    Memo1.Lines.Add('m:' + inttostr(m));
    Memo1.Lines.Add('k_offset :' + inttostr(k_offset));
    Memo1.Lines.Add('r_offset :' + inttostr(r_offset));

    {
      my $n = int(($KERNEL_SIZE + $PAGE_SIZE - 1) / $PAGE_SIZE);
      my $m = int(($RAMDISK_SIZE + $PAGE_SIZE - 1) / $PAGE_SIZE);
      my $o = int(($SECOND_SIZE + $PAGE_SIZE - 1) / $PAGE_SIZE);

      my $k_offset = $PAGE_SIZE;
      my $r_offset = $k_offset + ($n * $PAGE_SIZE);
      my $s_offset = $r_offset + ($m * $PAGE_SIZE);

      (my $base = $IMAGE_FN) =~ s/.*\/(.*)$/$1/;
      my $k_file = $base . "-kernel";
      my $r_file = $base . "-ramdisk.gz";
      my $s_file = $base . "-second.gz";

      # The kernel is always there
      print "Writing $k_file ...";
      &dump_file($IMAGE_FN, $k_file, $k_offset, $KERNEL_SIZE);
      print " complete.\n";

      # The ramdisk is always there
      print "Writing $r_file ...";
      &dump_file($IMAGE_FN, $r_file, $r_offset, $RAMDISK_SIZE);
      print " complete.\n";

      # The Second stage bootloader is optional
      unless ($SECOND_SIZE == 0) [
      print "Writing $s_file ...";
      &dump_file($IMAGE_FN, $s_file, $s_offset, $SECOND_SIZE);
      print " complete.\n";

    }

    TempStr := '';
    TempStr := 'enable';
    SetLength(padrao_buffer, TempStr.Length);
    for i := 0 to TempStr.Length - 1 do
    begin
      cchar := TempStr.Chars[i];
      padrao_buffer[i] := byte(cchar); // $1F;
    end;

    SetLength(ramdisk_buffer, page_size);
    i := 1;
    while ((Stream.Position + page_size) < Stream.Size) or (i < 1) do
    begin
      i := Stream.Read(ramdisk_buffer[0], page_size);
      if i < 1 then
        Continue;

      {TempStr := 'enable';
      SetLength(padrao_buffer, TempStr.Length);
      for i := 0 to TempStr.Length - 1 do
      begin
        cchar := TempStr.Chars[i];
        padrao_buffer[i] := byte(cchar); // $1F;
      end;

      retorno := BytePosEx(padrao_buffer, ramdisk_buffer);
      if retorno > -1 then
      begin
        Memo1.Lines.Add('ENCONTREI ' + inttostr(Stream.Position + retorno));
        for i := Stream.Position + retorno to High(ramdisk_buffer) do
        begin
          if ramdisk_buffer[i] = null then
            TempStr := TempStr + CHR(20)
          else
            TempStr := TempStr + CHR(ramdisk_buffer[i]);
          if TempStr.Length > 100 then
          begin
            Memo1.Lines.Add(TempStr);
            TempStr := '';
          end;
        end;
        if TempStr.Length > 0 then
          Memo1.Lines.Add(TempStr);
      end;
       }
      TempStr := edit1.Text;
      SetLength(padrao_buffer, TempStr.Length);
      for i := 0 to TempStr.Length - 1 do
      begin
        cchar := TempStr.Chars[i];
        padrao_buffer[i] := byte(cchar); // $1F;
      end;

      retorno := BytePosEx(padrao_buffer, ramdisk_buffer);
      if retorno > -1 then
      begin
        TempStr := '';
        Memo1.Lines.Add('ENCONTREI ' + inttostr(Stream.Position + retorno));
        for i := retorno  to High(ramdisk_buffer) do
        begin
          if ramdisk_buffer[i] = 0 then
            TempStr := TempStr + CHR(20)
          else
            TempStr := TempStr + CHR(ramdisk_buffer[i]);
          if TempStr.Length > 100 then
          begin
            Memo1.Lines.Add(TempStr);
            TempStr := '';
          end;
        end;
        if TempStr.Length > 0 then
          Memo1.Lines.Add(TempStr);
      end;
      // inc(j,1);
    end;

    { // procurar no kernell
      i := Stream.Seek(k_offset, soBeginning);
      j := 0;
      //
      while (j < n) do
      begin
      i := Stream.Read(ramdisk_buffer[0],page_size);
      if i < 1 then Exit;

      retorno := BytePosEx(padrao_buffer, ramdisk_buffer);
      if retorno > -1 then
      Memo1.Lines.Add('ENCONTREI KERNEL');
      inc(j,1);
      end;
      // procurar no ramdisk
      i := Stream.Seek(r_offset, soBeginning);
      j := 0;
      //
      while (j < m) do
      begin
      i := Stream.Read(ramdisk_buffer[0],page_size);
      if i < 1 then Exit;

      retorno := BytePosEx(padrao_buffer, ramdisk_buffer);
      if retorno > -1 then
      Memo1.Lines.Add('ENCONTREI RAMDISK');
      inc(j,1);
      end;
    }
    { for i := Low(ramdisk_buffer) to High(ramdisk_buffer) do
      begin
      if ramdisk_buffer[i] = null then
      TempStr := TempStr + CHR(20)
      else
      TempStr := TempStr + CHR(ramdisk_buffer[i]);
      if TempStr.Length > 100 then
      begin
      Memo1.Lines.Add(TempStr);
      TempStr := '';
      end;
      end;
      if TempStr.Length > 0 then
      Memo1.Lines.Add(TempStr);
    }

  finally

    Stream.Free;
  end;
  // Replace null (#0) values with #216 (Ø)

end;

procedure TfrmAndroid_Root.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  //
  Action := cafree;
end;

end.



// ######################################################################
// ## Global Variables and Constants

{ my $SCRIPT = __FILE__;
  my $IMAGE_FN = undef;

  # Constants (from bootimg.h)
  use constant BOOT_MAGIC => 'ANDROID!';
  use constant BOOT_MAGIC_SIZE => 8;
  use constant BOOT_NAME_SIZE => 16;
  use constant BOOT_ARGS_SIZE => 512;

  # Unsigned integers are 4 bytes
  use constant UNSIGNED_SIZE => 4;

  # Parsed Values
  my $PAGE_SIZE = undef;
  my $KERNEL_SIZE = undef;
  my $RAMDISK_SIZE = undef;
  my $SECOND_SIZE = undef;
}
{ ######################################################################
  ## Main Code

  &parse_cmdline();
  &parse_header($IMAGE_FN);

  =format (from bootimg.h)
  ** +-----------------+
  ** | boot header     | 1 page
  ** +-----------------+
  ** | kernel          | n pages
  ** +-----------------+
  ** | ramdisk         | m pages
  ** +-----------------+
  ** | second stage    | o pages
  ** +-----------------+
  **
  ** n = (kernel_size + page_size - 1) / page_size
  ** m = (ramdisk_size + page_size - 1) / page_size
  ** o = (second_size + page_size - 1) / page_size
  =cut

  my $n = int(($KERNEL_SIZE + $PAGE_SIZE - 1) / $PAGE_SIZE);
  my $m = int(($RAMDISK_SIZE + $PAGE_SIZE - 1) / $PAGE_SIZE);
  my $o = int(($SECOND_SIZE + $PAGE_SIZE - 1) / $PAGE_SIZE);

  my $k_offset = $PAGE_SIZE;
  my $r_offset = $k_offset + ($n * $PAGE_SIZE);
  my $s_offset = $r_offset + ($m * $PAGE_SIZE);

  (my $base = $IMAGE_FN) =~ s/.*\/(.*)$/$1/;
  my $k_file = $base . "-kernel";
  my $r_file = $base . "-ramdisk.gz";
  my $s_file = $base . "-second.gz";

  # The kernel is always there
  print "Writing $k_file ...";
  &dump_file($IMAGE_FN, $k_file, $k_offset, $KERNEL_SIZE);
  print " complete.\n";

  # The ramdisk is always there
  print "Writing $r_file ...";
  &dump_file($IMAGE_FN, $r_file, $r_offset, $RAMDISK_SIZE);
  print " complete.\n";

  # The Second stage bootloader is optional
  unless ($SECOND_SIZE == 0) [
  print "Writing $s_file ...";
  &dump_file($IMAGE_FN, $s_file, $s_offset, $SECOND_SIZE);
  print " complete.\n";
  ]

  ######################################################################
  ## Supporting Subroutines

  =header_format (from bootimg.h)
  struct boot_img_hdr
  [
  unsigned char magic[BOOT_MAGIC_SIZE];

  unsigned kernel_size;  /* size in bytes */
  unsigned kernel_addr;  /* physical load addr */

  unsigned ramdisk_size; /* size in bytes */
  unsigned ramdisk_addr; /* physical load addr */

  unsigned second_size;  /* size in bytes */
  unsigned second_addr;  /* physical load addr */

  unsigned tags_addr;    /* physical addr for kernel tags */
  unsigned page_size;    /* flash page size we assume */
  unsigned unused[2];    /* future expansion: should be 0 */

  unsigned char name[BOOT_NAME_SIZE]; /* asciiz product name */

  unsigned char cmdline[BOOT_ARGS_SIZE];

  unsigned id[8]; /* timestamp / checksum / sha1 / etc */
  ];
  =cut
  sub parse_header {
  my ($fn) = @_;
  my $buf = undef;

  open INF, $fn or die "Could not open $fn: $!\n";
  binmode INF;

  # Read the Magic
  read(INF, $buf, BOOT_MAGIC_SIZE);
  unless ($buf eq BOOT_MAGIC) {
  die "Android Magic not found in $fn. Giving up.\n";


  # Read kernel size and address (assume little-endian)
  read(INF, $buf, UNSIGNED_SIZE * 2);
  my ($k_size, $k_addr) = unpack("VV", $buf);

  # Read ramdisk size and address (assume little-endian)
  read(INF, $buf, UNSIGNED_SIZE * 2);
  my ($r_size, $r_addr) = unpack("VV", $buf);

  # Read second size and address (assume little-endian)
  read(INF, $buf, UNSIGNED_SIZE * 2);
  my ($s_size, $s_addr) = unpack("VV", $buf);

  # Ignore tags_addr
  read(INF, $buf, UNSIGNED_SIZE);

  # get the page size (assume little-endian)
  read(INF, $buf, UNSIGNED_SIZE);
  my ($p_size) = unpack("V", $buf);

  # Ignore unused
  read(INF, $buf, UNSIGNED_SIZE * 2);

  # Read the name (board name)
  read(INF, $buf, BOOT_NAME_SIZE);
  my $name = $buf;

  # Read the command line
  read(INF, $buf, BOOT_ARGS_SIZE);
  my $cmdline = $buf;

  # Ignore the id
  read(INF, $buf, UNSIGNED_SIZE * 8);

  # Close the file
  close INF;

  # Print important values
  printf "Page size: %d (0x%08x)\n", $p_size, $p_size;
  printf "Kernel size: %d (0x%08x)\n", $k_size, $k_size;
  printf "Ramdisk size: %d (0x%08x)\n", $r_size, $r_size;
  printf "Second size: %d (0x%08x)\n", $s_size, $s_size;
  printf "Board name: $name\n";
  printf "Command line: $cmdline\n";

  # Save the values
  $PAGE_SIZE = $p_size;
  $KERNEL_SIZE = $k_size;
  $RAMDISK_SIZE = $r_size;
  $SECOND_SIZE = $s_size;
  ]

  sub dump_file {
  my ($infn, $outfn, $offset, $size) = @_;
  my $buf = undef;

  open INF, $infn or die "Could not open $infn: $!\n";
  open OUTF, ">$outfn" or die "Could not open $outfn: $!\n";

  binmode INF;
  binmode OUTF;

  seek(INF, $offset, 0) or die "Could not seek in $infn: $!\n";
  read(INF, $buf, $size) or die "Could not read $infn: $!\n";
  print OUTF $buf or die "Could not write $outfn: $!\n";

  close INF;
  close OUTF;
  ]

  ######################################################################
  ## Configuration Subroutines

  sub parse_cmdline {
  unless ($#ARGV == 0) {
  die "Usage: $SCRIPT boot.img\n";
  ]
  $IMAGE_FN = $ARGV[0];
  ]


}
