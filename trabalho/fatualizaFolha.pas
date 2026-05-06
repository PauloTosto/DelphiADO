unit fatualizaFolha;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.StdCtrls, Vcl.ComCtrls, Vcl.Buttons,
  funcoes_trab_servidor, funcoes_uti, System.JSON, MetodoExposto, Vcl.ExtCtrls,
  AdoDb, AdoParsePt, funcoes_server;

type
  TFrmAtualizaFolha = class(TForm)
    sbConsulta: TSpeedButton;
    dtData1: TDateTimePicker;
    Label1: TLabel;
    rbMensalQuinzenal: TRadioGroup;
    rbServidorCliente: TRadioGroup;
    procedure sbConsultaClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
  private
    { Private declarations }
  public

    { Public declarations }
  end;

function DevolveFolhaSelecaoAtualizada(oString: TStrings; data1: TDate;
  tipo: string; oadodataset: TAdoDataSet): TAdoDataSet;

var
  FrmAtualizaFolha: TFrmAtualizaFolha;

implementation

uses U_dmadoFinan;
{$R *.dfm}

procedure TFrmAtualizaFolha.FormCreate(Sender: TObject);
begin
  dtData1.Date := UltimodiaMes(Date);
end;

procedure TFrmAtualizaFolha.sbConsultaClick(Sender: TObject);
var

  vcursor: TCursor;

  ano, mes, dia: word;
  ofolhaatualserver: TAtualizaFolha;
  ClassTeste: TServerMethods1Client;
  resultado: TJSONArray;
  i: integer;
  oJson: TJsonArray;
  inicio, fim :TdateTime;
  adoRetorno : TAdoDataSet;
  naograve : integer;
begin

  vcursor := Screen.cursor;
  Screen.cursor := CRHourGlass;

  // if (dataUltAtual = 0)  or (trunc(dataUltAtual) <> trunc(dtData1.DateTime)) or
  // (tipoUltAtual <> oAtualFOlha.Tipo) then
  try
    // if (not cbNaoAtualizar.Checked) then

    if dmadofinan.UD_APIMODO then
    begin
       naograve := 1;
       if (rbServidorCliente.ItemIndex = 1)  then
           naograve := 4;
       if (rbServidorCliente.ItemIndex = 2)  then
           naograve := 3;

       DecodeDate(dtData1.DateTime, ano, mes, dia);
       inicio := ENCodeDate(ano, mes, 1);
       fim := UltimodiaMes(dtData1.DateTime);

      oJson := TJsonArray.Create;
      oJson.Add('Inicio=' + formatdatetime('yyyy-mm-dd', inicio));
      oJson.Add('Fim=' + formatdatetime('yyyy-mm-dd', fim));
      oJson.Add('naograve=' + inttostr(naograve));
      oJson.Add('sp_numero=223');
      adoRetorno := TAdoDataSet.Create(nil);
      adoRetorno := Devolve_SP_SIMPLES(oJson,adoRetorno);
      IF (adoRetorno.FieldByName('RETORNO').AsInteger = 1)  THEN
      BEGIN
         ShowMessage('Atualização Folha e Custo OK!');
      END
      ELSE
      IF (adoRetorno.FieldByName('RETORNO').AsInteger = 2)  THEN
      BEGIN
         ShowMessage('Folha Já Gravada, anterior ao SQL SERVER');
      END
      ELSE
      IF (adoRetorno.FieldByName('RETORNO').AsInteger = 3)  THEN
      BEGIN
         ShowMessage('Folha Já Foi Gravada!!!!!');
      END
      ELSE

      IF (adoRetorno.FieldByName('RETORNO').AsInteger = 4)  THEN
      BEGIN
         ShowMessage('Só FOI ATUALIZADO O CUSTOFOLHA');
      END;
      IF (adoRetorno.FieldByName('RETORNO').AsInteger = 9)  THEN
      BEGIN
         ShowMessage('DISCREPÂNCIA ENTRE FOLHA GRAVADA E CUSTOFOLHA: MEXERAM NO CLTPONTO');
      END;




     // ELSE
     // IF (adoRetorno.FieldByName('RETORNO').AsInteger = 4)  THEN
     // BEGIN
       //  ShowMessage('Só FOI ATUALIZADO O CUSTOFOLHA');
     // END

    end
    else
    begin
      ofolhaatualserver := TAtualizaFolha.Create(self);
      try
        DecodeDate(dtData1.DateTime, ano, mes, dia);
        ofolhaatualserver.inicio := ENCodeDate(ano, mes, 1);
        ofolhaatualserver.fim := UltimodiaMes(dtData1.DateTime);
        ofolhaatualserver.DataDigitada := dtData1.DateTime;
        if (rbMensalQuinzenal.ItemIndex = 0) then
          ofolhaatualserver.tipo := ''
        else
          ofolhaatualserver.tipo := 'A';

        if (not dmadofinan.SqlConnection1.Connected) then
          dmadofinan.SqlConnection1.Connected := true;
        // versao local

        { try // versao local
          ofolhaatualserver.diretoriobase := DmAdoFinan.UD_MAPCLIENTE; //
          resultado := ofolhaatualserver.Gera_Arquivo
          (ofolhaatualserver.DataDigitada); // para teste local
          if resultado.Size > 0 then
          begin
          for i := 0 to resultado.Size - 1 do
          ShowMessage(resultado.Get(i).Value);
          end;
          except
          ShowMessage('Erro Atualização');
          end;
          Screen.cursor := vcursor;
          exit;
          // fim versao local
          // }

        ofolhaatualserver.diretoriobase := dmadofinan.UD_SERVER + '\' +
          dmadofinan.PATH_BASICO;
        ClassTeste := TServerMethods1Client.Create
          (dmadofinan.SqlConnection1.DBXConnection);
        try
          resultado := ClassTeste.AtualizeFolhaTrabalho
            (ofolhaatualserver.inicio, ofolhaatualserver.fim,
            ofolhaatualserver.DataDigitada, ofolhaatualserver.diretoriobase,
            ofolhaatualserver.tipo, false);
          i := dmadofinan.AtualizaQueries.IndexOf(uppercase('CLTFOLHA'));
          if (i > -1) then
            TAtualizaQueries(dmadofinan.AtualizaQueries.Objects[i])
              .atualizado := false;
          if resultado.Size > 0 then
          begin
            for i := 0 to resultado.Size - 1 do
              ShowMessage(resultado.Get(i).Value);
          end;
        except
          ShowMessage('Erro Atualização');
        end;
        // end;
      finally
        ofolhaatualserver.Destroy;
      end;
    end;
  finally

  end;

  Screen.cursor := vcursor;

end;

function DevolveFolhaSelecaoAtualizada(oString: TStrings; data1: TDate;
  tipo: string; oadodataset: TAdoDataSet): TAdoDataSet;
var

  ano, mes, dia: word;
  ofolhaatualserver: TAtualizaFolha;
  ClassTeste: TServerMethods1Client;
  resultado, ListaArray: TJSONArray;
  i: integer;
  jsonclass: ClassAdoParse;
  ojson: ClassAdoParse;
begin

  try
    result := oadodataset;

    begin
      ofolhaatualserver := TAtualizaFolha.Create(nil);
      try
        DecodeDate(data1, ano, mes, dia);
        ofolhaatualserver.inicio := ENCodeDate(ano, mes, 1);
        ofolhaatualserver.fim := UltimodiaMes(data1);
        ofolhaatualserver.DataDigitada := data1;
        ofolhaatualserver.tipo := tipo;
        if (not dmadofinan.SqlConnection1.Connected) then
          dmadofinan.SqlConnection1.Connected := true;

        try // versao local
          ofolhaatualserver.diretoriobase := dmadofinan.UD_MAPCLIENTE; //
          if oadodataset.Active then
            oadodataset.Active := false;
          for i := 0 to oString.Count - 1 do
          begin
            ofolhaatualserver.ListaSelecao.Add(oString[i]);

          end;

          resultado := ofolhaatualserver.Gera_Arquivo
            (ofolhaatualserver.DataDigitada); // para teste local
          ojson := ClassAdoParse.Create;
          resultado := ojson.AdoDataSettoJson
            (ofolhaatualserver.adocltfolhageral);

          if resultado.Size > 0 then
          begin
            for i := 0 to resultado.Size - 1 do
              ShowMessage(resultado.Get(i).Value);
          end;
        except
          ShowMessage('Erro Atualização');
        end;

        ListaArray := TJSONArray.Create;
        for i := 0 to oString.Count - 1 do
        begin
          ListaArray.Add(oString[i]);
        end;

        ofolhaatualserver.diretoriobase := dmadofinan.UD_SERVER + '\' +
          dmadofinan.PATH_BASICO;
        ClassTeste := TServerMethods1Client.Create
          (dmadofinan.SqlConnection1.DBXConnection);
        try
          resultado := ClassTeste.AtualizeFolhaTrabalhoSelecao
            (ofolhaatualserver.inicio, ofolhaatualserver.fim,
            ofolhaatualserver.DataDigitada, ofolhaatualserver.diretoriobase,
            ofolhaatualserver.tipo, ListaArray, false);
          result := jsonclass.JSontoAdoDataSet(oadodataset, resultado);
          { if resultado.Size > 0 then
            begin
            for I := 0 to resultado.Size-1 do
            ShowMessage(resultado.Get(i).Value);
            end; }
        except
          ShowMessage('Erro Atualização');
        end;
        // end;
      finally
        ofolhaatualserver.Destroy;
      end;
    end;
  finally

  end;

end;

end.
