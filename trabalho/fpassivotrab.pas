unit fpassivotrab;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, Db, ExtCtrls,
  //DBfuncoes,
  StdCtrls, Buttons,
  OleServer, ExcelXP, variants, // DbTables,Funcoes,,funcoespesq,Funcoes_trab
  ADODB, funcoes_server, DBXJSON, funcoes_uti, funcoes_conversao,
  funcoes_trab_cliente, System.DateUtils, funcoes_check, Vcl.DBGrids,
  Vcl.ComCtrls,ntableAdo,funcoes_excel,eventos_finan;

type
  TFrmPassivoTrabalhista = class(TForm)
    Panel1: TPanel;
    Panel3: TPanel;
    SpeedButton1: TSpeedButton;
    SpeedButton2: TSpeedButton;
    Panel2: TPanel;
    ExcelApplication1: TExcelApplication;
    OpenDialog1: TOpenDialog;
    DBGrid1: TDBGrid;
    DataSource1: TDataSource;
    dtdata1: TDateTimePicker;
    Label2: TLabel;
    SaveDialog1: TSaveDialog;
    sbTotal: TStatusBar;
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure SpeedButton2Click(Sender: TObject);
    private
      { Private declarations }
      oFiltro : TAdoFiltroEspecial;
      procedure CalculeCampos(DataSet: TDataSet);
      procedure CalculeFeriasProp(DataSet : TDataSet;tnovadata:TDateTime);
      procedure Montegrids;
    public
      { Public declarations }
      DataMes: TDateTime;
      oAtualFolha: TAtualizaFolha_Cliente;
      adoFeriasAquisicao: TAdoDataSet;


  end;

var
  FrmPassivoTrabalhista: TFrmPassivoTrabalhista;

implementation

uses u_dmadofinan;

{$R *.dfm}


procedure TFrmPassivoTrabalhista.FormCreate(Sender: TObject);
begin
  oAtualFolha := TAtualizaFolha_Cliente.Create(self);
  oAtualFolha.diretoriobase := dmadofinan.PATH_BASICO;

  oAtualFolha.Gera_Arquivo();
  oAtualFolha.TabCodigo := oAtualFolha.Enche_TabCodigo;

end;

procedure TFrmPassivoTrabalhista.FormDestroy(Sender: TObject);
begin
  oAtualFolha.Destroy;
end;


procedure TFrmPassivoTrabalhista.SpeedButton1Click(Sender: TObject);
var
  AdoCltCad: TAdoDataSet;
  ano, mes, dia: word;
  datastring: string;
  tnovadata, data1: TDateTime;
  velhocursor : TCursor;
  i : integer;
begin
  velhocursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  DBGrid1.Visible := false;
  sbTotal.Visible := false;
  DataMes := dtdata1.Date;
  oAtualFolha.salmin := oAtualFolha.Valor_SalMin(DataMes);
  oAtualFolha.Fgts := oAtualFolha.Valor_TaxaFgts(DataMes);
  adoFeriasAquisicao := TAdoDataSet.Create(self);
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftString;
      Size := 4;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'NOMECAD';
      DataType := ftString;
      Size := 40;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'SALBASE';
      DataType := ftBCD;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'MEDIA';
      DataType := ftBCD;
    end;

  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'ADMI';
      DataType := ftDate;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;

  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'CENTRO';
      DataType := ftString;
      Size := 4;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftString;
      Size := 2;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'AQUIS_FIM';
      DataType := ftDate;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'AQUIS_INI';
      DataType := ftDate;
    end;

  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'FALTAS';
      DataType := ftInteger;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'LIMITEDEGOZO';
      DataType := ftDate;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'CARTTRAB';
      DataType := ftString;
      Size := 11;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'SERIE';
      DataType := ftString;
      Size := 8;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'NUMERO';
      DataType := ftBCD;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'DIASFE';
      DataType := ftInteger;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'DIASABONO';
      DataType := ftInteger;
    end;

  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'VLR';
      DataType := ftBCD;
    end;

  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'TERCVLR';
      DataType := ftBCD;
    end;

  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'VLRABONO';
      DataType := ftBCD;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'SALCONT';
      DataType := ftBCD;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPO';
      DataType := ftString;
      Size := 1;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'FEPROP';
      DataType := ftBCD;
    end;
   with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'FERIASVENC';
      DataType := ftBoolean;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'MESESADMI';
      DataType := ftBCD;
    end;
  with adoFeriasAquisicao.FieldDefs.AddFieldDef do
    begin
      Name := 'VLRFGTS';
      DataType := ftBCD;
    end;



  adoFeriasAquisicao.CreateDataSet;

  oFiltro := TAdoFiltroEspecial.Create(self);
    with oFiltro  do
  begin
     oTable := adoFeriasAquisicao;
     DBGrid := DBGrid1;                //'tbl1Ferias';
  end;
  DataSource1.Dataset := oFiltro.oTable;
  DBGrid1.DataSource := DataSource1;
  oFiltro.sbTotal := sbTotal;
  Montegrids;
  oFiltro.ConfigureDBGrid;

  with oFiltro do
 begin
      for i := 0 to Campos.Count - 1 do
         if Campos.Soma[i] then
            Campos.Total[i] := 0;
   //  otable.DisableControls;

 end;


  AdoCltCad := TAdoDataSet.Create(self);

  DecodeDate(DataMes, ano, mes, dia);
  dia := 1;
  data1 := EncodeDate(ano, mes, dia);

  datastring := '  (alltrim(dtos(admi)) <> '''') AND  ' + ' ( ADMI < CTOD(''' +
    FormatDateTime('mm/dd/yyyy', DataMes) + ''') ) ' +
    ' AND (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
    + '  (substr(dtos(cltcad.demi), 1, 8) >= ''' + FormatDateTime('yyyymmdd',
    DataMes) + ''')) ';

  AdoCltCad := DevolveQuery('SELECT * FROM CLTCAD WHERE ' + datastring +
    ' ORDER BY NOMECAD', dmadofinan.PATH_TRABALHO, '', AdoCltCad);

  with AdoCltCad do
    begin
      while (not eof) do
        begin
          // Pesquisar os afastados
          // P1/O1  = ultimo dia trabalhado  ( + 1 + 15) a partir do 16 comeca contar o periododeafast
          // z1 = ultimo dia afastamento ... // com seis meses (no dia da data de anive´rsário (já perdeu a antiga data de aquisiçao))
          //
          // adquire nova data de aquis um dia após a volta..data de retorno ao trabalho
          // U3 Continua como se fosse P1
          tnovadata := oAtualFolha.PassivoNovaDataAquis(FieldbyName('CODCAD').AsString,
            FieldbyName('ADMI').asDateTime, DataMes);
          ///

          //if not(tnovadata > DataMes) then
            //begin
              adoFeriasAquisicao.Insert;
              adoFeriasAquisicao.FieldbyName('nomecad').AsString :=
                FieldbyName('NOMECAD').AsString;
              adoFeriasAquisicao.FieldbyName('cod').AsString :=
                FieldbyName('CODCAD').AsString;
              adoFeriasAquisicao.FieldbyName('salbase').Value :=
                FieldbyName('SALBASE').Value;
              adoFeriasAquisicao.FieldbyName('admi').Value :=
                FieldbyName('ADMI').Value;
              adoFeriasAquisicao.FieldbyName('centro').AsString :=
                FieldbyName('GLECAD').AsString;
              adoFeriasAquisicao.FieldbyName('setor').AsString :=
                SetorAtual(adoFeriasAquisicao.FieldbyName('centro').AsString);
              adoFeriasAquisicao.FieldbyName('CARTTRAB').AsString :=
                FieldbyName('CARTTRAB').AsString;
              adoFeriasAquisicao.FieldbyName('SERIE').AsString :=
                FieldbyName('SERIE').AsString;
              adoFeriasAquisicao.FieldbyName('NUMERO').AsString :=
                FieldbyName('NUMERO').AsString;
              if not(tnovadata > DataMes) then
              begin
                 adoFeriasAquisicao.FieldbyName('aquis_fim').Value := tnovadata;
                 adoFeriasAquisicao.FieldbyName('FALTAS').AsInteger := 0;
                 adoFeriasAquisicao.FieldbyName('FALTAS').AsInteger :=
                    oAtualFolha.FaltasInJustificadas(UmAnoaMenos(tnovadata) + 1,
                     tnovadata, adoFeriasAquisicao.FieldbyName('cod').AsString);
                  adoFeriasAquisicao.FieldbyName('limitedegozo').asDateTime :=
                    UmAnoamais(tnovadata + 1);
                  adoFeriasAquisicao.FieldbyName('limitedegozo').asDateTime :=
                   (adoFeriasAquisicao.FieldbyName('limitedegozo')
                    .asDateTime - 30);
                   adoFeriasAquisicao.FieldbyName('FERIASVENC').asBoolean := true;
              end
              else
              begin
                 adoFeriasAquisicao.FieldbyName('FERIASVENC').asBoolean := false;
                 adoFeriasAquisicao.FieldbyName('aquis_fim').Value := tnovadata;
                // adoFeriasAquisicao.FieldbyName('FALTAS').AsInteger :=
                  //  oAtualFolha.FaltasInJustificadas(UmAnoaMenos(tnovadata) + 1,
                    // DATAMES, adoFeriasAquisicao.FieldbyName('cod').AsString);

              end;
              adoFeriasAquisicao.Post;

           // end;
          next;
        end;

    end;

  adoFeriasAquisicao.First;
  while not adoFeriasAquisicao.eof do
    begin
      adoFeriasAquisicao.Edit;

      adoFeriasAquisicao.FieldbyName('AQUIS_INI').asDateTime :=
        (UmAnoaMenos(adoFeriasAquisicao.FieldbyName('AQUIS_FIM')
        .asDateTime) + 1);



      adoFeriasAquisicao.FieldbyName('SALBASE').asFloat :=
        oAtualFolha.CalcSalbase(adoFeriasAquisicao.FieldbyName('COD').AsString,

        adoFeriasAquisicao.FieldbyName('SALBASE').asFloat,
        adoFeriasAquisicao.FieldbyName('ADMI').asDateTime, DataMes);

      adoFeriasAquisicao.FieldbyName('MESESADMI').asFloat :=
           MonthsBetween(DataMes,adoFeriasAquisicao.FieldbyName('ADMI').asDateTime)+1;



      // ferias proporcionais somente...
      if (not adoFeriasAquisicao.FieldbyName('FERIASVENC').asBoolean) then
      begin
           adoFeriasAquisicao.FieldbyName('MEDIA').asFloat :=
        oAtualFolha.CalcSalMedio(adoFeriasAquisicao.FieldbyName('COD').AsString,
        adoFeriasAquisicao.FieldbyName('AQUIS_INI').asDateTime,
        DATAMES,
        adoFeriasAquisicao.FieldbyName('SALBASE').asFloat) +
        adoFeriasAquisicao.FieldbyName('SALBASE').asFloat;

        adoFeriasAquisicao.FieldbyName('VLRFGTS').asFloat :=
          ptRound(adoFeriasAquisicao.FieldbyName('MESESADMI').asFloat *
           ( adoFeriasAquisicao.FieldbyName('MEDIA').asFloat * 0.08),2);



         CalculeFeriasProp(adoFeriasAquisicao,adoFeriasAquisicao.FieldByName('Aquis_fim').AsDateTime);
         adoFeriasAquisicao.Post;

         FuncaoSoma(oFiltro.Campos,oFiltro.oTable,false);
         adoFeriasAquisicao.next;
         continue;
      end;

      adoFeriasAquisicao.FieldbyName('MEDIA').asFloat :=
        oAtualFolha.CalcSalMedio(adoFeriasAquisicao.FieldbyName('COD').AsString,
        adoFeriasAquisicao.FieldbyName('AQUIS_INI').asDateTime,
        adoFeriasAquisicao.FieldbyName('AQUIS_FIM').asDateTime,
        adoFeriasAquisicao.FieldbyName('SALBASE').asFloat) +
        adoFeriasAquisicao.FieldbyName('SALBASE').asFloat;

               adoFeriasAquisicao.FieldbyName('VLRFGTS').asFloat :=
          ptRound(adoFeriasAquisicao.FieldbyName('MESESADMI').asFloat *
           ( adoFeriasAquisicao.FieldbyName('MEDIA').asFloat * 0.08),2);


      adoFeriasAquisicao.FieldbyName('DATA').Value := DataMes;

      adoFeriasAquisicao.FieldbyName('DIASFE').AsInteger :=
        DireitoFerias_Faltas(adoFeriasAquisicao.FieldbyName('FALTAS')
        .AsInteger);
      adoFeriasAquisicao.FieldbyName('TIPO').AsString := 'M';

      // FieldByName('GOZO_INI').asDateTime := PrimeiroDiaMes(DataMes);
      // FieldByName('GOZO_FIM').asDateTime :=  (FieldByName('GOZO_INI').asDateTime + 30)-1;
      adoFeriasAquisicao.FieldbyName('DIASABONO').AsInteger := 0;
      tnovadata := adoFeriasAquisicao.FieldByName('AQUIS_FIM').AsDateTime;
      tnovadata := UmAnoaMais(tnovadata + 1)-1 ;

      CalculeCampos(adoFeriasAquisicao);
      CalculeFeriasProp(adoFeriasAquisicao,tnovadata);
      adoFeriasAquisicao.Post;
      FuncaoSoma(oFiltro.Campos,oFiltro.oTable,false);
      adoFeriasAquisicao.next;

    end;
  Screen.Cursor := velhoCursor;
  DBGrid1.Visible := true;
  sbTotal.Visible := true;
  ofiltro.ColocaTotal;
  DataSource1.DataSet := adoFeriasAquisicao;
  {

    procedure TFrmFerias.CalculeCampos(DataSet: TDataSet);


  }

end;

procedure TFrmPassivoTrabalhista.SpeedButton2Click(Sender: TObject);
begin
if (adoFeriasAquisicao = nil) then exit;
if adoFeriasAquisicao.RecordCount < 1 then exit;

GenericoExportaExcel(adoFeriasAquisicao,dbGrid1,SaveDialog1,ExcelApplication1);
end;

procedure TFrmPassivoTrabalhista.CalculeCampos(DataSet: TDataSet);
var
  tbase: double;
  tdepend: integer;
  tsalfam: double;
  tsalbase, tsalmed, tvlrabonosimples: double;
  fatorDiasFerias, tinss: double;
  diasgozoferias: double;
  // tbeforepost : TDataSetNotifyEvent;
begin

  with DataSet do
    begin
      if (FieldbyName('SALBASE').isNull and FieldbyName('Media').isNull) then
        begin
          FieldbyName('Vlr').Value := 0;
          FieldbyName('TercVlr').Value := 0;
          FieldbyName('VlrAbono').Value := 0;
          FieldbyName('SalCont').Value := 0;
          exit;
        end;

      if (FieldbyName('TIPO').AsString) <> '' then
        begin
          if (FieldbyName('MEDIA').isNull) or (FieldbyName('MEDIA').Value = 0)
          then
            tbase := 0
          else
            tbase := FieldbyName('MEDIA').asFloat;
        end
      else
        begin
          if (FieldbyName('SALBASE').isNull) or
            (FieldbyName('SALBASE').Value = 0) then
            tbase := 0
          else
            tbase := FieldbyName('SALBASE').asFloat;
        end;

      fatorDiasFerias := DireitoFerias_Faltas(FieldbyName('FALTAS').AsInteger);
      // FieldByName('DIASFE').asInteger;

      tbase := ptRound(tbase * (fatorDiasFerias / 30), 2);

      tvlrabonosimples := 0;

      if FieldbyName('DIASABONO').isNull then
        begin
          FieldbyName('Vlr').Value := tbase;
          FieldbyName('TercVlr').Value := ptRound(tbase / 3, 2);
          FieldbyName('VlrAbono').Value := 0;
        end
      else
        begin
          FieldbyName('Vlr').Value :=
            ptRound(tbase * ((30 - FieldbyName('DIASABONO').Value) / 30), 2);
          FieldbyName('TercVlr').Value :=
            ptRound(FieldbyName('Vlr').Value / 3, 2);
          FieldbyName('VlrAbono').Value :=
            ptRound(tbase * (FieldbyName('DIASABONO').Value / 30), 2);
          tvlrabonosimples := FieldbyName('VlrAbono').Value;
          FieldbyName('VlrAbono').Value := FieldbyName('VlrAbono').Value +
            ptRound((FieldbyName('VlrAbono').Value / 3), 2);
        end;

      FieldbyName('SalCont').Value := FieldbyName('Vlr').Value +
        FieldbyName('TercVlr').Value;
      calculeferiasProp(dataset,UmAnoaMais(FieldbyName('AQUIS_FIM').asDateTime + 1)-1 );

      { tdepend := oAtualFOlha.Pesquise_Dep(FieldbyName('COD').asString,Fieldbyname('GOZO_FIM').asDateTime);  // pg_110b.prg
        IF tdepend > 0 then
        begin
        if (Fieldbyname('GOZO_INI').asDateTime >= strtodate('04/01/2009') ) then
        FieldbyName('Salfam').Value :=  oAtualfolha.Calc_SalFam(Fieldbyname('GOZO_FIM').asDateTime,FieldbyName('SalCont').Value+tvlrabonosimples,tdepend)
        else
        FieldbyName('Salfam').Value :=  oAtualfolha.Calc_SalFam(Fieldbyname('GOZO_FIM').asDateTime,FieldbyName('SalCont').Value,tdepend);
        end
        else
        FieldbyName('Salfam').Value := 0;

        FieldbyName('INSS').Value :=  oAtualfolha.CalcINSS(Fieldbyname('GOZO_FIM').asDateTime,FieldbyName('SalCont').Value);
        tinss := FieldbyName('INSS').Value;

        FieldbyName('IRF').Value :=  oAtualfolha.CalcIRF(Fieldbyname('COD').asString,Fieldbyname('GOZO_FIM').asDateTime,FieldbyName('SalCont').Value,tinss);

        FieldbyName('VlrLiq').Value := FieldbyName('SalCont').Value + FieldbyName('VlrAbono').Value +
        FieldbyName('Salfam').Value - FieldbyName('INSS').Value - FieldbyName('IRF').Value;


        if  not ((FieldbyName('SalCont').isnull ) or  (FieldbyName('DATA').isnull )) then
        FieldbyName('FGTS').Value :=  oAtualFolha.Valor_FGts(FieldbyName('SalCont').Value,FieldByName('DATA').value);

        FieldbyName('EDUC').value :=  ptRound(0.025 * (FieldbyName('VLR').value + FieldbyName('TERCVLR').value ),2);
        FieldbyName('TERC').value :=  ptRound(0.002 * (FieldbyName('VLR').value + FieldbyName('TERCVLR').value ),2);
      }
    end;
end;
procedure TFrmPassivoTrabalhista.CalculeFeriasProp(DataSet: TDataSet;tnovadata:TDateTime);
var

contferias,faltas,meiomes,nper : integer;
aquis_ini,aquis_fim,tinicioaquis,datarascunho : TDateTime;
salmed_fer,SALMED_PRO,fERIASPROP,fatorDiasFerias,feriasterc : double;
ano,mes,dia,ano2,mes2,dia2 : word;
DIAS : integer;
begin
      fERIASPROP := 0;
      with DataSet do
      begin
    //  tnovadata := FieldByName('AQUIS_FIM').AsDateTime;
    //  tnovadata := UmAnoaMais(tnovadata + 1)-1 ;
     // salmed_fer := FieldByName('MEDIA').AsFloat;
      contferias := 0;
//          if (fieldbyname('COD').asString = '8347')  then
  //           MeioMes := 15;

          MeioMes := 15;
          nper := 0;
          //
          //
          if (tnovadata >= DataMEs) // or (contaviso > 0)
          then
            begin
              tinicioaquis := UmAnoaMenos(tnovadata) + 1;
              DecodeDate(DATAMES, Ano, Mes, Dia);
              DIAS := Dia*8;
              // verifica se houve afastamento OBSSEFIP (INSS) e
              // como afeta este periodo

              if Mes = 2 then
                MeioMes := 14;
              // inicio da aquis
              DecodeDate(tinicioaquis, ano2, mes2, dia2);

              nper := ((Ano - ano2) * 12); // numero meses entre anos

              nper := nper + (Mes - mes2);
              // mes da demição - mes do inicio do periodo aquis
              if (Dia < dia2) then
                // se o dia da demisão é menor que o dia do inicio do periodo,ouseja, não completou um mes...
                begin
                  datarascunho := CheckDataValida(Ano, Mes - 1, dia2);

                  if (DaysBetween(DATAMES, datarascunho) < MeioMes) then
                    begin
                      nper := nper - 1;

                    end;
                end
              else if (((Dia - dia2) + 1) >= MeioMes) then
                begin
                  if trunc(DIAS / 8) >= MeioMes then
                    begin
                      nper := nper + 1;

                    end;
                end;
          //    objResc.MMFERIASPROP := nper;

             SALMED_PRO :=  FieldByName('MEDIA').AsFloat;
                {SALMED_PRO := oAtualFolha.CalcSalMedio
                  (FieldByName('COD').AsString, tinicioaquis,
                  DATAMES, FieldbyName('SALBASE').asFloat) +
                  FieldbyName('SALBASE').asFloat;}

              FERIASPROP :=
                ptRound((SALMED_PRO * nper) / 12, 2);

              faltas := oAtualFolha.FaltasInJustificadas(tinicioaquis,
                DataMes, FieldByName('COD').AsString);

              fatorDiasFerias := DireitoFerias_Faltas(faltas);

              FeriasProp :=
                ptRound(FERIASPROP * (fatorDiasFerias / 30), 2);
              FERIASTERC :=
              ptRound(FERIASPROP / 3, 2);
              FieldbyName('FEPROP').AsFloat := feriasprop+feriasterc;

            end;

      end;
end;

procedure TFrmPassivoTrabalhista.Montegrids;
begin

  with oFiltro do
    begin

      Campos.Clear;
      Campos.AddValores('COD', 'Codigo', 6, false, 0);
      Campos.AddValores('NOMECAD', 'Nome Trabalhador', 55, false, 0);
      Campos.AddValores('SETOR', 'Peq.Emp.', 6, false, 0);
 //     Campos.AddValores('CENTRO', 'C.R.', 6, false, 0);
      Campos.AddValores('ADMI', 'Admissao', 10, false, 0);
      Campos.AddValores('AQUIS_INI', 'Inicio Aquis', 10, false, 0);
      Campos.AddValores('AQUIS_FIM', 'Fim Aquis', 10, false, 0);
      Campos.AddValores('SALBASE', 'Salario Base', 12, false, 0);
      Campos.AddValores('MEDIA', 'Sal. Medio', 12, false, 0);
      Campos.AddValores('SALCONT', 'Vlr Ferias Venc.', 12, true, 0);
      Campos.AddValores('FEPROP', 'Ferias Prop.', 12, true, 0);
      Campos.AddValores('MESESADMI', 'Meses Fgts', 12, false, 0);
      Campos.AddValores('VLRFGTS', 'Fgts Projetado', 12, true, 0);
    end;

end;


end.
