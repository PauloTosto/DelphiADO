unit fFrmCadastro_Cliente;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.StdCtrls, Vcl.ComCtrls, Vcl.ExtCtrls,
  Vcl.Mask, Vcl.Buttons, Vcl.Grids, Vcl.DBGrids, ACBrBase, ACBrDFe, ACBrNFe,u_xml_Cliente;

type
  TfrmCadastro_Cliente = class(TForm)
    PageControl1: TPageControl;
    tsCliente: TTabSheet;
    GroupBox5: TGroupBox;
    Label12: TLabel;
    Label13: TLabel;
    lbInscEstadualDest: TLabel;
    lbInscSUFRAMA: TLabel;
    lbDocumentoDest: TLabel;
    lbEmailDest: TLabel;
    Edit2: TEdit;
    edInscEstadualDest: TEdit;
    edInscSUFRAMA: TEdit;
    cbTipoDocumentoDest: TComboBox;
    edDocumentoDest: TEdit;
    edEmailDest: TEdit;
    cbIsentoICMS: TCheckBox;
    GroupBox4: TGroupBox;
    Label3: TLabel;
    Label4: TLabel;
    Label5: TLabel;
    Label6: TLabel;
    Label7: TLabel;
    Label8: TLabel;
    Label9: TLabel;
    Label10: TLabel;
    Label11: TLabel;
    EdLogradouroDest: TEdit;
    edNumeroDest: TEdit;
    edComplementoDest: TEdit;
    EdBairroDest: TEdit;
    medCEPDest: TMaskEdit;
    cbUFDest: TComboBox;
    cbMunicipioDest: TComboBox;
    cbPaisDest: TComboBox;
    edTelefoneDest: TEdit;
    tsProduto: TTabSheet;
    GroupBox1: TGroupBox;
    lbCodigoProd: TLabel;
    lbDescricaoProd: TLabel;
    lbNCM: TLabel;
    lbExTipi: TLabel;
    lbUnComercial: TLabel;
    lbValorUnitComercial: TLabel;
    lbUnitTrib: TLabel;
    lbQuantTrib: TLabel;
    lbValorUNitTrib: TLabel;
    Label2: TLabel;
    Label15: TLabel;
    edCodigoProd: TEdit;
    edDescricaoProd: TEdit;
    edNCM: TEdit;
    edExTipi: TEdit;
    edUnComercial: TEdit;
    edValorUnitComercial: TEdit;
    Edit1: TEdit;
    edQuantTrib: TEdit;
    edValorUnitTrib: TEdit;
    edEAN: TEdit;
    edEANTrib: TEdit;
    Label1: TLabel;
    edtGenero: TEdit;
    GroupBox2: TGroupBox;
    GroupBox3: TGroupBox;
    DBGrid1: TDBGrid;
    sbIncluirICMS: TSpeedButton;
    sbDetalharICMS: TSpeedButton;
    sbExcluirICMS: TSpeedButton;
    tsTRansportadora: TTabSheet;
    GroupBox6: TGroupBox;
    Label14: TLabel;
    Label16: TLabel;
    Label17: TLabel;
    lbTipoDocTRansp: TLabel;
    edNomeTransp: TEdit;
    edIETRansp: TEdit;
    cbTipoDocTransp: TComboBox;
    edCNPJTRansp: TEdit;
    cbIsentoTRansp: TCheckBox;
    GroupBox7: TGroupBox;
    Label18: TLabel;
    Label23: TLabel;
    Label24: TLabel;
    edLogradouroTransp: TEdit;
    ComboBox1: TComboBox;
    ComboBox2: TComboBox;
    ACBrNFe1: TACBrNFe;
    Panel1: TPanel;
    sbfechar: TSpeedButton;
    sbExportar: TSpeedButton;
    sbExcluir: TSpeedButton;
    sbEditar: TSpeedButton;
    sbIncluir: TSpeedButton;
    Panel2: TPanel;
    procedure FormCreate(Sender: TObject);
    procedure sbIncluirClick(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  frmCadastro_Cliente: TfrmCadastro_Cliente;

implementation

{$R *.dfm}

procedure TfrmCadastro_Cliente.FormCreate(Sender: TObject);
var
SR: TSearchRec;
diretorio: string;
begin

 diretorio := 'C:\Notas Fiscais\Versao 3';



  // for i := 0 to Lista.Count - 1 do
  //  begin
    //  ACBrNFe1.NotasFiscais.LoadFromFile(ACBrNFe1.Configuracoes.Arquivos.PathNFe
   //     + '\' + Lista[i]);



  {
      if FindFirst(ACBrNFe1.Configuracoes.Arquivos.PathNFe + '\' + '*.XML',
      faAnyFile, SR) = 0 then}
   if FindFirst(diretorio + '\' + '*.XML',
      faAnyFile, SR) = 0 then

    begin

      repeat

        if SR.Attr <> 0 then
        begin
         // incremento := 0;
          if (POS('CLIENTE', SR.Name) <> 0) or
            (POS('-procEventoNfe', SR.Name) <> 0) then
          begin
           // if (POS('-procEventoNfe', SR.Name) <> 0) then
            //  incremento := 7;
     {       cUF := copy(SR.Name, incremento + 1, 2);
            aa := copy(SR.Name, incremento + 3, 2);
            mm := copy(SR.Name, incremento + 5, 2);
            cnpj := copy(SR.Name, incremento + 7, 14);
            modelo := copy(SR.Name, incremento + 21, 2);
            serie := copy(SR.Name, incremento + 23, 3);
            nf := copy(SR.Name, incremento + 26, 9);}

          end;
        end;
      until FindNext(SR) <> 0;

      FindClose(SR);

    end;

end;

procedure TfrmCadastro_Cliente.sbIncluirClick(Sender: TObject);
var
oclassxml :TClassXmlCliente;
begin
oclassxml :=TClassXmlCliente.Create('C:\Notas Fiscais\Versao 3');
//oclassxml.execute('CLIENTE',oclassxml.vtClientes);
oclassxml.execute('PRODUTO',oclassxml.vtProduto);
end;

end.
