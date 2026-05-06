inherited frmSelPartilha: TfrmSelPartilha
  Left = 122
  Top = 166
  ActiveControl = medDataDe
  Caption = 'Sele'#231#227'o Partilha'
  ClientHeight = 163
  ClientWidth = 403
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  OnKeyPress = FormKeyPress
  PixelsPerInch = 96
  TextHeight = 13
  inherited Panel1: TPanel
    Top = 81
    Width = 403
    ExplicitTop = 81
    ExplicitWidth = 403
    inherited btnFecha: TBitBtn
      Caption = 'C&ancela'
      TabOrder = 2
    end
    inherited btnTela: TBitBtn
      Caption = 'C&onsulta'
      TabOrder = 0
      OnClick = btnTelaClick
    end
    inherited btnImp: TBitBtn
      Enabled = False
      TabOrder = 1
      Visible = False
    end
  end
  inherited Panel2: TPanel
    Width = 403
    Height = 81
    ExplicitWidth = 403
    ExplicitHeight = 81
    object Label1: TLabel
      Left = 110
      Top = 34
      Width = 76
      Height = 13
      Caption = 'M'#234's da Partilha:'
    end
    object medDataDe: TMaskEdit
      Left = 220
      Top = 30
      Width = 65
      Height = 21
      EditMask = '99/99/99;1;_'
      MaxLength = 8
      TabOrder = 0
      Text = '  /  /  '
      OnExit = medDataDeExit
    end
  end
end
