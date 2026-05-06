object frmTesteRequest: TfrmTesteRequest
  Left = 0
  Top = 0
  Caption = 'Teste Request Api'
  ClientHeight = 513
  ClientWidth = 703
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  Visible = True
  OnClose = FormClose
  PixelsPerInch = 96
  TextHeight = 13
  object Button1: TButton
    Left = 80
    Top = 160
    Width = 75
    Height = 25
    Caption = 'Button1'
    TabOrder = 0
    OnClick = Button1Click
  end
  object EditID: TEdit
    Left = 280
    Top = 176
    Width = 121
    Height = 21
    NumbersOnly = True
    TabOrder = 1
  end
  object Memo1: TMemo
    Left = 64
    Top = 288
    Width = 569
    Height = 169
    Lines.Strings = (
      '')
    TabOrder = 2
  end
  object RESTRequest1: TRESTRequest
    Client = RESTClient1
    Params = <>
    Response = RESTResponse1
    SynchronizedEvents = False
    Left = 128
    Top = 96
  end
  object RESTClient1: TRESTClient
    Accept = 'application/json, text/plain; q=0.9, text/html;q=0.8,'
    AcceptCharset = 'UTF-8, *;q=0.8'
    AcceptEncoding = 'identity'
    BaseURL = 'http://localhost:5001/api/selectML/1?query=SELECT * FROM CULTURA'
    ContentType = 'application/json'
    Params = <
      item
        ContentType = ctAPPLICATION_JSON
      end>
    HandleRedirects = True
    Left = 208
    Top = 48
  end
  object RESTResponse1: TRESTResponse
    ContentType = 'application/json'
    Left = 336
    Top = 112
  end
end
