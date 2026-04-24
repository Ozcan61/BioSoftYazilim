unit Hepsiburada_Advanced;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, DB, ADODB, ComCtrls, ExtCtrls, StdCtrls, Buttons, Grids, DBGrids,
  DelphiZXingQRCode, Printers, Clipbrd, Spin, CheckLst;

type
  { Alan seçimi için record yapısı }
  TFieldSelection = record
    FieldName: string;
    DisplayName: string;
    FontSize: Integer;
    FontColor: TColor;
    Bold: Boolean;
  end;

  TForm35 = class(TForm)
    { Ana Paneller }
    Panel1: TPanel;
    Panel2: TPanel;
    Splitter1: TSplitter;
    
    { Status Bar }
    StatusBar1: TStatusBar;
    
    { Sol Panel - Veritabanı ve Ayarlar }
    GroupBoxVeriTabani: TGroupBox;
    LabelStokKodu: TLabel;
    EditStokKodu: TEdit;
    BtnStokAra: TButton;
    DBGrid1: TDBGrid;
    
    GroupBoxAlanlar: TGroupBox;
    CheckListBoxAlanlar: TCheckListBox;
    LabelIzleme: TLabel;
    
    { Sağ Panel - Etiket Tasarımı }
    GroupBoxEtiketTasarimi: TGroupBox;
    LabelEnBoy: TLabel;
    LabelEn: TLabel;
    EditEn: TEdit;
    LabelBoy: TLabel;
    EditBoy: TEdit;
    BtnEtiketOlustur: TButton;
    BtnTemizle: TButton;
    
    { Yazı Ayarları }
    GroupBoxYaziAyarlari: TGroupBox;
    LabelFont: TLabel;
    ComboBoxFont: TComboBox;
    LabelBoyut: TLabel;
    SpinEditBoyut: TSpinEdit;
    CheckBoxBold: TCheckBox;
    LabelRenk: TLabel;
    ComboBoxRenk: TComboBox;
    BtnYaziGuncelle: TButton;
    
    { Butonlar }
    GroupBoxIslemler: TGroupBox;
    BtnYazdir: TButton;
    BtnResimKaydet: TButton;
    BtnKopyala: TButton;
    BtnKapat: TBitBtn;
    
    { Izgara }
    CheckBoxIzgara: TCheckBox;
    
    { Veritabanı Bileşenleri }
    StokBarkod: TADOQuery;
    DataSource1: TDataSource;
    ADOConnection1: TADOConnection;
    
    { Olaylar }
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure BtnStokAraClick(Sender: TObject);
    procedure DBGrid1DblClick(Sender: TObject);
    procedure CheckListBoxAlanlarClickCheck(Sender: TObject);
    procedure BtnEtiketOlusturClick(Sender: TObject);
    procedure BtnTemizleClick(Sender: TObject);
    procedure BtnYaziGuncelleClick(Sender: TObject);
    procedure BtnYazdirClick(Sender: TObject);
    procedure BtnResimKaydetClick(Sender: TObject);
    procedure BtnKopyalaClick(Sender: TObject);
    procedure BtnKapatClick(Sender: TObject);
    procedure CheckBoxIzgaraClick(Sender: TObject);
    
    { Sürükleme Olayları }
    procedure ItemMouseDown(Sender: TObject; Button: TMouseButton;
      Shift: TShiftState; X, Y: Integer);
    procedure ItemMouseMove(Sender: TObject; Shift: TShiftState; X, Y: Integer);
    procedure ItemMouseUp(Sender: TObject; Button: TMouseButton;
      Shift: TShiftState; X, Y: Integer);
    
  private
    { Etiket Yönetimi }
    FEtiketEn: Integer;
    FEtiketBoy: Integer;
    FBackgroundPanel: TPanel;
    FSecilenAlanlar: TStringList;
    
    { Sürükleme }
    FSuruklenen: TControl;
    FSuruklemeBaslangicX: Integer;
    FSuruklemeBaslangicY: Integer;
    FSuruklemeAktif: Boolean;
    
    { Veritabanı }
    FMevcutKayit: TClientDataset;
    
    procedure SetupDatabase;
    procedure LoadFieldList;
    procedure CreateLabelItems;
    procedure AddLabelItem(const FieldName, DisplayText: string;
      FontSize: Integer; FontColor: TColor; Bold: Boolean);
    procedure CreateQRCode(var Bitmap: TBitmap; Data: string; Size: Integer);
    procedure UpdateAllLabels;
    procedure ClearBackground;
    procedure DrawGrid;
    procedure ApplyTextStyle(Panel: TPanel);
    
  public
    { Public Deklarasyonları }
  end;

var
  Form35: TForm35;

implementation

uses NetsisRaporMenu;

{$R *.dfm}

{ ============================================================================
  BAŞLATMA VE KAPATMA
  ============================================================================ }

procedure TForm35.FormCreate(Sender: TObject);
begin
  try
    { Başlangıç Değerleri }
    FSecilenAlanlar := TStringList.Create;
    EditEn.Text := '600';
    EditBoy.Text := '400';
    
    { ComboBox Ayarları }
    ComboBoxFont.Items.Clear;
    ComboBoxFont.Items.Add('Arial');
    ComboBoxFont.Items.Add('Tahoma');
    ComboBoxFont.Items.Add('Verdana');
    ComboBoxFont.Items.Add('Courier New');
    ComboBoxFont.ItemIndex := 0;
    
    ComboBoxRenk.Items.Clear;
    ComboBoxRenk.Items.Add('Siyah');
    ComboBoxRenk.Items.Add('Kırmızı');
    ComboBoxRenk.Items.Add('Mavi');
    ComboBoxRenk.Items.Add('Yeşil');
    ComboBoxRenk.Items.Add('Gri');
    ComboBoxRenk.Items.Add('Beyaz');
    ComboBoxRenk.ItemIndex := 0;
    
    { Spin Edit Ayarları }
    SpinEditBoyut.MinValue := 8;
    SpinEditBoyut.MaxValue := 48;
    SpinEditBoyut.Value := 12;
    
    { CheckBox Ayarları }
    CheckBoxBold.Checked := True;
    CheckBoxIzgara.Checked := True;
    
    { Panel Ayarları }
    Panel1.BevelOuter := bvLowered;
    Panel1.Color := clBtnFace;
    Panel2.BevelOuter := bvLowered;
    Panel2.Color := clBtnFace;
    
    { Status Bar }
    StatusBar1.Panels[0].Text := 'Hazır';
    StatusBar1.Panels[1].Text := 'X:0 Y:0';
    
    { Veritabanı Bağlantısı }
    SetupDatabase;
    LoadFieldList;
    
  except
    on E: Exception do
      ShowMessage('Başlatma Hatası: ' + E.Message);
  end;
end;

procedure TForm35.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  try
    ClearBackground;
    if Assigned(FSecilenAlanlar) then
      FSecilenAlanlar.Free;
    if Assigned(FMevcutKayit) then
      FMevcutKayit.Free;
    
    Form35.Hide;
    if Assigned(Form11) then
      Form11.Show;
  except
    { Sessizce kapat }
  end;
  
  Action := caFree;
end;

{ ============================================================================
  VERITABANI İŞLEMLERİ
  ============================================================================ }

procedure TForm35.SetupDatabase;
begin
  try
    if not Assigned(ADOConnection1) then
    begin
      ShowMessage('Veritabanı bağlantısı ayarlanmadı!');
      Exit;
    end;
    
    StokBarkod.Connection := ADOConnection1;
    DataSource1.DataSet := StokBarkod;
    
    { Başlangıç Sorgusu }
    StokBarkod.Close;
    StokBarkod.SQL.Clear;
    StokBarkod.SQL.Text :=
      'SELECT DISTINCT ' +
      'ST.STOK_KODU, ST.STOK_ADI, ' +
      'ST.SATIS_FIAT1, ST.SATIS_FIAT2, ST.SATIS_FIAT3, ST.SATIS_FIAT4, ' +
      'ST.ALIS_FIAT1, ST.ALIS_FIAT2, ST.ALIS_FIAT3, ST.ALIS_FIAT4, ' +
      'SE.BARKOD1, SE.BARKOD2, SE.BARKOD3, ' +
      'SE.KULL1N, SE.KULL2N, SE.KULL3N, SE.KULL4N, ' +
      'SE.KULL5N, SE.KULL6N, SE.KULL7N, SE.KULL8N, ' +
      'SE.KULL1S, SE.KULL2S, SE.KULL3S, SE.KULL4S, ' +
      'SE.KULL5S, SE.KULL6S, SE.KULL7S, SE.KULL8S ' +
      'FROM TBLSTSABIT ST ' +
      'LEFT JOIN TBLSTSABITEK SE ON SE.STOK_KODU = ST.STOK_KODU ' +
      'ORDER BY ST.STOK_KODU';
    
    StokBarkod.Open;
    StatusBar1.Panels[0].Text := Format('Veritabanı: %d kayıt yüklendi', [StokBarkod.RecordCount]);
    
  except
    on E: Exception do
      StatusBar1.Panels[0].Text := 'Veritabanı Hatası: ' + E.Message;
  end;
end;

procedure TForm35.LoadFieldList;
var
  i: Integer;
  FieldNames: array[0..27] of string = (
    { Temel Bilgiler }
    'STOK_KODU', 'STOK_ADI',
    { Satış Fiyatları }
    'SATIS_FIAT1', 'SATIS_FIAT2', 'SATIS_FIAT3', 'SATIS_FIAT4',
    { Alış Fiyatları }
    'ALIS_FIAT1', 'ALIS_FIAT2', 'ALIS_FIAT3', 'ALIS_FIAT4',
    { Barkodlar }
    'BARKOD1', 'BARKOD2', 'BARKOD3',
    { Kullanım Notları }
    'KULL1N', 'KULL2N', 'KULL3N', 'KULL4N', 'KULL5N', 'KULL6N', 'KULL7N', 'KULL8N',
    { Kullanım Satışı }
    'KULL1S', 'KULL2S', 'KULL3S', 'KULL4S', 'KULL5S', 'KULL6S', 'KULL7S', 'KULL8S'
  );
begin
  CheckListBoxAlanlar.Clear;
  
  { Alan listesini yükle }
  for i := 0 to High(FieldNames) do
  begin
    CheckListBoxAlanlar.Items.Add(FieldNames[i]);
    { İlk üç alan varsayılan olarak seçili }
    if i < 3 then
      CheckListBoxAlanlar.Checked[i] := True;
  end;
  
  LabelIzleme.Caption := Format('Seçili Alanlar: %d', [3]);
end;

procedure TForm35.BtnStokAraClick(Sender: TObject);
begin
  if EditStokKodu.Text = '' then
  begin
    SetupDatabase;
    Exit;
  end;
  
  try
    StokBarkod.Close;
    StokBarkod.SQL.Clear;
    StokBarkod.SQL.Text :=
      'SELECT DISTINCT ' +
      'ST.STOK_KODU, ST.STOK_ADI, ' +
      'ST.SATIS_FIAT1, ST.SATIS_FIAT2, ST.SATIS_FIAT3, ST.SATIS_FIAT4, ' +
      'ST.ALIS_FIAT1, ST.ALIS_FIAT2, ST.ALIS_FIAT3, ST.ALIS_FIAT4, ' +
      'SE.BARKOD1, SE.BARKOD2, SE.BARKOD3, ' +
      'SE.KULL1N, SE.KULL2N, SE.KULL3N, SE.KULL4N, ' +
      'SE.KULL5N, SE.KULL6N, SE.KULL7N, SE.KULL8N, ' +
      'SE.KULL1S, SE.KULL2S, SE.KULL3S, SE.KULL4S, ' +
      'SE.KULL5S, SE.KULL6S, SE.KULL7S, SE.KULL8S ' +
      'FROM TBLSTSABIT ST ' +
      'LEFT JOIN TBLSTSABITEK SE ON SE.STOK_KODU = ST.STOK_KODU ' +
      'WHERE ST.STOK_KODU LIKE :Arama OR ST.STOK_ADI LIKE :Arama ' +
      'ORDER BY ST.STOK_KODU';
    
    StokBarkod.Parameters.ParamByName('Arama').Value := '%' + EditStokKodu.Text + '%';
    StokBarkod.Open;
    
    StatusBar1.Panels[0].Text := Format('Bulunan: %d kayıt', [StokBarkod.RecordCount]);
    
  except
    on E: Exception do
      StatusBar1.Panels[0].Text := 'Arama Hatası: ' + E.Message;
  end;
end;

procedure TForm35.DBGrid1DblClick(Sender: TObject);
begin
  if StokBarkod.IsEmpty then
    Exit;
  
  { Seçilen kaydı göster }
  StatusBar1.Panels[0].Text :=
    'Seçilen: ' + StokBarkod.FieldByName('STOK_KODU').AsString +
    ' - ' + StokBarkod.FieldByName('STOK_ADI').AsString;
  
  { Etiketi varsa güncelle }
  if Assigned(FBackgroundPanel) then
    UpdateAllLabels;
end;

{ ============================================================================
  ALAN SEÇİMİ VE ETİKET OLUŞTURMA
  ============================================================================ }

procedure TForm35.CheckListBoxAlanlarClickCheck(Sender: TObject);
var
  i: Integer;
  SayacSecili: Integer;
begin
  { Seçili alanları say }
  SayacSecili := 0;
  FSecilenAlanlar.Clear;
  
  for i := 0 to CheckListBoxAlanlar.Count - 1 do
  begin
    if CheckListBoxAlanlar.Checked[i] then
    begin
      FSecilenAlanlar.Add(CheckListBoxAlanlar.Items[i]);
      Inc(SayacSecili);
    end;
  end;
  
  LabelIzleme.Caption := Format('Seçili Alanlar: %d', [SayacSecili]);
  
  { Etiket varsa yenile }
  if Assigned(FBackgroundPanel) then
    CreateLabelItems;
end;

procedure TForm35.BtnEtiketOlusturClick(Sender: TObject);
begin
  try
    { Boyutları al ve kontrol et }
    FEtiketEn := StrToIntDef(EditEn.Text, 600);
    FEtiketBoy := StrToIntDef(EditBoy.Text, 400);
    
    if FEtiketEn < 200 then FEtiketEn := 200;
    if FEtiketEn > 1000 then FEtiketEn := 1000;
    if FEtiketBoy < 200 then FEtiketBoy := 200;
    if FEtiketBoy > 800 then FEtiketBoy := 800;
    
    EditEn.Text := IntToStr(FEtiketEn);
    EditBoy.Text := IntToStr(FEtiketBoy);
    
    { Mevcut arka planı temizle }
    ClearBackground;
    
    { Yeni arka plan oluştur }
    FBackgroundPanel := TPanel.Create(Panel2);
    FBackgroundPanel.Parent := Panel2;
    FBackgroundPanel.Left := 10;
    FBackgroundPanel.Top := 10;
    FBackgroundPanel.Width := FEtiketEn;
    FBackgroundPanel.Height := FEtiketBoy;
    FBackgroundPanel.Color := clWhite;
    FBackgroundPanel.BevelOuter := bvRaised;
    FBackgroundPanel.BorderStyle := bsSingle;
    FBackgroundPanel.Caption := '';
    
    { Izgara çiz }
    DrawGrid;
    
    { Etiket öğelerini oluştur }
    CreateLabelItems;
    
    LabelEnBoy.Caption := Format('Etiket: %d x %d px - Öğeleri sürükleyebilirsiniz', [FEtiketEn, FEtiketBoy]);
    StatusBar1.Panels[0].Text := 'Etiket oluşturuldu';
    
  except
    on E: Exception do
      StatusBar1.Panels[0].Text := 'Etiket Oluşturma Hatası: ' + E.Message;
  end;
end;

procedure TForm35.CreateLabelItems;
var
  i: Integer;
  AlanAdi: string;
  AlanDegeri: string;
  PosY: Integer;
  FontSize: Integer;
  FontColor: TColor;
  FontBold: Boolean;
begin
  if not Assigned(FBackgroundPanel) then
    Exit;
  
  if StokBarkod.IsEmpty then
  begin
    ShowMessage('Lütfen veritabanından bir kayıt seçin!');
    Exit;
  end;
  
  { Eski kontrolleri sil }
  while FBackgroundPanel.ControlCount > 0 do
    FBackgroundPanel.Controls[0].Free;
  
  PosY := 10;
  
  { Seçili alanları etiket olarak ekle }
  for i := 0 to FSecilenAlanlar.Count - 1 do
  begin
    AlanAdi := FSecilenAlanlar[i];
    AlanDegeri := '';
    
    { Alan değerini al }
    try
      if StokBarkod.FindField(AlanAdi) <> nil then
        AlanDegeri := StokBarkod.FieldByName(AlanAdi).AsString;
    except
      AlanDegeri := '---';
    end;
    
    { Varsayılan yazı ayarları }
    FontSize := SpinEditBoyut.Value;
    FontBold := CheckBoxBold.Checked;
    
    { Alan türüne göre renk ve boyut belirle }
    if (AlanAdi = 'STOK_ADI') then
    begin
      FontColor := clNavy;
      FontSize := 14;
      FontBold := True;
    end
    else if (Pos('FIAT', AlanAdi) > 0) then
    begin
      FontColor := clRed;
      FontSize := 16;
      FontBold := True;
    end
    else if (Pos('BARKOD', AlanAdi) > 0) then
    begin
      FontColor := clGray;
      FontSize := 10;
      FontBold := False;
    end
    else
    begin
      FontColor := clBlack;
      FontSize := 10;
    end;
    
    { Etiketi ekle }
    AddLabelItem(AlanAdi, AlanDegeri, FontSize, FontColor, FontBold);
    PosY := PosY + 35;
  end;
  
  StatusBar1.Panels[0].Text := Format('%d alan etiket olarak eklendi', [FSecilenAlanlar.Count]);
end;

procedure TForm35.AddLabelItem(const FieldName, DisplayText: string;
  FontSize: Integer; FontColor: TColor; Bold: Boolean);
var
  Panel: TPanel;
  Label1: TLabel;
begin
  if not Assigned(FBackgroundPanel) then
    Exit;
  
  { Panel oluştur }
  Panel := TPanel.Create(FBackgroundPanel);
  Panel.Parent := FBackgroundPanel;
  Panel.Left := 10;
  Panel.Top := 10 + (FBackgroundPanel.ControlCount * 35);
  Panel.Width := 150;
  Panel.Height := 30;
  Panel.Color := clWhite;
  Panel.BevelOuter := bvNone;
  Panel.BorderStyle := bsSingle;
  Panel.Cursor := crSizeAll;
  Panel.Caption := '';
  Panel.Tag := 0; { Alan adını tag'a sakla }
  
  { Label oluştur }
  Label1 := TLabel.Create(Panel);
  Label1.Parent := Panel;
  Label1.Left := 5;
  Label1.Top := 5;
  Label1.Caption := FieldName + ': ' + DisplayText;
  Label1.Font.Name := ComboBoxFont.Text;
  Label1.Font.Size := FontSize;
  Label1.Font.Color := FontColor;
  if Bold then
    Label1.Font.Style := [fsBold]
  else
    Label1.Font.Style := [];
  Label1.AutoSize := True;
  Label1.Cursor := crSizeAll;
  
  { Panel boyutunu ayarla }
  Panel.Width := Label1.Width + 10;
  Panel.Height := Label1.Height + 10;
  
  { Sürükleme olaylarını ata }
  Panel.OnMouseDown := ItemMouseDown;
  Panel.OnMouseMove := ItemMouseMove;
  Panel.OnMouseUp := ItemMouseUp;
  Label1.OnMouseDown := ItemMouseDown;
  Label1.OnMouseMove := ItemMouseMove;
  Label1.OnMouseUp := ItemMouseUp;
end;

procedure TForm35.UpdateAllLabels;
var
  i: Integer;
  Panel: TPanel;
  Label1: TLabel;
  FieldName: string;
  FieldValue: string;
begin
  if not Assigned(FBackgroundPanel) then
    Exit;
  
  if StokBarkod.IsEmpty then
    Exit;
  
  { Tüm etiketleri güncelle }
  for i := 0 to FBackgroundPanel.ControlCount - 1 do
  begin
    if FBackgroundPanel.Controls[i] is TPanel then
    begin
      Panel := TPanel(FBackgroundPanel.Controls[i]);
      if Panel.ControlCount > 0 then
      begin
        Label1 := Panel.Controls[0] as TLabel;
        
        { Alan adını ayır }
        if Pos(':', Label1.Caption) > 0 then
        begin
          FieldName := Copy(Label1.Caption, 1, Pos(':', Label1.Caption) - 1);
          
          try
            if StokBarkod.FindField(FieldName) <> nil then
              FieldValue := StokBarkod.FieldByName(FieldName).AsString
            else
              FieldValue := '---';
          except
            FieldValue := '---';
          end;
          
          Label1.Caption := FieldName + ': ' + FieldValue;
          Panel.Width := Label1.Width + 10;
          Panel.Height := Label1.Height + 10;
        end;
      end;
    end;
  end;
  
  StatusBar1.Panels[0].Text := 'Etiketler güncellendi';
end;

{ ============================================================================
  YAZTI AYARLARI
  ============================================================================ }

procedure TForm35.BtnYaziGuncelleClick(Sender: TObject);
begin
  if not Assigned(FBackgroundPanel) then
  begin
    ShowMessage('Lütfen önce etiket oluşturun!');
    Exit;
  end;
  
  try
    ApplyTextStyle(nil);
    StatusBar1.Panels[0].Text := 'Yazı stilleri güncellendi';
  except
    on E: Exception do
      StatusBar1.Panels[0].Text := 'Güncelleme Hatası: ' + E.Message;
  end;
end;

procedure TForm35.ApplyTextStyle(Panel: TPanel);
var
  i: Integer;
  P: TPanel;
  Label1: TLabel;
  FontColor: TColor;
begin
  if not Assigned(FBackgroundPanel) then
    Exit;
  
  { Rengi belirle }
  case ComboBoxRenk.ItemIndex of
    0: FontColor := clBlack;
    1: FontColor := clRed;
    2: FontColor := clBlue;
    3: FontColor := clGreen;
    4: FontColor := clGray;
    5: FontColor := clWhite;
  else
    FontColor := clBlack;
  end;
  
  { Tüm etiketlere stil uygula }
  for i := 0 to FBackgroundPanel.ControlCount - 1 do
  begin
    if FBackgroundPanel.Controls[i] is TPanel then
    begin
      P := TPanel(FBackgroundPanel.Controls[i]);
      if P.ControlCount > 0 then
      begin
        Label1 := P.Controls[0] as TLabel;
        Label1.Font.Name := ComboBoxFont.Text;
        Label1.Font.Size := SpinEditBoyut.Value;
        Label1.Font.Color := FontColor;
        
        if CheckBoxBold.Checked then
          Label1.Font.Style := [fsBold]
        else
          Label1.Font.Style := [];
        
        P.Width := Label1.Width + 10;
        P.Height := Label1.Height + 10;
      end;
    end;
  end;
end;

{ ============================================================================
  SÜRÜKLEME İŞLEMLERİ
  ============================================================================ }

procedure TForm35.ItemMouseDown(Sender: TObject; Button: TMouseButton;
  Shift: TShiftState; X, Y: Integer);
begin
  if Button = mbLeft then
  begin
    FSuruklemeAktif := True;
    
    { Panel'i bul }
    if Sender is TLabel then
      FSuruklenen := TLabel(Sender).Parent
    else
      FSuruklenen := TControl(Sender);
    
    FSuruklemeBaslangicX := X;
    FSuruklemeBaslangicY := Y;
    
    if Assigned(FSuruklenen) then
      FSuruklenen.BringToFront;
  end;
end;

procedure TForm35.ItemMouseMove(Sender: TObject; Shift: TShiftState; X, Y: Integer);
var
  YeniX, YeniY: Integer;
begin
  if FSuruklemeAktif and Assigned(FSuruklenen) then
  begin
    YeniX := FSuruklenen.Left + (X - FSuruklemeBaslangicX);
    YeniY := FSuruklenen.Top + (Y - FSuruklemeBaslangicY);
    
    { Sınırları kontrol et }
    if YeniX < 0 then YeniX := 0;
    if YeniY < 0 then YeniY := 0;
    if YeniX + FSuruklenen.Width > FBackgroundPanel.Width then
      YeniX := FBackgroundPanel.Width - FSuruklenen.Width;
    if YeniY + FSuruklenen.Height > FBackgroundPanel.Height then
      YeniY := FBackgroundPanel.Height - FSuruklenen.Height;
    
    FSuruklenen.Left := YeniX;
    FSuruklenen.Top := YeniY;
    
    StatusBar1.Panels[1].Text := Format('X:%d Y:%d', [YeniX, YeniY]);
  end;
end;

procedure TForm35.ItemMouseUp(Sender: TObject; Button: TMouseButton;
  Shift: TShiftState; X, Y: Integer);
begin
  FSuruklemeAktif := False;
  FSuruklenen := nil;
end;

{ ============================================================================
  YAZDIRMA VE KAYDETME
  ============================================================================ }

procedure TForm35.BtnYazdirClick(Sender: TObject);
var
  Bitmap: TBitmap;
begin
  if not Assigned(FBackgroundPanel) then
  begin
    ShowMessage('Lütfen önce etiket oluşturun!');
    Exit;
  end;
  
  Bitmap := TBitmap.Create;
  try
    Bitmap.Width := FBackgroundPanel.Width;
    Bitmap.Height := FBackgroundPanel.Height;
    FBackgroundPanel.PaintTo(Bitmap.Canvas.Handle, 0, 0);
    
    try
      Printer.BeginDoc;
      Printer.Canvas.StretchDraw(
        Rect(50, 50, Printer.PageWidth - 50, Printer.PageHeight - 50), Bitmap);
      Printer.EndDoc;
      StatusBar1.Panels[0].Text := 'Etiket yazdırıldı';
    except
      on E: Exception do
        ShowMessage('Yazdırma Hatası: ' + E.Message);
    end;
  finally
    Bitmap.Free;
  end;
end;

procedure TForm35.BtnResimKaydetClick(Sender: TObject);
var
  Bitmap: TBitmap;
  SaveDialog: TSaveDialog;
begin
  if not Assigned(FBackgroundPanel) then
  begin
    ShowMessage('Lütfen önce etiket oluşturun!');
    Exit;
  end;
  
  SaveDialog := TSaveDialog.Create(Self);
  try
    SaveDialog.Filter := 'PNG Görüntü (*.png)|*.png|JPEG Görüntü (*.jpg)|*.jpg|Bitmap (*.bmp)|*.bmp';
    SaveDialog.DefaultExt := 'png';
    SaveDialog.FileName := Format('Etiket_%s.png', [FormatDateTime('yyyymmdd_hhmmss', Now)]);
    
    if SaveDialog.Execute then
    begin
      Bitmap := TBitmap.Create;
      try
        Bitmap.Width := FBackgroundPanel.Width;
        Bitmap.Height := FBackgroundPanel.Height;
        FBackgroundPanel.PaintTo(Bitmap.Canvas.Handle, 0, 0);
        Bitmap.SaveToFile(SaveDialog.FileName);
        StatusBar1.Panels[0].Text := 'Kaydedildi: ' + ExtractFileName(SaveDialog.FileName);
      finally
        Bitmap.Free;
      end;
    end;
  finally
    SaveDialog.Free;
  end;
end;

procedure TForm35.BtnKopyalaClick(Sender: TObject);
var
  MetinBilgi: string;
  i: Integer;
  Panel: TPanel;
  Label1: TLabel;
begin
  if not Assigned(FBackgroundPanel) then
  begin
    ShowMessage('Lütfen önce etiket oluşturun!');
    Exit;
  end;
  
  MetinBilgi := '';
  
  { Tüm etiket bilgilerini derle }
  for i := 0 to FBackgroundPanel.ControlCount - 1 do
  begin
    if FBackgroundPanel.Controls[i] is TPanel then
    begin
      Panel := TPanel(FBackgroundPanel.Controls[i]);
      if Panel.ControlCount > 0 then
      begin
        Label1 := Panel.Controls[0] as TLabel;
        MetinBilgi := MetinBilgi + Label1.Caption + #13#10;
      end;
    end;
  end;
  
  Clipboard.AsText := MetinBilgi;
  StatusBar1.Panels[0].Text := 'Panoya kopyalandı';
end;

{ ============================================================================
  YARDIMCI İŞLEMLER
  ============================================================================ }

procedure TForm35.ClearBackground;
begin
  if Assigned(FBackgroundPanel) then
    FreeAndNil(FBackgroundPanel);
end;

procedure TForm35.DrawGrid;
var
  i: Integer;
begin
  if not CheckBoxIzgara.Checked then
    Exit;
  
  if not Assigned(FBackgroundPanel) then
    Exit;
  
  { Izgara çizme işlemi }
  FBackgroundPanel.Invalidate;
end;

procedure TForm35.CheckBoxIzgaraClick(Sender: TObject);
begin
  if Assigned(FBackgroundPanel) then
    DrawGrid;
end;

procedure TForm35.BtnTemizleClick(Sender: TObject);
begin
  try
    ClearBackground;
    LabelEnBoy.Caption := 'Etiket boyutu seçin ve oluşturun';
    StatusBar1.Panels[0].Text := 'Etiket temizlendi';
  except
    on E: Exception do
      StatusBar1.Panels[0].Text := 'Temizleme Hatası: ' + E.Message;
  end;
end;

procedure TForm35.BtnKapatClick(Sender: TObject);
begin
  Close;
end;

end.
