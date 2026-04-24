unit Hepsiburada;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, DBClient, DB, ADODB, ComCtrls, ExtCtrls, StdCtrls, Buttons,
  Grids, DBGrids, DelphiZXingQRCode, Printers, JPEG, Clipbrd, Math, Spin;

type
  { Sürükleme işlemleri için koordinat bilgisi }
  TDragItemInfo = record
    Control: TControl;
    StartLeft: Integer;
    StartTop: Integer;
    StartX: Integer;
    StartY: Integer;
  end;

  { Etiket oluşturma ve yönetim formu }
  TForm35 = class(TForm)
    { Genel Panel ve Bileşenler }
    Panel1: TPanel;
    StatusBar1: TStatusBar;
    BitBtn3: TBitBtn;
    Panel2: TPanel;
    
    { Giriş Kontrolleri }
    EditUrunAdi: TEdit;
    EditFiyat: TEdit;
    EditBarkod: TEdit;
    EditStokKodu: TEdit;
    EditBarkod1: TEdit;
    EditBarkod2: TEdit;
    EditBarkod3: TEdit;
    EditEn: TEdit;
    EditBoy: TEdit;
    
    { Butonlar }
    BtnEtiketOlustur: TButton;
    BtnPDFKaydet: TButton;
    BtnYazdir: TButton;
    BtnQRTest: TButton;
    BtnTemizle: TButton;
    BtnKopyala: TButton;
    BtnKonumKaydet: TButton;
    BtnKonumYukle: TButton;
    BtnYaziGuncelle: TButton;
    BtnStokAra: TButton;
    BtnVeriYenile: TButton;
    
    { Grup Kutular }
    GroupBox1: TGroupBox;
    GroupBox2: TGroupBox;
    GroupBox3: TGroupBox;
    
    { Başlıklar ve Etiketler }
    Label7: TLabel;
    Label8: TLabel;
    Label9: TLabel;
    Label10: TLabel;
    Label11: TLabel;
    Label12: TLabel;
    Label13: TLabel;
    Label14: TLabel;
    Label15: TLabel;
    Label1: TLabel;
    LabelEnBoy: TLabel;
    
    { Spin Edit Kontrolleri }
    SpinEditUrunBoyut: TSpinEdit;
    SpinEditFiyatBoyut: TSpinEdit;
    SpinEditBarkodBoyut: TSpinEdit;
    
    { CheckBox Kontrolleri }
    CheckBoxUrunBold: TCheckBox;
    CheckBoxFiyatBold: TCheckBox;
    CheckBoxBarkodBold: TCheckBox;
    
    { ComboBox Kontrolleri }
    ComboBoxFont: TComboBox;
    ComboBoxFiyatTipi: TComboBox;
    
    { Veri Tabanı Kontrolleri }
    DBGrid1: TDBGrid;
    DataSource1: TDataSource;
    ADOConnection1: TADOConnection;
    StokBarkod: TADOQuery;
    StokSabitEk: TADOQuery;
    
    { Form Olayları }
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    
    { Buton Olayları }
    procedure BitBtn3Click(Sender: TObject);
    procedure BtnEtiketOlusturClick(Sender: TObject);
    procedure BtnQRTestClick(Sender: TObject);
    procedure BtnYazdirClick(Sender: TObject);
    procedure BtnPDFKaydetClick(Sender: TObject);
    procedure BtnTemizleClick(Sender: TObject);
    procedure BtnKopyalaClick(Sender: TObject);
    procedure BtnKonumKaydetClick(Sender: TObject);
    procedure BtnKonumYukleClick(Sender: TObject);
    procedure BtnYaziGuncelleClick(Sender: TObject);
    procedure BtnStokAraClick(Sender: TObject);
    procedure BtnVeriYenileClick(Sender: TObject);
    
    { Sürükleme Olayları }
    procedure SurukleMouseDown(Sender: TObject; Button: TMouseButton;
      Shift: TShiftState; X, Y: Integer);
    procedure SurukleMouseMove(Sender: TObject; Shift: TShiftState; X, Y: Integer);
    procedure SurukleMouseUp(Sender: TObject; Button: TMouseButton;
      Shift: TShiftState; X, Y: Integer);
    
    { Veri Tabanı Olayları }
    procedure DBGrid1DblClick(Sender: TObject);
    
  private
    { Etiket Boyutları ve Durumu }
    FEtiketEn: Integer;
    FEtiketBoy: Integer;
    FEtiketOlusturuldu: Boolean;
    
    { Sürükleme Durumu }
    FDragging: Boolean;
    FDragInfo: TDragItemInfo;
    
    { QR Kod Bitmap }
    FQRBitmap: TBitmap;
    
    { Ön Plan Nesneleri (Panels) }
    FQRPanel: TPanel;
    FProductPanel: TPanel;
    FPricePanel: TPanel;
    FBarcodePanel: TPanel;
    FDatePanel: TPanel;
    FBackgroundPanel: TPanel;
    
    { Etiket Nesneleri (Labels) }
    FProductLabel: TLabel;
    FPriceLabel: TLabel;
    FBarcodeLabel: TLabel;
    FDateLabel: TLabel;
    
    { Private Metotlar }
    procedure InitializeUI;
    procedure InitializeComboBoxes;
    procedure InitializeStatusBar;
    procedure SetupDatabaseConnection;
    procedure CreateDragItems;
    procedure CreateQRCode(var Bitmap: TBitmap; Data: string; Size: Integer);
    procedure ClearAll;
    procedure SavePositions;
    procedure LoadPositions;
    procedure UpdateTextStyles;
    procedure UpdateLabelWithStockData;
    procedure LoadStockData;
    procedure FilterStockData(AramaText: string);
    function GetSelectedPrice: Double;
    procedure DisplayError(const Title, Message: string);
    procedure DisplaySuccess(const Message: string);
    procedure LogStatusMessage(const Message: string; PanelIndex: Integer = 0);
    
  public
    { Public Bildirimleri }
  end;

var
  Form35: TForm35;

implementation

uses TrendYolAktar, EMANETMENU, Dekont, NetsisRaporMenu;

{$R *.dfm}

{ ============================================================================
  AYNI BAŞLATMA VE KAPATıŞ
  ============================================================================ }

procedure TForm35.FormCreate(Sender: TObject);
begin
  try
    { Başlangıç değişkenleri ayarla }
    FEtiketOlusturuldu := False;
    FQRBitmap := nil;
    FDragging := False;
    
    { UI bileşenlerini başlat }
    InitializeUI;
    InitializeComboBoxes;
    InitializeStatusBar;
    
    { Veritabanı bağlantısını kur }
    SetupDatabaseConnection;
    LoadStockData;
    
  except
    on E: Exception do
      DisplayError('Form Başlatma Hatası', 'Form oluşturulurken hata oluştu: ' + E.Message);
  end;
end;

procedure TForm35.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  try
    SavePositions;
    ClearAll;
    
    if Assigned(FQRBitmap) then
      FQRBitmap.Free;
      
    Form35.Hide;
    Form11.Show;
  except
    on E: Exception do
      DisplayError('Form Kapatma Hatası', E.Message);
  end;
  
  Action := caFree;
end;

{ ============================================================================
  BAŞLATMA METOTLARı
  ============================================================================ }

procedure TForm35.InitializeUI;
begin
  { Varsayılan değerleri ayarla }
  EditEn.Text := '600';
  EditBoy.Text := '400';
  
  { Giriş alanlarını temizle }
  EditUrunAdi.Text := '';
  EditFiyat.Text := '';
  EditBarkod.Text := '';
  EditStokKodu.Text := '';
  EditBarkod1.Text := '';
  EditBarkod2.Text := '';
  EditBarkod3.Text := '';
  
  { Yazı boyutlandırma varsayılan değerlerini ayarla }
  SpinEditUrunBoyut.Value := 14;
  SpinEditFiyatBoyut.Value := 20;
  SpinEditBarkodBoyut.Value := 9;
  
  CheckBoxUrunBold.Checked := True;
  CheckBoxFiyatBold.Checked := True;
  CheckBoxBarkodBold.Checked := False;
  
  { Panel düzenlemeleri }
  Panel2.BevelOuter := bvLowered;
  Panel2.Color := clBtnFace;
  
  { GroupBox başlıklarını ayarla }
  GroupBox2.Caption := 'Metin Ayarları';
  GroupBox3.Caption := 'Netsis Stok Sorgusu';
  Label7.Caption := 'Ürün Boyutu:';
  Label8.Caption := 'Fiyat Boyutu:';
  Label9.Caption := 'Barkod Boyutu:';
  Label10.Caption := 'Yazı Tipi:';
  Label11.Caption := 'Fiyat Tipi:';
  Label12.Caption := 'Stok Kodu:';
  Label13.Caption := 'Barkod 1:';
  Label14.Caption := 'Barkod 2:';
  Label15.Caption := 'Barkod 3:';
  
  { Buton başlıklarını ayarla }
  BtnYaziGuncelle.Caption := 'Metni Güncelle';
  BtnStokAra.Caption := 'Ara';
  BtnVeriYenile.Caption := 'Verileri Yenile';
end;

procedure TForm35.InitializeComboBoxes;
begin
  { Font seçenekleri }
  ComboBoxFont.Items.Clear;
  ComboBoxFont.Items.Add('Arial');
  ComboBoxFont.Items.Add('Segoe UI');
  ComboBoxFont.Items.Add('Tahoma');
  ComboBoxFont.Items.Add('Verdana');
  ComboBoxFont.Items.Add('Times New Roman');
  ComboBoxFont.ItemIndex := 0;
  
  { Fiyat tipi seçenekleri }
  ComboBoxFiyatTipi.Items.Clear;
  ComboBoxFiyatTipi.Items.Add('Satış Fiyatı 1');
  ComboBoxFiyatTipi.Items.Add('Satış Fiyatı 2');
  ComboBoxFiyatTipi.Items.Add('Satış Fiyatı 3');
  ComboBoxFiyatTipi.Items.Add('Satış Fiyatı 4');
  ComboBoxFiyatTipi.Items.Add('Alış Fiyatı 1');
  ComboBoxFiyatTipi.Items.Add('Alış Fiyatı 2');
  ComboBoxFiyatTipi.Items.Add('Alış Fiyatı 3');
  ComboBoxFiyatTipi.Items.Add('Alış Fiyatı 4');
  ComboBoxFiyatTipi.ItemIndex := 0;
end;

procedure TForm35.InitializeStatusBar;
begin
  StatusBar1.SimplePanel := False;
  StatusBar1.Panels.Clear;
  StatusBar1.Panels.Add;
  StatusBar1.Panels[0].Width := 400;
  StatusBar1.Panels.Add;
  StatusBar1.Panels[1].Width := 200;
  
  LogStatusMessage('Hazır');
end;

{ ============================================================================
  VERITABANI İŞLEMLERİ
  ============================================================================ }

procedure TForm35.SetupDatabaseConnection;
begin
  try
    with ADOConnection1 do
    begin
      Connected := False;
      
      { SQL Server bağlantısı - KENDI BAGLANTI BILGILERINIZI GIRIN }
      ConnectionString := 'Provider=SQLOLEDB.1;' +
                          'Integrated Security=SSPI;' +
                          'Persist Security Info=False;' +
                          'Initial Catalog=YourDatabaseName;' +
                          'Data Source=YourServerName';
      
      LoginPrompt := False;
      Connected := True;
    end;
    
    { Bağlantıyı sorgulara ata }
    StokBarkod.Connection := ADOConnection1;
    StokSabitEk.Connection := ADOConnection1;
    DataSource1.DataSet := StokBarkod;
    DBGrid1.DataSource := DataSource1;
    
    LogStatusMessage('Veritabanı bağlantısı başarılı');
    
  except
    on E: Exception do
      DisplayError('Veritabanı Bağlantı Hatası', E.Message + 
        #13#10#13#10'ADOConnection1 ayarlarını kontrol edin.');
  end;
end;

procedure TForm35.LoadStockData;
begin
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
      'ORDER BY ST.STOK_KODU';
    
    StokBarkod.Open;
    
    if StokBarkod.RecordCount > 0 then
      LogStatusMessage(Format('Stok verileri yüklendi - %d kayıt', [StokBarkod.RecordCount]))
    else
      LogStatusMessage('Stok verisi bulunamadı! Veritabanı bağlantısını kontrol edin.');
      
  except
    on E: Exception do
      DisplayError('Stok Yükleme Hatası', E.Message);
  end;
end;

procedure TForm35.FilterStockData(AramaText: string);
begin
  if Trim(AramaText) = '' then
  begin
    LoadStockData;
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
    
    StokBarkod.Parameters.ParamByName('Arama').Value := '%' + AramaText + '%';
    StokBarkod.Open;
    
    LogStatusMessage(Format('Filtrelendi - %d kayıt bulundu', [StokBarkod.RecordCount]));
    
  except
    on E: Exception do
      DisplayError('Filtreleme Hatası', E.Message);
  end;
end;

function TForm35.GetSelectedPrice: Double;
begin
  Result := 0;
  
  if StokBarkod.IsEmpty then
    Exit;
  
  case ComboBoxFiyatTipi.ItemIndex of
    0: Result := StokBarkod.FieldByName('SATIS_FIAT1').AsFloat;
    1: Result := StokBarkod.FieldByName('SATIS_FIAT2').AsFloat;
    2: Result := StokBarkod.FieldByName('SATIS_FIAT3').AsFloat;
    3: Result := StokBarkod.FieldByName('SATIS_FIAT4').AsFloat;
    4: Result := StokBarkod.FieldByName('ALIS_FIAT1').AsFloat;
    5: Result := StokBarkod.FieldByName('ALIS_FIAT2').AsFloat;
    6: Result := StokBarkod.FieldByName('ALIS_FIAT3').AsFloat;
    7: Result := StokBarkod.FieldByName('ALIS_FIAT4').AsFloat;
  else
    Result := 0;
  end;
end;

{ ============================================================================
  BUTON OLAYLARI
  ============================================================================ }

procedure TForm35.BtnStokAraClick(Sender: TObject);
begin
  FilterStockData(EditStokKodu.Text);
end;

procedure TForm35.BtnVeriYenileClick(Sender: TObject);
begin
  LoadStockData;
end;

procedure TForm35.DBGrid1DblClick(Sender: TObject);
var
  SeciliBarkod: string;
  SeciliUrunAdi: string;
  SeciliFiyat: Double;
  FiyatStr: string;
begin
  if StokBarkod.IsEmpty then
  begin
    DisplayError('Uyarı', 'Lütfen bir stok kaydı seçin!');
    Exit;
  end;
  
  try
    { Temel bilgileri al }
    SeciliBarkod := StokBarkod.FieldByName('STOK_KODU').AsString;
    SeciliUrunAdi := StokBarkod.FieldByName('STOK_ADI').AsString;
    SeciliFiyat := GetSelectedPrice;
    FiyatStr := FormatFloat('0.00', SeciliFiyat) + ' TL';
    
    { Edit alanlarını doldur }
    EditBarkod.Text := SeciliBarkod;
    EditUrunAdi.Text := SeciliUrunAdi;
    EditFiyat.Text := FiyatStr;
    
    { Barkod alanlarını doldur }
    if StokBarkod.FindField('BARKOD1') <> nil then
      EditBarkod1.Text := StokBarkod.FieldByName('BARKOD1').AsString;
    if StokBarkod.FindField('BARKOD2') <> nil then
      EditBarkod2.Text := StokBarkod.FieldByName('BARKOD2').AsString;
    if StokBarkod.FindField('BARKOD3') <> nil then
      EditBarkod3.Text := StokBarkod.FieldByName('BARKOD3').AsString;
    
    LogStatusMessage(Format('Seçilen: %s - %s - %s', 
      [SeciliBarkod, SeciliUrunAdi, FiyatStr]));
    
    { Etiket zaten oluşturulduysa güncelle }
    if FEtiketOlusturuldu then
      UpdateLabelWithStockData
    else
      DisplaySuccess('Stok verisi alanlara yüklendi. Etiket oluşturmak için ' +
        '"Etiket Oluştur" butonuna tıklayın.');
      
  except
    on E: Exception do
      DisplayError('Veri Aktarma Hatası', E.Message);
  end;
end;

procedure TForm35.BtnEtiketOlusturClick(Sender: TObject);
var
  En, Boy: Integer;
begin
  try
    En := StrToIntDef(EditEn.Text, 600);
    Boy := StrToIntDef(EditBoy.Text, 400);
    
    { Boyut sınırlamalarını uygula }
    En := Max(200, Min(800, En));
    Boy := Max(200, Min(800, Boy));
    
    EditEn.Text := IntToStr(En);
    EditBoy.Text := IntToStr(Boy);
    
    FEtiketEn := En;
    FEtiketBoy := Boy;
    
    CreateDragItems;
    LabelEnBoy.Caption := Format('Etiket: %d x %d px - Öğeleri sürükleyebilirsiniz', [En, Boy]);
    
  except
    on E: Exception do
      DisplayError('Etiket Oluşturma Hatası', E.Message);
  end;
end;

procedure TForm35.BtnYaziGuncelleClick(Sender: TObject);
begin
  if FEtiketOlusturuldu then
  begin
    UpdateTextStyles;
    DisplaySuccess('Metin stilleri güncellendi');
  end
  else
    DisplayError('Uyarı', 'Lütfen önce etiket oluşturun!');
end;

procedure TForm35.BtnQRTestClick(Sender: TObject);
var
  QRBitmap: TBitmap;
  QRImage: TImage;
  i: Integer;
begin
  try
    if not Assigned(FQRPanel) then
      Exit;
    
    for i := 0 to FQRPanel.ComponentCount - 1 do
    begin
      if FQRPanel.Components[i] is TImage then
      begin
        QRImage := TImage(FQRPanel.Components[i]);
        QRBitmap := TBitmap.Create;
        try
          CreateQRCode(QRBitmap, EditBarkod.Text, FQRPanel.Width - 10);
          QRImage.Picture.Bitmap := QRBitmap;
        finally
          QRBitmap.Free;
        end;
        Break;
      end;
    end;
    
    if Assigned(FBarcodeLabel) then
      FBarcodeLabel.Caption := 'Barkod: ' + EditBarkod.Text;
    
    LogStatusMessage('QR Kod güncellendi: ' + EditBarkod.Text);
    
  except
    on E: Exception do
      DisplayError('QR Kod Güncelleme Hatası', E.Message);
  end;
end;

procedure TForm35.BtnKopyalaClick(Sender: TObject);
begin
  try
    if FEtiketOlusturuldu then
    begin
      Clipboard.AsText := Format('Ürün: %s, Fiyat: %s, Barkod: %s',
        [EditUrunAdi.Text, EditFiyat.Text, EditBarkod.Text]);
      DisplaySuccess('Panoya kopyalandı');
    end;
  except
    on E: Exception do
      DisplayError('Kopyalama Hatası', E.Message);
  end;
end;

procedure TForm35.BtnKonumKaydetClick(Sender: TObject);
begin
  try
    SavePositions;
    DisplaySuccess('Konumlar ve metin ayarları kaydedildi');
  except
    on E: Exception do
      DisplayError('Kaydetme Hatası', E.Message);
  end;
end;

procedure TForm35.BtnKonumYukleClick(Sender: TObject);
begin
  try
    LoadPositions;
    DisplaySuccess('Konumlar ve metin ayarları yüklendi');
  except
    on E: Exception do
      DisplayError('Yükleme Hatası', E.Message);
  end;
end;

procedure TForm35.BtnTemizleClick(Sender: TObject);
begin
  try
    ClearAll;
    LabelEnBoy.Caption := '"Etiket Oluştur" butonuna tıklayarak etiket oluşturun';
    DisplaySuccess('Etiket temizlendi');
  except
    on E: Exception do
      DisplayError('Temizleme Hatası', E.Message);
  end;
end;

procedure TForm35.BtnYazdirClick(Sender: TObject);
var
  Bitmap: TBitmap;
begin
  if not Assigned(FBackgroundPanel) then
  begin
    DisplayError('Uyarı', 'Lütfen önce etiket oluşturun!');
    Exit;
  end;
  
  Bitmap := TBitmap.Create;
  try
    Bitmap.Width := FBackgroundPanel.Width;
    Bitmap.Height := FBackgroundPanel.Height;
    FBackgroundPanel.PaintTo(Bitmap.Canvas.Handle, 0, 0);
    
    Printer.BeginDoc;
    try
      Printer.Canvas.StretchDraw(
        Rect(50, 50, Printer.PageWidth - 50, Printer.PageHeight - 50), Bitmap);
      Printer.EndDoc;
      DisplaySuccess('Etiket yazdırıldı');
    except
      Printer.EndDoc;
      DisplayError('Yazdırma Hatası', 'Yazıcı hatası oluştu!');
    end;
  finally
    Bitmap.Free;
  end;
end;

procedure TForm35.BtnPDFKaydetClick(Sender: TObject);
var
  Bitmap: TBitmap;
  SaveDialog: TSaveDialog;
begin
  if not Assigned(FBackgroundPanel) then
  begin
    DisplayError('Uyarı', 'Lütfen önce etiket oluşturun!');
    Exit;
  end;
  
  SaveDialog := TSaveDialog.Create(Self);
  try
    SaveDialog.Filter := 'PNG Görüntü (*.png)|*.png|JPEG Görüntü (*.jpg)|*.jpg|Bitmap (*.bmp)|*.bmp';
    SaveDialog.DefaultExt := 'png';
    SaveDialog.FileName := Format('Etiket_%s.png', [FormatDateTime('yyyymmdd_hhnnss', Now)]);
    
    if SaveDialog.Execute then
    begin
      Bitmap := TBitmap.Create;
      try
        Bitmap.Width := FBackgroundPanel.Width;
        Bitmap.Height := FBackgroundPanel.Height;
        FBackgroundPanel.PaintTo(Bitmap.Canvas.Handle, 0, 0);
        Bitmap.SaveToFile(SaveDialog.FileName);
        DisplaySuccess('Etiket kaydedildi: ' + SaveDialog.FileName);
      finally
        Bitmap.Free;
      end;
    end;
  finally
    SaveDialog.Free;
  end;
end;

procedure TForm35.BitBtn3Click(Sender: TObject);
begin
  Close;
end;

{ ============================================================================
  EKRANıN OLUŞTURULMASI VE DÜZENLEMESI
  ============================================================================ }

procedure TForm35.CreateQRCode(var Bitmap: TBitmap; Data: string; Size: Integer);
var
  QR: TDelphiZXingQRCode;
  Row, Column: Integer;
  QRWidth, QRHeight: Integer;
  X, Y, BlockWidth, BlockHeight: Integer;
begin
  if Data = '' then
    Exit;
  
  if Bitmap = nil then
    Bitmap := TBitmap.Create;
  
  QR := TDelphiZXingQRCode.Create;
  try
    QR.Data := Data;
    QR.QuietZone := 2;
    
    QRWidth := QR.Columns;
    QRHeight := QR.Rows;

    if (QRWidth > 0) and (QRHeight > 0) then
    begin
      Bitmap.Width := Size;
      Bitmap.Height := Size;
      Bitmap.PixelFormat := pf24bit;
      Bitmap.Canvas.Brush.Color := clWhite;
      Bitmap.Canvas.FillRect(Rect(0, 0, Size, Size));
      
      BlockWidth := Size div QRWidth;
      BlockHeight := Size div QRHeight;
      
      if BlockWidth < 1 then BlockWidth := 1;
      if BlockHeight < 1 then BlockHeight := 1;
      
      for Row := 0 to QRHeight - 1 do
      begin
        for Column := 0 to QRWidth - 1 do
        begin
          if QR.IsBlack[Row, Column] then
          begin
            Bitmap.Canvas.Brush.Color := clBlack;
            Bitmap.Canvas.Brush.Style := bsSolid;
            X := Column * BlockWidth;
            Y := Row * BlockHeight;
            Bitmap.Canvas.FillRect(Rect(X, Y, X + BlockWidth, Y + BlockHeight));
          end;
        end;
      end;
    end;
  finally
    QR.Free;
  end;
end;

procedure TForm35.CreateDragItems;
var
  QRSize: Integer;
  QRBitmap: TBitmap;
  QRImage: TImage;
begin
  ClearAll;
  
  { Arka Plan Paneli }
  FBackgroundPanel := TPanel.Create(Panel2);
  FBackgroundPanel.Parent := Panel2;
  FBackgroundPanel.Width := FEtiketEn;
  FBackgroundPanel.Height := FEtiketBoy;
  FBackgroundPanel.Left := 10;
  FBackgroundPanel.Top := 10;
  FBackgroundPanel.Color := clWhite;
  FBackgroundPanel.BevelOuter := bvRaised;
  FBackgroundPanel.BorderStyle := bsSingle;
  
  { QR Kod Paneli }
  QRSize := Min(120, FEtiketBoy div 3);
  FQRPanel := TPanel.Create(FBackgroundPanel);
  FQRPanel.Parent := FBackgroundPanel;
  FQRPanel.Width := QRSize;
  FQRPanel.Height := QRSize;
  FQRPanel.Left := FEtiketEn - QRSize - 20;
  FQRPanel.Top := 20;
  FQRPanel.Color := clWhite;
  FQRPanel.Cursor := crSizeAll;
  FQRPanel.BevelOuter := bvNone;
  FQRPanel.Tag := 0;

  FQRPanel.OnMouseDown := SurukleMouseDown;
  FQRPanel.OnMouseMove := SurukleMouseMove;
  FQRPanel.OnMouseUp := SurukleMouseUp;
  
  QRBitmap := TBitmap.Create;
  try
    CreateQRCode(QRBitmap, EditBarkod.Text, QRSize - 10);
    QRImage := TImage.Create(FQRPanel);
    QRImage.Parent := FQRPanel;
    QRImage.SetBounds(5, 5, QRSize - 10, QRSize - 10);
    QRImage.Picture.Bitmap := QRBitmap;
    QRImage.Stretch := True;
    QRImage.Proportional := True;
    QRImage.Cursor := crSizeAll;
    QRImage.OnMouseDown := SurukleMouseDown;
    QRImage.OnMouseMove := SurukleMouseMove;
    QRImage.OnMouseUp := SurukleMouseUp;
  finally
    QRBitmap.Free;
  end;
  
  { Ürün Paneli }
  CreateProductPanel;
  
  { Fiyat Paneli }
  CreatePricePanel;
  
  { Barkod Paneli }
  CreateBarcodePanel;
  
  { Tarih Paneli }
  CreateDatePanel;
  
  LoadPositions;
  FEtiketOlusturuldu := True;
  LogStatusMessage('Etiket oluşturuldu - Öğeleri sürükleyebilirsiniz');
end;

procedure TForm35.CreateProductPanel;
begin
  FProductPanel := TPanel.Create(FBackgroundPanel);
  FProductPanel.Parent := FBackgroundPanel;
  FProductPanel.Left := 20;
  FProductPanel.Top := 20;
  FProductPanel.Color := clWhite;
  FProductPanel.Cursor := crSizeAll;
  FProductPanel.BevelOuter := bvNone;
  FProductPanel.Tag := 1;
  
  FProductLabel := TLabel.Create(FProductPanel);
  FProductLabel.Parent := FProductPanel;
  FProductLabel.Caption := EditUrunAdi.Text;
  FProductLabel.Font.Name := ComboBoxFont.Text;
  FProductLabel.Font.Size := SpinEditUrunBoyut.Value;
  if CheckBoxUrunBold.Checked then
    FProductLabel.Font.Style := [fsBold];
  FProductLabel.Font.Color := clNavy;
  FProductLabel.AutoSize := True;
  FProductLabel.Left := 8;
  FProductLabel.Top := 8;
  FProductLabel.Cursor := crSizeAll;
  
  FProductPanel.Width := FProductLabel.Width + 16;
  FProductPanel.Height := FProductLabel.Height + 16;
  
  FProductPanel.OnMouseDown := SurukleMouseDown;
  FProductPanel.OnMouseMove := SurukleMouseMove;
  FProductPanel.OnMouseUp := SurukleMouseUp;
  FProductLabel.OnMouseDown := SurukleMouseDown;
  FProductLabel.OnMouseMove := SurukleMouseMove;
  FProductLabel.OnMouseUp := SurukleMouseUp;
end;

procedure TForm35.CreatePricePanel;
begin
  FPricePanel := TPanel.Create(FBackgroundPanel);
  FPricePanel.Parent := FBackgroundPanel;
  FPricePanel.Left := 20;
  FPricePanel.Top := 70;
  FPricePanel.Color := clWhite;
  FPricePanel.Cursor := crSizeAll;
  FPricePanel.BevelOuter := bvNone;
  FPricePanel.Tag := 2;
  
  FPriceLabel := TLabel.Create(FPricePanel);
  FPriceLabel.Parent := FPricePanel;
  FPriceLabel.Caption := EditFiyat.Text;
  FPriceLabel.Font.Name := ComboBoxFont.Text;
  FPriceLabel.Font.Size := SpinEditFiyatBoyut.Value;
  if CheckBoxFiyatBold.Checked then
    FPriceLabel.Font.Style := [fsBold];
  FPriceLabel.Font.Color := clRed;
  FPriceLabel.AutoSize := True;
  FPriceLabel.Left := 8;
  FPriceLabel.Top := 8;
  FPriceLabel.Cursor := crSizeAll;
  
  FPricePanel.Width := FPriceLabel.Width + 16;
  FPricePanel.Height := FPriceLabel.Height + 16;
  
  FPricePanel.OnMouseDown := SurukleMouseDown;
  FPricePanel.OnMouseMove := SurukleMouseMove;
  FPricePanel.OnMouseUp := SurukleMouseUp;
  FPriceLabel.OnMouseDown := SurukleMouseDown;
  FPriceLabel.OnMouseMove := SurukleMouseMove;
  FPriceLabel.OnMouseUp := SurukleMouseUp;
end;

procedure TForm35.CreateBarcodePanel;
begin
  FBarcodePanel := TPanel.Create(FBackgroundPanel);
  FBarcodePanel.Parent := FBackgroundPanel;
  FBarcodePanel.Left := 20;
  FBarcodePanel.Top := FEtiketBoy - 60;
  FBarcodePanel.Color := clWhite;
  FBarcodePanel.Cursor := crSizeAll;
  FBarcodePanel.BevelOuter := bvNone;
  FBarcodePanel.Tag := 3;
  
  FBarcodeLabel := TLabel.Create(FBarcodePanel);
  FBarcodeLabel.Parent := FBarcodePanel;
  FBarcodeLabel.Caption := 'Barkod: ' + EditBarkod.Text;
  FBarcodeLabel.Font.Name := ComboBoxFont.Text;
  FBarcodeLabel.Font.Size := SpinEditBarkodBoyut.Value;
  if CheckBoxBarkodBold.Checked then
    FBarcodeLabel.Font.Style := [fsBold];
  FBarcodeLabel.Font.Color := clGray;
  FBarcodeLabel.AutoSize := True;
  FBarcodeLabel.Left := 8;
  FBarcodeLabel.Top := 8;
  FBarcodeLabel.Cursor := crSizeAll;
  
  FBarcodePanel.Width := FBarcodeLabel.Width + 16;
  FBarcodePanel.Height := FBarcodeLabel.Height + 16;
  
  FBarcodePanel.OnMouseDown := SurukleMouseDown;
  FBarcodePanel.OnMouseMove := SurukleMouseMove;
  FBarcodePanel.OnMouseUp := SurukleMouseUp;
  FBarcodeLabel.OnMouseDown := SurukleMouseDown;
  FBarcodeLabel.OnMouseMove := SurukleMouseMove;
  FBarcodeLabel.OnMouseUp := SurukleMouseUp;
end;

procedure TForm35.CreateDatePanel;
begin
  FDatePanel := TPanel.Create(FBackgroundPanel);
  FDatePanel.Parent := FBackgroundPanel;
  FDatePanel.Left := FEtiketEn - 150;
  FDatePanel.Top := FEtiketBoy - 30;
  FDatePanel.Color := clWhite;
  FDatePanel.Cursor := crSizeAll;
  FDatePanel.BevelOuter := bvNone;
  FDatePanel.Tag := 4;
  
  FDateLabel := TLabel.Create(FDatePanel);
  FDateLabel.Parent := FDatePanel;
  FDateLabel.Caption := FormatDateTime('dd.mm.yyyy HH:mm', Now);
  FDateLabel.Font.Name := ComboBoxFont.Text;
  FDateLabel.Font.Size := 8;
  FDateLabel.Font.Color := clGray;
  FDateLabel.AutoSize := True;
  FDateLabel.Left := 8;
  FDateLabel.Top := 5;
  FDateLabel.Cursor := crSizeAll;
  
  FDatePanel.Width := FDateLabel.Width + 16;
  FDatePanel.Height := FDateLabel.Height + 10;
  
  FDatePanel.OnMouseDown := SurukleMouseDown;
  FDatePanel.OnMouseMove := SurukleMouseMove;
  FDatePanel.OnMouseUp := SurukleMouseUp;
  FDateLabel.OnMouseDown := SurukleMouseDown;
  FDateLabel.OnMouseMove := SurukleMouseMove;
  FDateLabel.OnMouseUp := SurukleMouseUp;
end;

procedure TForm35.ClearAll;
begin
  if Assigned(FQRPanel) then FreeAndNil(FQRPanel);
  if Assigned(FProductPanel) then FreeAndNil(FProductPanel);
  if Assigned(FPricePanel) then FreeAndNil(FPricePanel);
  if Assigned(FBarcodePanel) then FreeAndNil(FBarcodePanel);
  if Assigned(FDatePanel) then FreeAndNil(FDatePanel);
  if Assigned(FBackgroundPanel) then FreeAndNil(FBackgroundPanel);
  
  FProductLabel := nil;
  FPriceLabel := nil;
  FBarcodeLabel := nil;
  FDateLabel := nil;
  
  FEtiketOlusturuldu := False;
end;

{ ============================================================================
  SÜRÜKLEME İŞLEMLERİ
  ============================================================================ }

procedure TForm35.SurukleMouseDown(Sender: TObject; Button: TMouseButton;
  Shift: TShiftState; X, Y: Integer);
begin
  if Button = mbLeft then
  begin
    FDragging := True;
    
    if Sender is TControl then
    begin
      FDragInfo.Control := TControl(Sender);
      
      { Panel'e kadar yukarı git }
      while not (FDragInfo.Control is TPanel) and (FDragInfo.Control.Parent <> nil) do
        FDragInfo.Control := FDragInfo.Control.Parent;
      
      if FDragInfo.Control is TPanel then
      begin
        FDragInfo.StartLeft := FDragInfo.Control.Left;
        FDragInfo.StartTop := FDragInfo.Control.Top;
        FDragInfo.StartX := X;
        FDragInfo.StartY := Y;
        FDragInfo.Control.BringToFront;
        LogStatusMessage('Sürükleme başladı...', 1);
      end;
    end;
  end;
end;

procedure TForm35.SurukleMouseMove(Sender: TObject; Shift: TShiftState; X, Y: Integer);
var
  NewLeft, NewTop: Integer;
begin
  if FDragging and (FDragInfo.Control <> nil) and (FDragInfo.Control is TPanel) then
  begin
    NewLeft := FDragInfo.StartLeft + (X - FDragInfo.StartX);
    NewTop := FDragInfo.StartTop + (Y - FDragInfo.StartY);
    
    { Sınırları kontrol et }
    NewLeft := Max(0, Min(NewLeft, FBackgroundPanel.Width - FDragInfo.Control.Width));
    NewTop := Max(0, Min(NewTop, FBackgroundPanel.Height - FDragInfo.Control.Height));

    FDragInfo.Control.Left := NewLeft;
    FDragInfo.Control.Top := NewTop;
    
    LogStatusMessage(Format('Konum: %d, %d', [NewLeft, NewTop]), 1);
  end;
end;

procedure TForm35.SurukleMouseUp(Sender: TObject; Button: TMouseButton;
  Shift: TShiftState; X, Y: Integer);
begin
  FDragging := False;
  FDragInfo.Control := nil;
  LogStatusMessage('Konum kaydedildi', 1);
end;

{ ============================================================================
  METIN STILLLERI VE GÜNCELLEME
  ============================================================================ }

procedure TForm35.UpdateTextStyles;
begin
  if not FEtiketOlusturuldu then
    Exit;
  
  { Ürün etiketi }
  if Assigned(FProductLabel) then
  begin
    FProductLabel.Font.Size := SpinEditUrunBoyut.Value;
    FProductLabel.Font.Name := ComboBoxFont.Text;
    if CheckBoxUrunBold.Checked then
      FProductLabel.Font.Style := [fsBold]
    else
      FProductLabel.Font.Style := [];
    
    if Assigned(FProductPanel) then
    begin
      FProductPanel.Width := FProductLabel.Width + 16;
      FProductPanel.Height := FProductLabel.Height + 16;
    end;
  end;
  
  { Fiyat etiketi }
  if Assigned(FPriceLabel) then
  begin
    FPriceLabel.Font.Size := SpinEditFiyatBoyut.Value;
    FPriceLabel.Font.Name := ComboBoxFont.Text;
    if CheckBoxFiyatBold.Checked then
      FPriceLabel.Font.Style := [fsBold]
    else
      FPriceLabel.Font.Style := [];
    
    if Assigned(FPricePanel) then
    begin
      FPricePanel.Width := FPriceLabel.Width + 16;
      FPricePanel.Height := FPriceLabel.Height + 16;
    end;
  end;
  
  { Barkod etiketi }
  if Assigned(FBarcodeLabel) then
  begin
    FBarcodeLabel.Font.Size := SpinEditBarkodBoyut.Value;
    FBarcodeLabel.Font.Name := ComboBoxFont.Text;
    if CheckBoxBarkodBold.Checked then
      FBarcodeLabel.Font.Style := [fsBold]
    else
      FBarcodeLabel.Font.Style := [];
    
    if Assigned(FBarcodePanel) then
    begin
      FBarcodePanel.Width := FBarcodeLabel.Width + 16;
      FBarcodePanel.Height := FBarcodeLabel.Height + 16;
    end;
  end;
  
  { Tarih etiketi }
  if Assigned(FDateLabel) then
  begin
    FDateLabel.Font.Name := ComboBoxFont.Text;
    if Assigned(FDatePanel) then
    begin
      FDatePanel.Width := FDateLabel.Width + 16;
      FDatePanel.Height := FDateLabel.Height + 10;
    end;
  end;
  
  LogStatusMessage('Metin stilleri güncellendi');
end;

procedure TForm35.UpdateLabelWithStockData;
begin
  if not FEtiketOlusturuldu then
    Exit;
  
  try
    { Etikettleri güncelle }
    if Assigned(FProductLabel) then
      FProductLabel.Caption := EditUrunAdi.Text;
    
    if Assigned(FPriceLabel) then
      FPriceLabel.Caption := EditFiyat.Text;
    
    if Assigned(FBarcodeLabel) then
      FBarcodeLabel.Caption := 'Barkod: ' + EditBarkod.Text;
    
    { QR Kodu yenile }
    BtnQRTestClick(Self);
    
    { Panel boyutlarını ayarla }
    if Assigned(FProductPanel) and Assigned(FProductLabel) then
    begin
      FProductPanel.Width := FProductLabel.Width + 16;
      FProductPanel.Height := FProductLabel.Height + 16;
    end;
    
    if Assigned(FPricePanel) and Assigned(FPriceLabel) then
    begin
      FPricePanel.Width := FPriceLabel.Width + 16;
      FPricePanel.Height := FPriceLabel.Height + 16;
    end;
    
    if Assigned(FBarcodePanel) and Assigned(FBarcodeLabel) then
    begin
      FBarcodePanel.Width := FBarcodeLabel.Width + 16;
      FBarcodePanel.Height := FBarcodeLabel.Height + 16;
    end;
    
    LogStatusMessage('Etiket stok verileriyle güncellendi');
    
  except
    on E: Exception do
      DisplayError('Güncelleme Hatası', E.Message);
  end;
end;

{ ============================================================================
  KONUM KAYDETME VE YÜKLEME
  ============================================================================ }

procedure TForm35.SavePositions;
var
  IniFile: TStringList;
  AppPath: string;
begin
  if not FEtiketOlusturuldu then
    Exit;
  
  IniFile := TStringList.Create;
  try
    AppPath := ExtractFilePath(Application.ExeName) + 'label_positions.ini';
    
    { Konumları kaydet }
    if Assigned(FQRPanel) then
      IniFile.Values['QR'] := Format('%d,%d', [FQRPanel.Left, FQRPanel.Top]);
    if Assigned(FProductPanel) then
      IniFile.Values['Product'] := Format('%d,%d', [FProductPanel.Left, FProductPanel.Top]);
    if Assigned(FPricePanel) then
      IniFile.Values['Price'] := Format('%d,%d', [FPricePanel.Left, FPricePanel.Top]);
    if Assigned(FBarcodePanel) then
      IniFile.Values['Barcode'] := Format('%d,%d', [FBarcodePanel.Left, FBarcodePanel.Top]);
    if Assigned(FDatePanel) then
      IniFile.Values['Date'] := Format('%d,%d', [FDatePanel.Left, FDatePanel.Top]);
    
    { Metin ayarlarını kaydet }
    IniFile.Values['FontName'] := ComboBoxFont.Text;
    IniFile.Values['ProductSize'] := IntToStr(SpinEditUrunBoyut.Value);
    IniFile.Values['PriceSize'] := IntToStr(SpinEditFiyatBoyut.Value);
    IniFile.Values['BarcodeSize'] := IntToStr(SpinEditBarkodBoyut.Value);
    IniFile.Values['ProductBold'] := BoolToStr(CheckBoxUrunBold.Checked, True);
    IniFile.Values['PriceBold'] := BoolToStr(CheckBoxFiyatBold.Checked, True);
    IniFile.Values['BarcodeBold'] := BoolToStr(CheckBoxBarkodBold.Checked, False);
    IniFile.Values['PriceType'] := IntToStr(ComboBoxFiyatTipi.ItemIndex);
    
    IniFile.SaveToFile(AppPath);
    
  finally
    IniFile.Free;
  end;
end;

procedure TForm35.LoadPositions;
var
  IniFile: TStringList;
  AppPath: string;
  s: string;
  p: Integer;
  x, y: Integer;
begin
  IniFile := TStringList.Create;
  try
    AppPath := ExtractFilePath(Application.ExeName) + 'label_positions.ini';
    
    if FileExists(AppPath) then
    begin
      IniFile.LoadFromFile(AppPath);
      
      { QR Konum }
      s := IniFile.Values['QR'];
      p := Pos(',', s);
      if p > 0 then
        if Assigned(FQRPanel) then
        begin
          x := StrToIntDef(Copy(s, 1, p-1), FQRPanel.Left);
          y := StrToIntDef(Copy(s, p+1, MaxInt), FQRPanel.Top);
          FQRPanel.SetBounds(x, y, FQRPanel.Width, FQRPanel.Height);
        end;
      
      { Ürün Konum }
      s := IniFile.Values['Product'];
      p := Pos(',', s);
      if p > 0 then
        if Assigned(FProductPanel) then
        begin
          x := StrToIntDef(Copy(s, 1, p-1), FProductPanel.Left);
          y := StrToIntDef(Copy(s, p+1, MaxInt), FProductPanel.Top);
          FProductPanel.SetBounds(x, y, FProductPanel.Width, FProductPanel.Height);
        end;
      
      { Fiyat Konum }
      s := IniFile.Values['Price'];
      p := Pos(',', s);
      if p > 0 then
        if Assigned(FPricePanel) then
        begin
          x := StrToIntDef(Copy(s, 1, p-1), FPricePanel.Left);
          y := StrToIntDef(Copy(s, p+1, MaxInt), FPricePanel.Top);
          FPricePanel.SetBounds(x, y, FPricePanel.Width, FPricePanel.Height);
        end;
      
      { Barkod Konum }
      s := IniFile.Values['Barcode'];
      p := Pos(',', s);
      if p > 0 then
        if Assigned(FBarcodePanel) then
        begin
          x := StrToIntDef(Copy(s, 1, p-1), FBarcodePanel.Left);
          y := StrToIntDef(Copy(s, p+1, MaxInt), FBarcodePanel.Top);
          FBarcodePanel.SetBounds(x, y, FBarcodePanel.Width, FBarcodePanel.Height);
        end;
      
      { Tarih Konum }
      s := IniFile.Values['Date'];
      p := Pos(',', s);
      if p > 0 then
        if Assigned(FDatePanel) then
        begin
          x := StrToIntDef(Copy(s, 1, p-1), FDatePanel.Left);
          y := StrToIntDef(Copy(s, p+1, MaxInt), FDatePanel.Top);
          FDatePanel.SetBounds(x, y, FDatePanel.Width, FDatePanel.Height);
        end;
      
      { Metin ayarlarını yükle }
      if IniFile.Values['FontName'] <> '' then
        ComboBoxFont.Text := IniFile.Values['FontName'];
      if IniFile.Values['ProductSize'] <> '' then
        SpinEditUrunBoyut.Value := StrToIntDef(IniFile.Values['ProductSize'], 14);
      if IniFile.Values['PriceSize'] <> '' then
        SpinEditFiyatBoyut.Value := StrToIntDef(IniFile.Values['PriceSize'], 20);
      if IniFile.Values['BarcodeSize'] <> '' then
        SpinEditBarkodBoyut.Value := StrToIntDef(IniFile.Values['BarcodeSize'], 9);
      if IniFile.Values['ProductBold'] <> '' then
        CheckBoxUrunBold.Checked := StrToBoolDef(IniFile.Values['ProductBold'], True);
      if IniFile.Values['PriceBold'] <> '' then
        CheckBoxFiyatBold.Checked := StrToBoolDef(IniFile.Values['PriceBold'], True);
      if IniFile.Values['BarcodeBold'] <> '' then
        CheckBoxBarkodBold.Checked := StrToBoolDef(IniFile.Values['BarcodeBold'], False);
      if IniFile.Values['PriceType'] <> '' then
        ComboBoxFiyatTipi.ItemIndex := StrToIntDef(IniFile.Values['PriceType'], 0);
      
      UpdateTextStyles;
    end;
  finally
    IniFile.Free;
  end;
end;

{ ============================================================================
  YARDIMCI METOTLAR
  ============================================================================ }

procedure TForm35.DisplayError(const Title, Message: string);
begin
  ShowMessage(Title + #13#10 + Message);
  LogStatusMessage('HATA: ' + Title);
end;

procedure TForm35.DisplaySuccess(const Message: string);
begin
  ShowMessage(Message);
  LogStatusMessage('BAŞARILI: ' + Message);
end;

procedure TForm35.LogStatusMessage(const Message: string; PanelIndex: Integer = 0);
begin
  if PanelIndex < StatusBar1.Panels.Count then
    StatusBar1.Panels[PanelIndex].Text := Message;
end;

end.
