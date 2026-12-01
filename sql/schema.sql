-- =============================================================================
--  Kâr Merkezi Kârlılık Raporu — tablo tanımları (SQL Server)
--  Raporun kendi tabloları (1-3) veri yükleme sayfası tarafından ilk içe aktarımda
--  da otomatik oluşturulur. 4-6 numaralı tablolar kurumda genellikle zaten vardır;
--  burada sayfaların beklediği asgari kolonlarla örneklenmiştir.
-- =============================================================================

-- 1) Muhasebe hareketleri (Excel'den yüklenen satırlar)
CREATE TABLE dbo.Karlilik_Hareketler (
    Id             uniqueidentifier NOT NULL CONSTRAINT PK_Karlilik_Hareketler PRIMARY KEY,
    Periyot        nvarchar(50)   NULL,   -- örn. 2026-03
    BoyutNumarasi  nvarchar(50)   NULL,   -- kâr merkezi kodu
    AltKod         nvarchar(50)   NULL,   -- alt hesap kodu (örn. 740.01.01.01)
    HesapMetin     nvarchar(500)  NULL,
    AnaHesap       nvarchar(200)  NULL,   -- eşlenen ana hesap grubu
    HareketMetni   nvarchar(1000) NULL,
    Fis            nvarchar(100)  NULL,
    Olusturan      nvarchar(200)  NULL,
    IslemTarihi    nvarchar(50)   NULL,   -- YYYY-AA-GG
    Tutar          decimal(19,4)  NULL,   -- borç (+) / alacak (-)
    Ay             nvarchar(50)   NULL
);
CREATE INDEX IX_Karlilik_Hareketler_Periyot ON dbo.Karlilik_Hareketler (Periyot, BoyutNumarasi);

-- 2) Periyot versiyon defteri (her yüklemede +1, Final = kilit)
CREATE TABLE dbo.Karlilik_Versiyonlar (
    Id               uniqueidentifier NOT NULL CONSTRAINT PK_Karlilik_Versiyonlar PRIMARY KEY,
    Periyot          nvarchar(50) NULL,
    Versiyon         int          NULL,
    FinalVersiyon    bit          NULL,
    GuncellemeTarihi datetime     NULL,
    KayitAdedi       int          NULL
);
CREATE UNIQUE INDEX UX_Karlilik_Versiyonlar_Periyot ON dbo.Karlilik_Versiyonlar (Periyot);

-- 3) Normalize birim sayıları (Excel'in 2. sheet'i) — "a) Normalize Birim Sayısı" satırı
CREATE TABLE dbo.Karlilik_BirimSayilari (
    Id            uniqueidentifier NOT NULL CONSTRAINT PK_Karlilik_BirimSayilari PRIMARY KEY,
    Periyot       nvarchar(50)  NULL,
    BoyutNumarasi nvarchar(50)  NULL,
    BirimSayisi   decimal(19,4) NULL
);

-- 4) Kâr merkezi listesi (filtre ve kolon başlıkları)
CREATE TABLE dbo.KarMerkezleri (
    Id            uniqueidentifier NOT NULL CONSTRAINT PK_KarMerkezleri PRIMARY KEY DEFAULT NEWID(),
    BoyutNumarasi nvarchar(50)  NOT NULL,   -- kâr merkezi kodu
    Aciklama      nvarchar(200) NULL,       -- kâr merkezi adı
    Aktif         bit           NULL
);

-- 5) Kâr merkezi sorumluları (salt okunur sayfadaki satır bazlı yetki)
CREATE TABLE dbo.KarMerkeziSorumlulari (
    Id              uniqueidentifier NOT NULL CONSTRAINT PK_KarMerkeziSorumlulari PRIMARY KEY DEFAULT NEWID(),
    PCCode          nvarchar(50) NOT NULL,  -- KarMerkezleri.BoyutNumarasi
    Sorumlu         uniqueidentifier NULL,  -- Employee.Id
    BirinciYonetici uniqueidentifier NULL,
    IkinciYonetici  uniqueidentifier NULL
);

-- 6) Kullanıcı / çalışan tabloları (kimlik çözümleme: Users.Name -> Users.Id = Employee.Id)
CREATE TABLE dbo.Users (
    Id   uniqueidentifier NOT NULL CONSTRAINT PK_Users PRIMARY KEY,
    Name nvarchar(100)    NOT NULL           -- oturum kullanıcı adı, örn. ad.soyad
);
CREATE TABLE dbo.Employee (
    Id                 uniqueidentifier NOT NULL CONSTRAINT PK_Employee PRIMARY KEY,
    RegistrationNumber nvarchar(50)  NULL,
    EMailAddress       nvarchar(200) NULL
);
