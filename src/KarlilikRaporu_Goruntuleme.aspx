<%@ Page Language="C#" AutoEventWireup="true" %>
<%@ Import Namespace="System.Data" %>
<%@ Import Namespace="System.Data.SqlClient" %>
<%@ Import Namespace="System.Text" %>
<%@ Import Namespace="System.Collections.Generic" %>
<%@ Import Namespace="System.Web.Script.Serialization" %>
<%--
    KarlilikRaporu_Goruntuleme.aspx
    Kâr Merkezi Kârlılık Raporu — SALT OKUNUR / YETKİYE GÖRE FİLTRELİ
    ----------------------------------------------------------------------------
    KarlilikRaporu_VeriYukleme.aspx'in görüntüleme amaçlı ikizi. İki temel farkı vardır:

    1) VERİ GİRİŞİ YOKTUR. Excel içe aktarım arayüzü ve ?action=import ucu
       kaldırılmıştır; sayfa veritabanına hiçbir yazma işlemi yapmaz.
       (Rapor/detay tablosunu Excel'e DIŞA aktarma özellikleri korunmuştur.)

    2) SATIR/KOLON BAZLI YETKİ. Sayfayı açan kişi yalnızca KarMerkeziSorumlulari
       tablosunda kendisine tanımlı kâr merkezlerini görür. Kullanıcının Employee.Id
       değeri Sorumlu, BirinciYonetici veya IkinciYonetici alanlarından herhangi
       birinde geçiyorsa ilgili kâr merkezi yetkili sayılır.
       Filtre listesi, pivot kolonları ve detay kayıtları bu kümeyle sınırlanır;
       filtreleme SUNUCUDA yapılır, yetkisiz kâr merkezi verisi tarayıcıya hiç gitmez.

    Uçlar (ScriptManager/WebMethod gerekmez):
      ?action=load        -> yetkili kâr merkezlerinin hareket + versiyon + birim sayısı verisi
      ?action=isletmeler  -> yalnızca yetkili kâr merkezleri ("BoyutNumarasi Aciklama")
      ?action=yetki       -> kurulum/teşhis: çözümlenen kullanıcı ve yetkili kâr merkezleri

    Kullanılan tablolar (hepsi salt okunur):
      Karlilik_Hareketler , Karlilik_Versiyonlar , Karlilik_BirimSayilari ,
      KarMerkezleri , KarMerkeziSorumlulari , Users , Employee
    Bu sayfanın SQL kullanıcısına yalnızca SELECT yetkisi vermeniz önerilir.

    KİMLİK ZİNCİRİ:
      User.Identity.Name ("ad.soyad")
        -> Users.Name = @k  =>  Users.Id
        -> (Users.Id = Employee.Id)
        -> KarMerkeziSorumlulari.Sorumlu / BirinciYonetici / IkinciYonetici
        -> yetkili kâr merkezi listesi

    KURULUM: web.config'e "KarlilikDb" bağlantı cümlesini ekleyin. Ardından
    ?action=yetki adresiyle kullanıcının doğru çözümlendiğini doğrulayın.
--%>
<script runat="server">
  // ============================================================================
  //  VERİTABANI BAĞLANTISI
  //  Bağlantı cümlesi koda yazılmaz; web.config içindeki <connectionStrings>
  //  bölümünden CONN_NAME adıyla okunur (örnek: web.config.example).
  // ============================================================================
  const string CONN_NAME = "KarlilikDb";

  //  Fiziksel tablo adları (veritabanındaki adlarla aynı varsayılır; farklıysa değiştirin)
  const string TBL_HAREKET    = "Karlilik_Hareketler";
  const string TBL_VERSIYON   = "Karlilik_Versiyonlar";
  const string TBL_KARMERKEZI = "KarMerkezleri";
  const string TBL_NORMALIZE  = "Karlilik_BirimSayilari";
  const string TBL_SORUMLU    = "KarMerkeziSorumlulari";        // kâr merkezi -> sorumlu/yönetici eşleştirmesi
  const string TBL_EMPLOYEE   = "Employee";                     // çalışan tablosu (Id = Users.Id)

  // ============================================================================
  //  KULLANICI ÇÖZÜMLEME
  //
  //  Nasıl çalışır:
  //    1) Sayfayı açan kişinin kullanıcı adı User.Identity.Name'den okunur
  //       (portal / Forms oturumu → örn. "ad.soyad").
  //    2) Bu ad TBL_USER tablosunun Name kolonunda aranıp Id bulunur.
  //       Kurulumda Users.Id ile Employee.Id AYNI değerdir; dolayısıyla bulunan
  //       Id doğrudan KarMerkeziSorumlulari.Sorumlu / BirinciYonetici / IkinciYonetici
  //       alanlarıyla karşılaştırılabilir.
  //    3) KarMerkeziSorumlulari'ndan o kullanıcıya ait PCCode (işletme) listesi çıkar.
  //
  //  Normalde aşağıdaki değerleri DEĞİŞTİRMENİZE GEREK YOKTUR. Kullanıcı tablosunun
  //  fiziksel adı farklıysa TBL_USER'ı düzeltin; sayfa yaygın adları
  //  (Users / User / Employee) sırayla otomatik dener.
  // ============================================================================
  //  Kullanıcı adının okunacağı yer:
  //    "IDENTITY"    : User.Identity.Name  (Forms/portal oturumu — VARSAYILAN)
  //    "SESSION"     : Session[SESSION_ANAHTARI]
  //    "WINDOWS"     : IIS Windows kimlik doğrulaması (LOGON_USER)
  //    "QUERYSTRING" : ?kullanici=...   (YALNIZCA TEST — üretimde kullanmayın)
  //    "SABIT"       : SABIT_KULLANICI  (test/demo)
  const string KULLANICI_KAYNAGI = "IDENTITY";

  //  Kullanıcı adı -> Id çevrimi için kullanılacak tablo
  const string TBL_USER      = "Users";
  const string USER_AD_KOLON = "Name";     // "ad.soyad" değerinin tutulduğu kolon
  const string USER_ID_KOLON = "Id";       // Employee.Id ile aynı olan kolon

  //  Yukarıdaki tablo/kolon işe yaramazsa çalıştırılacak KENDİ sorgunuz (@k = kullanıcı adı).
  //  Boş bırakılırsa TBL_USER üzerinden otomatik çözümleme yapılır.
  const string EMP_LOOKUP_SQL = "";

  const string SESSION_ANAHTARI  = "";             // KULLANICI_KAYNAGI="SESSION" ise
  const string QS_ANAHTARI       = "kullanici";    // KULLANICI_KAYNAGI="QUERYSTRING" ise
  const string SABIT_KULLANICI   = "";             // KULLANICI_KAYNAGI="SABIT" ise

  //  Tüm işletmeleri görebilecek kullanıcılar (kullanıcı adı veya Id, virgülle ayrılmış).
  //  Örn: "ad.soyad, diger.kullanici".  Boş bırakılırsa herkes yalnızca kendi işletmelerini görür.
  const string TAM_YETKILI_KULLANICILAR = "";

  //  KarMerkeziSorumlulari.PCCode alanı KarMerkezleri'nin GUID Id'sini tutuyorsa true yapın.
  //  (Varsayılan kurulumda PCCode alanı doğrudan kâr merkezi kodunu tuttuğu için false.)
  const bool   PCKOD_GUID_OLARAK_TUTULUYOR = false;
  // ============================================================================

  string ConnStr()
  {
      var cs = System.Configuration.ConfigurationManager.ConnectionStrings[CONN_NAME];
      if (cs == null || string.IsNullOrEmpty(cs.ConnectionString))
          throw new Exception("web.config içinde '" + CONN_NAME + "' bağlantı cümlesi bulunamadı.");
      return cs.ConnectionString;
  }

  protected void Page_Load(object sender, EventArgs e)
  {
      string action = Request.QueryString["action"];
      if (string.IsNullOrEmpty(action)) return; // normal sayfa render'ı

      Response.Clear();
      Response.ContentType = "application/json; charset=utf-8";
      Response.AddHeader("Cache-Control", "no-store");
      try
      {
          if (action == "load")            Response.Write(LoadJson());
          else if (action == "isletmeler") Response.Write(IsletmelerJson());
          else if (action == "yetki")      Response.Write(YetkiJson());
          else { Response.StatusCode = 400; Response.Write("{\"ok\":false,\"error\":\"Bilinmeyen istek\"}"); }
      }
      catch (Exception ex)
      {
          Response.StatusCode = 500;
          var ser = new JavaScriptSerializer();
          Response.Write("{\"ok\":false,\"error\":" + ser.Serialize(ex.Message) + "}");
      }
      Response.End();
  }

  // =========================== YETKİ ALTYAPISI ===============================
  class YetkiBilgisi
  {
      public string Raw = "";                       // oturumdan okunan ham değer
      public Guid?  Emp = null;                     // çözümlenen Employee.Id
      public bool   Tumu = false;                   // tam yetkili mi?
      public List<string> PCler = new List<string>();// yetkili işletme (BoyutNumarasi) listesi
      public string Hata = "";                      // çözümlenemediyse açıklama
      public string Iz  = "";                       // kimliğin nasıl çözüldüğü (teşhis)
  }

  // Oturum / IIS / querystring'ten ham kullanıcı değerini okur.
  string RawKullanici()
  {
      string v = null;
      string kaynak = (KULLANICI_KAYNAGI ?? "").ToUpperInvariant();
      if (kaynak == "IDENTITY")
      {
          // portal oturumu: giriş yapan kullanıcının adı (örn. "ad.soyad")
          if (User != null && User.Identity != null && User.Identity.IsAuthenticated)
              v = User.Identity.Name;
          if (string.IsNullOrEmpty(v)) v = Request.ServerVariables["LOGON_USER"];
      }
      else if (kaynak == "QUERYSTRING")
      {
          v = Request.QueryString[QS_ANAHTARI];
      }
      else if (kaynak == "SABIT")
      {
          v = SABIT_KULLANICI;
      }
      else if (kaynak == "WINDOWS")
      {
          v = Request.ServerVariables["LOGON_USER"];
          if (string.IsNullOrEmpty(v) && Request.LogonUserIdentity != null) v = Request.LogonUserIdentity.Name;
          if (!string.IsNullOrEmpty(v) && v.IndexOf('\\') >= 0) v = v.Substring(v.IndexOf('\\') + 1);
      }
      else // SESSION
      {
          if (Session != null)
          {
              if (!string.IsNullOrEmpty(SESSION_ANAHTARI))
              {
                  object o = Session[SESSION_ANAHTARI];
                  if (o != null) v = Convert.ToString(o);
              }
              else
              {
                  string[] adaylar = new string[] {
                      "UserID","USERID","UserId",
                      "LoginUserId","CurrentUserId","KullaniciId","KullaniciID","EmployeeId","EmployeeID" };
                  foreach (string k in adaylar)
                  {
                      object o = Session[k];
                      if (o != null && !string.IsNullOrEmpty(Convert.ToString(o))) { v = Convert.ToString(o); break; }
                  }
              }
          }
      }
      v = (v ?? "").Trim();
      if (v.IndexOf('\\') >= 0) v = v.Substring(v.IndexOf('\\') + 1);   // DOMAIN\kullanici -> kullanici
      return v;
  }

  static string TemizGuid(string s)
  {
      return (s ?? "").Trim().Replace("{", "").Replace("}", "");
  }

  // Bir tablo/kolon ikilisinin gerçekten var olup olmadığını kontrol eder
  bool KolonVarMi(SqlConnection cn, string tablo, string kolon)
  {
      using (var c = new SqlCommand(
          "SELECT COUNT(*) FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME=@t AND COLUMN_NAME=@c", cn))
      { c.Parameters.AddWithValue("@t", tablo); c.Parameters.AddWithValue("@c", kolon);
        return Convert.ToInt32(c.ExecuteScalar()) > 0; }
  }

  static Guid? GuidCevir(object o)
  {
      if (o == null || o == DBNull.Value) return null;
      if (o is Guid) return (Guid)o;
      Guid g;
      if (Guid.TryParse(TemizGuid(Convert.ToString(o)), out g)) return g;
      return null;
  }

  // Kullanıcı adını (örn. "ad.soyad") kullanıcı tablosundan Id'ye çevirir.
  // Users.Id = Employee.Id olduğu için dönen değer doğrudan
  // KarMerkeziSorumlulari alanlarıyla karşılaştırılabilir.
  Guid? EmployeeIdOf(SqlConnection cn, string raw, YetkiBilgisi y)
  {
      if (string.IsNullOrEmpty(raw)) return null;

      // 1) Zaten GUID ise doğrudan kullan
      Guid g;
      if (Guid.TryParse(TemizGuid(raw), out g)) { y.Iz = "Değer GUID olarak geldi"; return g; }

      // 2) Elle yazılmış sorgu varsa önce o denenir
      if (!string.IsNullOrEmpty(EMP_LOOKUP_SQL))
      {
          try
          {
              using (var c = new SqlCommand(EMP_LOOKUP_SQL, cn))
              {
                  c.Parameters.AddWithValue("@k", raw);
                  Guid? r = GuidCevir(c.ExecuteScalar());
                  if (r.HasValue) { y.Iz = "EMP_LOOKUP_SQL sorgusu"; return r; }
              }
          }
          catch (Exception ex) { y.Iz = "EMP_LOOKUP_SQL hata verdi: " + ex.Message + " · "; }
      }

      // 3) Kullanıcı tablosu üzerinden otomatik çözümleme (Users -> User -> Employee)
      var adaylar = new List<string>();
      if (!string.IsNullOrEmpty(TBL_USER)) adaylar.Add(TBL_USER);
      foreach (string t in new string[] { "Users", "User", TBL_EMPLOYEE })
          if (!adaylar.Contains(t)) adaylar.Add(t);

      foreach (string tablo in adaylar)
      {
          if (!KolonVarMi(cn, tablo, USER_AD_KOLON) || !KolonVarMi(cn, tablo, USER_ID_KOLON)) continue;
          string sql = "SELECT TOP 1 [" + USER_ID_KOLON + "] FROM [" + tablo + "] " +
                       "WHERE LTRIM(RTRIM([" + USER_AD_KOLON + "])) = @k";
          try
          {
              using (var c = new SqlCommand(sql, cn))
              {
                  c.Parameters.AddWithValue("@k", raw);
                  Guid? r = GuidCevir(c.ExecuteScalar());
                  if (r.HasValue) { y.Iz += tablo + "." + USER_AD_KOLON + " eşleşti"; return r; }
              }
          }
          catch { }
      }

      // 4) Son çare: Employee.RegistrationNumber / EMailAddress
      foreach (string kol in new string[] { "RegistrationNumber", "EMailAddress" })
      {
          if (!KolonVarMi(cn, TBL_EMPLOYEE, kol)) continue;
          try
          {
              using (var c = new SqlCommand(
                  "SELECT TOP 1 Id FROM [" + TBL_EMPLOYEE + "] WHERE LTRIM(RTRIM([" + kol + "])) = @k", cn))
              {
                  c.Parameters.AddWithValue("@k", raw);
                  Guid? r = GuidCevir(c.ExecuteScalar());
                  if (r.HasValue) { y.Iz += TBL_EMPLOYEE + "." + kol + " eşleşti"; return r; }
              }
          }
          catch { }
      }

      y.Iz += "hiçbir tabloda eşleşme bulunamadı";
      return null;
  }

  bool TamYetkiliMi(string raw, Guid? emp)
  {
      if (string.IsNullOrEmpty(TAM_YETKILI_KULLANICILAR)) return false;
      string[] parcalar = TAM_YETKILI_KULLANICILAR.Split(',');
      foreach (string p in parcalar)
      {
          string t = TemizGuid(p);
          if (t.Length == 0) continue;
          if (!string.IsNullOrEmpty(raw) && string.Equals(TemizGuid(raw), t, StringComparison.OrdinalIgnoreCase)) return true;
          if (emp.HasValue && string.Equals(emp.Value.ToString(), t, StringComparison.OrdinalIgnoreCase)) return true;
      }
      return false;
  }

  bool TableExists(SqlConnection cn, string name)
  {
      using (var c = new SqlCommand("SELECT CASE WHEN OBJECT_ID(@n,'U') IS NULL THEN 0 ELSE 1 END", cn))
      { c.Parameters.AddWithValue("@n", "[" + name + "]"); return Convert.ToInt32(c.ExecuteScalar()) == 1; }
  }

  // KarMerkeziSorumlulari: Sorumlu / BirinciYonetici / IkinciYonetici alanlarının herhangi
  // birinde kullanıcının Employee.Id'si geçen tüm PCCode (işletme) kayıtları.
  List<string> YetkiliPCler(SqlConnection cn, Guid emp)
  {
      var list = new List<string>();
      if (!TableExists(cn, TBL_SORUMLU)) return list;

      // Alanlar VarChar veya Guid tipinde olabildiği için hepsi nvarchar'a çevrilip
      // süslü parantezler temizlenerek büyük harfle karşılaştırılır.
      const string F1 = "UPPER(REPLACE(REPLACE(ISNULL(CONVERT(nvarchar(50), s.Sorumlu),''),'{',''),'}',''))";
      const string F2 = "UPPER(REPLACE(REPLACE(ISNULL(CONVERT(nvarchar(50), s.BirinciYonetici),''),'{',''),'}',''))";
      const string F3 = "UPPER(REPLACE(REPLACE(ISNULL(CONVERT(nvarchar(50), s.IkinciYonetici),''),'{',''),'}',''))";
      string kosul = "(" + F1 + " = @e OR " + F2 + " = @e OR " + F3 + " = @e)";

      string sql;
      if (PCKOD_GUID_OLARAK_TUTULUYOR)
          sql = "SELECT DISTINCT LTRIM(RTRIM(p.BoyutNumarasi)) FROM [" + TBL_SORUMLU + "] s " +
                "INNER JOIN [" + TBL_KARMERKEZI + "] p ON " +
                "UPPER(REPLACE(REPLACE(ISNULL(CONVERT(nvarchar(50), s.PCCode),''),'{',''),'}','')) = UPPER(CONVERT(nvarchar(50), p.Id)) " +
                "WHERE " + kosul + " AND p.BoyutNumarasi IS NOT NULL AND LTRIM(RTRIM(p.BoyutNumarasi)) <> ''";
      else
          sql = "SELECT DISTINCT LTRIM(RTRIM(s.PCCode)) FROM [" + TBL_SORUMLU + "] s " +
                "WHERE " + kosul + " AND s.PCCode IS NOT NULL AND LTRIM(RTRIM(s.PCCode)) <> ''";

      using (var c = new SqlCommand(sql, cn))
      {
          c.Parameters.AddWithValue("@e", emp.ToString().ToUpperInvariant());
          using (var rd = c.ExecuteReader())
              while (rd.Read()) { string v = SafeStr(rd, 0); if (v.Length > 0 && !list.Contains(v)) list.Add(v); }
      }
      return list;
  }

  YetkiBilgisi CozumleYetki(SqlConnection cn)
  {
      var y = new YetkiBilgisi();
      y.Raw = RawKullanici();
      if (string.IsNullOrEmpty(y.Raw))
      {
          y.Hata = "Oturum kullanıcısı okunamadı (User.Identity.Name boş). Sayfanın kurumsal portal ile aynı " +
                   "uygulama altında olduğundan ve kullanıcının giriş yapmış olduğundan emin olun.";
          return y;
      }
      y.Emp = EmployeeIdOf(cn, y.Raw, y);
      y.Tumu = TamYetkiliMi(y.Raw, y.Emp);
      if (y.Tumu) return y;                 // tam yetkili: PC filtresi uygulanmaz
      if (!y.Emp.HasValue)
      {
          y.Hata = "Kullanıcı ('" + y.Raw + "') kullanıcı tablosunda bulunamadı. " +
                   "TBL_USER / USER_AD_KOLON ayarlarını kontrol edin. (" + y.Iz + ")";
          return y;
      }
      y.PCler = YetkiliPCler(cn, y.Emp.Value);
      if (y.PCler.Count == 0)
          y.Hata = "Bu kullanıcıya (" + y.Raw + ") sorumlular tablosunda tanımlı işletme bulunamadı.";
      return y;
  }

  // IN (...) parametreli filtre üretir
  static string InClause(string col, List<string> vals, SqlCommand c, string prefix)
  {
      var ps = new List<string>();
      for (int i = 0; i < vals.Count; i++)
      { string pn = "@" + prefix + i; ps.Add(pn); c.Parameters.AddWithValue(pn, vals[i]); }
      return col + " IN (" + string.Join(",", ps.ToArray()) + ")";
  }

  // ---- ?action=yetki : kurulum/teşhis ucu (yalnızca çağıran kendi yetkisini görür)
  string YetkiJson()
  {
      using (var cn = new SqlConnection(ConnStr()))
      {
          cn.Open();
          var y = CozumleYetki(cn);
          var o = new Dictionary<string, object>();
          o["kaynak"]      = KULLANICI_KAYNAGI;
          o["kullaniciAdi"]= y.Raw;
          o["cozumleme"]   = y.Iz;
          o["employeeId"]  = y.Emp.HasValue ? y.Emp.Value.ToString() : "";
          o["tamYetkili"]  = y.Tumu;
          o["isletmeSayisi"] = y.PCler.Count;
          o["isletmeler"]  = y.PCler;
          o["hata"]        = y.Hata;
          return new JavaScriptSerializer { MaxJsonLength = int.MaxValue }.Serialize(o);
      }
  }

  // ---- ?action=load : Karlilik_Hareketler + versiyonlar + normalize (YETKİLİ işletmelerle sınırlı)
  string LoadJson()
  {
      var pcs = new List<string>();          var pcIdx = new Dictionary<string,int>();
      var cre = new List<string>();          var crIdx = new Dictionary<string,int>();
      var acc = new Dictionary<string,string[]>();
      var rows = new List<object[]>();
      var ver  = new Dictionary<string, object>();
      var norm = new Dictionary<string, object>();

      using (var cn = new SqlConnection(ConnStr()))
      {
          cn.Open();
          var y = CozumleYetki(cn);
          bool yetkisiz = !y.Tumu && y.PCler.Count == 0;

          if (!yetkisiz)
          {
              // --- hareket satırları ---
              if (TableExists(cn, TBL_HAREKET))
              using (var cmd = new SqlCommand())
              {
                  cmd.Connection = cn;
                  string sql = "SELECT BoyutNumarasi, AltKod, HesapMetin, AnaHesap, IslemTarihi, HareketMetni, " +
                               "Olusturan, Fis, Tutar, Ay, Periyot FROM [" + TBL_HAREKET + "]";
                  if (!y.Tumu) sql += " WHERE " + InClause("BoyutNumarasi", y.PCler, cmd, "pc");
                  cmd.CommandText = sql;
                  using (var rd = cmd.ExecuteReader())
                  {
                      while (rd.Read())
                      {
                          string pc   = SafeStr(rd, 0);
                          string alt  = SafeStr(rd, 1);
                          string met  = SafeStr(rd, 2);
                          string ana  = SafeStr(rd, 3);
                          string tar  = SafeStr(rd, 4);
                          string hrk  = SafeStr(rd, 5);
                          string olus = SafeStr(rd, 6);
                          string fis  = SafeStr(rd, 7);
                          double tut  = rd.IsDBNull(8) ? 0 : Convert.ToDouble(rd.GetValue(8));
                          string ay   = SafeStr(rd, 9);
                          string per  = SafeStr(rd, 10);
                          if (string.IsNullOrEmpty(ana)) ana = FallbackAna(alt);   // boş ana hesap koruması

                          int pi;
                          if (!pcIdx.TryGetValue(pc, out pi)) { pi = pcs.Count; pcIdx[pc] = pi; pcs.Add(pc); }
                          int ci;
                          if (!crIdx.TryGetValue(olus, out ci)) { ci = cre.Count; crIdx[olus] = ci; cre.Add(olus); }
                          if (!acc.ContainsKey(alt)) acc[alt] = new string[] { met, ana };

                          // istemcinin beklediği 9 alanlı satır: [pcIdx,altKod,tarih,hareket,crIdx,fis,tutar,ay,periyot]
                          rows.Add(new object[] { pi, alt, tar, hrk, ci, fis, tut, ay, per });
                      }
                  }
              }

              // --- versiyon defteri (periyot filtresi listesini besler) ---
              if (TableExists(cn, TBL_VERSIYON))
              using (var cmd = new SqlCommand(
                  "SELECT Periyot, Versiyon, FinalVersiyon, GuncellemeTarihi, KayitAdedi FROM [" + TBL_VERSIYON + "]", cn))
              using (var rd = cmd.ExecuteReader())
              {
                  while (rd.Read())
                  {
                      string per = SafeStr(rd, 0);
                      var o = new Dictionary<string, object>();
                      o["versiyon"]   = rd.IsDBNull(1) ? 1 : Convert.ToInt32(rd.GetValue(1));
                      o["final"]      = !rd.IsDBNull(2) && Convert.ToBoolean(rd.GetValue(2));
                      o["guncelleme"] = rd.IsDBNull(3) ? "—" : Convert.ToDateTime(rd.GetValue(3)).ToString("yyyy-MM-dd HH:mm", System.Globalization.CultureInfo.InvariantCulture);
                      o["adet"]       = rd.IsDBNull(4) ? 0 : Convert.ToInt32(rd.GetValue(4));
                      ver[per] = o;
                  }
              }

              // --- normalize birim sayıları : {periyot: {BoyutNumarasi: BirimSayisi}} ---
              if (TableExists(cn, TBL_NORMALIZE))
              using (var cmd = new SqlCommand())
              {
                  cmd.Connection = cn;
                  string sql = "SELECT Periyot, BoyutNumarasi, BirimSayisi FROM [" + TBL_NORMALIZE + "]";
                  if (!y.Tumu) sql += " WHERE " + InClause("BoyutNumarasi", y.PCler, cmd, "np");
                  cmd.CommandText = sql;
                  using (var rd = cmd.ExecuteReader())
                  {
                      while (rd.Read())
                      {
                          string per = SafeStr(rd, 0);
                          string pc  = SafeStr(rd, 1);
                          double tk  = rd.IsDBNull(2) ? 0 : Convert.ToDouble(rd.GetValue(2));
                          Dictionary<string, object> pm;
                          if (!norm.ContainsKey(per)) { pm = new Dictionary<string, object>(); norm[per] = pm; }
                          else pm = (Dictionary<string, object>)norm[per];
                          pm[pc] = tk;
                      }
                  }
              }
          }

          var kul = new Dictionary<string, object>();
          kul["ad"] = y.Raw;
          kul["employeeId"] = y.Emp.HasValue ? y.Emp.Value.ToString() : "";
          kul["tamYetkili"] = y.Tumu;
          kul["isletmeSayisi"] = y.Tumu ? -1 : y.PCler.Count;

          var payload = new Dictionary<string, object>();
          payload["pcs"] = pcs; payload["creators"] = cre; payload["accounts"] = acc;
          payload["rows"] = rows; payload["versiyonlar"] = ver; payload["normalize"] = norm;
          payload["yetki"] = y.PCler; payload["yetkisiz"] = yetkisiz;
          payload["kullanici"] = kul; payload["hata"] = y.Hata;
          return new JavaScriptSerializer { MaxJsonLength = int.MaxValue }.Serialize(payload);
      }
  }

  // ---- ?action=isletmeler : KarMerkezleri -> [{code,label}]  (YALNIZCA yetkili işletmeler)
  string IsletmelerJson()
  {
      var list = new List<object>();
      using (var cn = new SqlConnection(ConnStr()))
      {
          cn.Open();
          var y = CozumleYetki(cn);
          if (!y.Tumu && y.PCler.Count == 0)
              return new JavaScriptSerializer().Serialize(list);   // yetkisiz -> boş liste

          using (var cmd = new SqlCommand())
          {
              cmd.Connection = cn;
              string sql = "SELECT BoyutNumarasi, Aciklama FROM [" + TBL_KARMERKEZI + "] " +
                           "WHERE ISNULL(Aktif,1)=1 AND BoyutNumarasi IS NOT NULL AND LTRIM(RTRIM(BoyutNumarasi))<>''";
              if (!y.Tumu) sql += " AND " + InClause("LTRIM(RTRIM(BoyutNumarasi))", y.PCler, cmd, "pc");
              sql += " ORDER BY BoyutNumarasi";
              cmd.CommandText = sql;
              using (var rd = cmd.ExecuteReader())
              {
                  while (rd.Read())
                  {
                      string code = SafeStr(rd, 0);
                      string acik = SafeStr(rd, 1);
                      var o = new Dictionary<string, object>();
                      o["code"]  = code;
                      o["label"] = string.IsNullOrEmpty(acik) ? code : (code + " " + acik); // "BoyutNumarasi Aciklama"
                      list.Add(o);
                  }
              }
          }
      }
      return new JavaScriptSerializer { MaxJsonLength = int.MaxValue }.Serialize(list);
  }

  // ---- yardımcılar ----
  static string SafeStr(SqlDataReader rd, int i)
  { return rd.IsDBNull(i) ? "" : Convert.ToString(rd.GetValue(i), System.Globalization.CultureInfo.InvariantCulture); }
  // AnaHesap kolonu boş gelirse hesap kodu ön ekinden türet (veri hattındaki mantıkla aynı)
  static string FallbackAna(string k)
  {
      if (string.IsNullOrEmpty(k)) return "DİĞER GİDERLER";
      if (k.StartsWith("600") || k.StartsWith("601")) return "TOPLAM CİRO (IFRS)";
      if (k.StartsWith("602")) return "TOPLAM CİRO PRİMİ";
      // i) ŞÜPHELİ ALACAK KARŞILIĞI altındaki karşılık hesapları
      if (k.StartsWith("860.01") || k.StartsWith("644.01") || k.StartsWith("654.01")) return "ŞÜPHELİ ALACAK KARŞILIĞI";
      if (k.StartsWith("740.01")) return "HAMMADDE MALİYETİ";
      if (k.StartsWith("740.02") || k.StartsWith("770.02") || k.StartsWith("874.01.01") || k.StartsWith("877.01.01")) return "PERSONEL MALİYETİ";
      if (k.StartsWith("874.01.03") || k.StartsWith("877.01.03")) return "AMORTİSMAN GİDERLERİ";
      return "DİĞER GİDERLER";
  }
</script>
<!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>Kâr Merkezi Kârlılık Raporu (Salt Okunur)</title>
<script src="https://cdn.jsdelivr.net/npm/ag-grid-community@31.3.4/dist/ag-grid-community.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<style>
  :root{
    --hdr:#5b7c99; --hdr2:#6d8fad; --ana:#e3edf5; --ana-bd:#bcd0e0;
    --calc:#d7e8d7; --calc-bd:#b3d3b3; --line:#dfe6ec; --txt:#1f2d3a;
    --accent:#2f5f8a; --neg:#c0392b; --btn:#4a6fa5; --btn2:#3f51b5;
  }
  *{box-sizing:border-box}
  body{font-family:'Segoe UI',Tahoma,sans-serif;margin:0;background:#f4f6f8;color:var(--txt);font-size:13px}
  .wrap{padding:14px 18px}
  h1{font-size:18px;font-weight:600;margin:0 0 12px;color:#33475b}
  .toolbar{display:flex;align-items:flex-end;gap:14px;flex-wrap:wrap;background:#fff;border:1px solid var(--line);
           border-radius:6px;padding:10px 14px;margin-bottom:12px}
  .fld{display:flex;flex-direction:column;gap:3px}
  .fld label{font-size:11px;color:#7a8a99;font-weight:600;text-transform:uppercase;letter-spacing:.3px}
  .fld select{min-width:200px;padding:6px 8px;border:1px solid #c7d2db;border-radius:4px;background:#fff;font-size:13px}
  /* ---- çoklu seçim bileşeni ---- */
  .ms{position:relative}
  .ms .ms-hint{font-size:10px;color:#a4b1bd;font-weight:600;text-transform:none;letter-spacing:0}
  .ms-btn{min-width:210px;display:flex;align-items:center;justify-content:space-between;gap:8px;
          padding:6px 10px;border:1px solid #c7d2db;border-radius:4px;background:#fff;font-size:13px;cursor:pointer;color:var(--txt)}
  .ms-btn .ms-lbl{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
  .ms-btn .ms-car{color:#90a0ad;font-size:11px}
  .ms-pop{display:none;position:absolute;top:100%;left:0;z-index:60;margin-top:4px;width:260px;
          background:#fff;border:1px solid #c7d2db;border-radius:6px;box-shadow:0 8px 24px rgba(0,0,0,.14);padding:8px}
  .ms-pop.open{display:block}
  .ms-search{width:100%;padding:6px 8px;border:1px solid #d4dde4;border-radius:4px;font-size:13px;margin-bottom:6px}
  .ms-acts{display:flex;gap:12px;margin-bottom:6px}
  .ms-acts a{font-size:12px;color:var(--accent);text-decoration:none;font-weight:600}
  .ms-acts a:hover{text-decoration:underline}
  .ms-list{max-height:260px;overflow:auto}
  .ms-item{display:flex;align-items:center;gap:8px;padding:4px 6px;border-radius:4px;cursor:pointer;font-size:13px}
  .ms-item:hover{background:#f2f6fa}
  .ms-item input{width:15px;height:15px}
  .ms-item span{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
  .spacer{flex:1}
  .btn{border:none;border-radius:4px;padding:8px 16px;font-size:13px;font-weight:600;cursor:pointer;color:#fff}
  .btn.ghost{background:#fff;color:var(--accent);border:1px solid #c7d2db}
  .btn.blue{background:var(--btn)} .btn.indigo{background:var(--btn2)}
  .btn.icon{background:#1d7a46;padding:8px 11px}
  .btn:hover{filter:brightness(1.06)}
  .card{background:#fff;border:1px solid var(--line);border-radius:6px;overflow:hidden;margin-bottom:14px}
  .card .cap{display:flex;align-items:center;justify-content:space-between;padding:8px 12px;border-bottom:1px solid var(--line);
             background:#fafbfc;font-weight:600;color:#3b4a59}
  .cap .tools{display:flex;gap:10px;align-items:center}
  .cap .tools a{color:var(--accent);text-decoration:none;font-size:12px;cursor:pointer;font-weight:600}
  .cap .tools a:hover{text-decoration:underline}
  #pivot{height:520px;width:100%}
  #detail{height:280px;width:100%}

  /* AG Grid kurumsal görünüm */
  .ag-theme-quartz{
    --ag-font-size:12px; --ag-font-family:'Segoe UI',sans-serif;
    --ag-header-height:30px; --ag-row-height:26px; --ag-header-foreground-color:#fff;
    --ag-header-background-color:var(--hdr); --ag-odd-row-background-color:#fbfcfd;
    --ag-row-border-color:#eef2f5; --ag-border-color:#e3e9ee; --ag-cell-horizontal-border:1px solid #eef2f5;
    --ag-selected-row-background-color:#dcebf7; --ag-range-selection-border-color:var(--accent);
  }
  .ag-theme-quartz .ag-header-cell-label{font-weight:600}
  /* İşletme (PC) iki satırlı kolon başlığı: üstte kod, altta ad */
  .pc-hdr{display:flex;flex-direction:column;justify-content:center;align-items:flex-end;width:100%;line-height:1.15;padding:2px 0}
  .pc-hdr .pc-code{font-weight:700;color:#fff;font-size:12px;white-space:nowrap}
  .pc-hdr .pc-name{font-weight:400;font-size:10px;color:#e7eef5;max-width:100%;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
  .num{font-variant-numeric:tabular-nums;text-align:right}
  .num.neg{color:var(--neg)}
  /* satır tipleri */
  .row-ana .ag-cell{background:var(--ana)!important;font-weight:600}
  .row-calc .ag-cell{background:var(--calc)!important;font-weight:700}
  .row-total .ag-cell{font-weight:700}
  .acc{display:flex;align-items:center;gap:6px;height:100%}
  .caret{display:inline-flex;align-items:center;justify-content:center;width:16px;height:16px;border-radius:3px;
         cursor:pointer;background:rgba(47,95,138,.12);color:var(--accent);font-size:11px;font-weight:700;user-select:none}
  .caret.empty{visibility:hidden}
  .lett{font-weight:700;color:var(--accent);min-width:14px}
  .child-pad{padding-left:22px;color:#33475b;font-weight:400}
  .ag-cell.click-able{cursor:pointer}
  .badge{font-size:11px;color:#7a8a99}
  .btn.green{background:#1d7a46}
  .vtag{display:inline-block;font-size:11px;font-weight:600;padding:1px 7px;border-radius:10px;margin-left:6px}
  .vtag.ver{background:#e3edf5;color:var(--accent)}
  .vtag.final{background:#fdecea;color:#c0392b}
  /* ---- salt okunur / yetki bilgi çubukları ---- */
  .ro{font-size:11px;font-weight:600;color:#7a8a99;border:1px solid #d6dee6;background:#fff;
      border-radius:10px;padding:2px 8px;vertical-align:middle;margin-left:8px;text-transform:uppercase;letter-spacing:.3px}
  .ubadge{font-size:12px;color:#5b7c99;font-weight:600;white-space:nowrap}
  .ubadge b{color:#33475b}
  .warnbar{display:none;background:#fdecea;border:1px solid #f5c6c0;color:#a5342a;border-radius:6px;
           padding:10px 14px;margin-bottom:12px;font-size:13px}
  .warnbar.on{display:block}
</style>
</head>
<body>
<div class="wrap">
  <h1>Kâr Merkezi Kârlılık Raporu <span class="ro">salt okunur</span></h1>
  <div class="warnbar" id="yetkiUyari"></div>

  <div class="toolbar">
    <div class="fld ms" id="msIsletme">
      <label>İşletme</label>
      <button type="button" class="ms-btn" id="msIsletmeBtn"><span class="ms-lbl">Hepsi</span><span class="ms-car">▾</span></button>
      <div class="ms-pop" id="msIsletmePop">
        <input type="text" class="ms-search" placeholder="İşletme ara…" />
        <div class="ms-acts"><a href="#" data-a="clear">Temizle (Hepsi)</a></div>
        <div class="ms-list"></div>
      </div>
    </div>
    <div class="fld ms" id="msPeriod">
      <label>Period <span class="ms-hint" id="msPeriodHint"></span></label>
      <button type="button" class="ms-btn" id="msPeriodBtn"><span class="ms-lbl">Tümü</span><span class="ms-car">▾</span></button>
      <div class="ms-pop" id="msPeriodPop">
        <div class="ms-acts"><a href="#" data-a="clear">Temizle (Tümü)</a></div>
        <div class="ms-list"></div>
      </div>
    </div>
    <button class="btn ghost" id="btnRapor">+ Detaylı Rapor</button>
    <button class="btn ghost" id="btnToplam">Özet Rapor</button>
    <div class="spacer"></div>
    <span class="ubadge" id="userInfo"></span>
    <button class="btn icon" id="btnXls" title="Excel'e (.xlsx) aktar">⤓ Excel Dışarı Aktar</button>
    <button class="btn indigo" id="btnYenile">⟳ Yenile</button>
  </div>

  <div class="card">
    <div class="cap">
      <span id="pivotCap">Hesap Özeti <span class="badge" id="pivotInfo"></span></span>
    </div>
    <div id="pivot" class="ag-theme-quartz"></div>
  </div>

  <div class="card">
    <div class="cap">
      <span id="detailCap">Detay <span class="badge" id="detailInfo">— bir kaleme tıklayın</span></span>
      <span class="tools">
        <a id="detRefresh">⟳ Refresh</a>
        <a id="detXls">⤓ Excel</a>
      </span>
    </div>
    <div id="detail" class="ag-theme-quartz"></div>
  </div>
</div>

<script>
/* ====== VERİ KAYNAĞI: SQL Server (Karlilik_Hareketler tablosu) ====== */
/* indeksler: 0=pcIdx 1=altKod 2=tarih 3=hareket 4=creatorIdx 5=fis 6=tutar 7=ay */
const I_PC=0,I_ALT=1,I_DATE=2,I_HRK=3,I_CR=4,I_FIS=5,I_TUT=6,I_AY=7;

let PCS = [], CRE = [], ACC = {}, DATA = [];   // boş başlangıç — veriler ?action=load ile DB'den gelir
const pcIndexOf = {};
function reindexPCS(){ for(const k in pcIndexOf) delete pcIndexOf[k]; PCS.forEach((p,i)=>pcIndexOf[p]=i); }
reindexPCS();

/* ---------- kalıcı saklama (SQL Server) ----------
   Sayfa açılışta sunucudaki Karlilik_Hareketler + Karlilik_Versiyonlar tablolarından
   yükler; içe aktarımda yalnızca ilgili periyodun satırlarını DB'ye yazar. */
function dataUrl(action){ return location.pathname + '?action=' + action; }
async function loadFromServer(){
  try{
    const res=await fetch(dataUrl('load'),{method:'GET',cache:'no-store'});
    if(!res.ok){ YETKI.hata='Sunucudan veri alınamadı (HTTP '+res.status+').'; return false; }
    const d=await res.json();
    if(!d){ YETKI.hata='Sunucudan boş yanıt alındı.'; return false; }
    PCS=d.pcs||[]; CRE=d.creators||[]; ACC=d.accounts||{}; DATA=d.rows||[];
    normalizeAcc();          // hesap -> ana hesap özel eşleştirmesini uygula
    reindexPCS();
    for(const k in VERSIYONLAR) delete VERSIYONLAR[k];
    Object.assign(VERSIYONLAR, d.versiyonlar||{});
    NORM = d.normalize || {};
    YETKI.pcler   = d.yetki || [];
    YETKI.yetkisiz= !!d.yetkisiz;
    YETKI.tumu    = !!(d.kullanici && d.kullanici.tamYetkili);
    YETKI.emp     = (d.kullanici && d.kullanici.employeeId) || '';
    YETKI.hata    = d.hata || '';
    return true;
  }catch(e){ YETKI.hata='Veri yüklenemedi: '+e.message; return false; }
}

/* ---------- yetki durumu (sunucuda çözümlenir; burada yalnızca gösterilir) ---------- */
let YETKI={pcler:[], tumu:false, yetkisiz:false, emp:'', hata:''};
function applyYetki(){
  const uyari=document.getElementById('yetkiUyari');
  const info =document.getElementById('userInfo');
  if(YETKI.tumu){
    info.innerHTML='Yetki: <b>Tüm işletmeler</b>';
  }else{
    info.innerHTML='Yetkili işletme: <b>'+(YETKI.pcler.length)+'</b>';
  }
  if(YETKI.yetkisiz || YETKI.hata){
    uyari.className='warnbar on';
    uyari.textContent = YETKI.hata ||
      'Bu kullanıcıya tanımlı işletme bulunamadığı için görüntülenecek veri yok.';
  }else{
    uyari.className='warnbar'; uyari.textContent='';
  }
}
/* ---------- filtre işletme listesi (KarMerkezleri tablosundan) ----------
   ISLETMELER: [{code, label}] · label = "BoyutNumarasi Aciklama"
   ISLETME_ADI: code -> Aciklama (detay tablosunda işletme adı için) */
let ISLETMELER=[]; const ISLETME_ADI={};
async function loadIsletmeler(){
  try{
    const res=await fetch(dataUrl('isletmeler'),{method:'GET',cache:'no-store'});
    if(!res.ok) return false;
    const arr=await res.json();
    if(!Array.isArray(arr) || !arr.length) return false;
    ISLETMELER=arr;
    for(const k in ISLETME_ADI) delete ISLETME_ADI[k];
    arr.forEach(it=>{ const a=it.label.replace(it.code,'').trim(); ISLETME_ADI[it.code]=a||it.code; });
    return true;
  }catch(e){ return false; }   // önizleme -> PCS'ten türetilen liste kullanılır
}

/* ===================== PERİYOT / VERSİYON ALTYAPISI (eklendi) ===================== */
const I_PER = 8;   // satırdaki 9. alan: periyot anahtarı

/* NOT: Bu sayfada içe aktarım olmadığı için AltKod -> AnaHesap eşleştirme tablosuna
   (ALTMAP) ve periyot listesine gerek yoktur; ana hesap bilgisi Karlilik_Hareketler.AnaHesap
   kolonundan gelir (boşsa sunucudaki FallbackAna ile türetilir). */

/* Periyot -> {versiyon, final, guncelleme, adet} kayıt defteri.
   >>> ÜRETİM: Karlilik_Versiyonlar tablosuna karşılık gelir. */
const VERSIYONLAR = {};

/* Normalize birim sayıları: NORM[periyot][BoyutNumarasi] = birim sayısı.
   Excel'in 2. sheet'i (normalize) -> Karlilik_BirimSayilari tablosundan gelir. */
let NORM = {};


/* ====== HESAP -> ANA HESAP ÖZEL EŞLEŞTİRMESİ ======
   Bu kodlar hesap numarası ön ekine bakılarak yanlış gruba düşüyordu; burada
   açıkça doğru ana hesaba bağlanır. Sözlük HER YERDE (içe aktarım, DB'den
   yükleme, pivot) aynı sonucu verir; böylece daha önce yanlış AnaHesap ile
   kaydedilmiş satırlar da yeniden içe aktarmaya gerek kalmadan doğru gruplanır.

   i) ŞÜPHELİ ALACAK KARŞILIĞI  ve  h) TOPLAM CİRO PRİMİ  altındaki hesaplar
   işletme tarafından bildirilen listeye göre tanımlıdır. */
const SUPHELI = 'ŞÜPHELİ ALACAK KARŞILIĞI';
const CIRO_PRIMI = 'TOPLAM CİRO PRİMİ';
const ANA_OZEL = {
  /* ÖRNEK — işletmenin bildirdiği hesap listesi buraya girilir */
  /* --- i) ŞÜPHELİ ALACAK KARŞILIĞI --- */
  '860.01.01.01': SUPHELI,     // Şüpheli alacak karşılık giderleri
  '644.01.01.01': SUPHELI,     // Konusu kalmayan karşılıklar
  '654.01.01.01': SUPHELI,     // Karşılık giderleri (önceden e) DİĞER GİDERLER altına düşüyordu)
  /* --- h) TOPLAM CİRO PRİMİ --- */
  '602.01.01.01': CIRO_PRIMI,  // Ciro primi gelirleri
  '602.01.02.01': CIRO_PRIMI   // Komisyon gelirleri
};
/* Listede olmayan ama aynı ailelere ait kodlar için ön ek kuralı */
function anaOzelOnEk(k){
  if(!k) return null;
  if(k.startsWith('860.01')||k.startsWith('644.01')||k.startsWith('654.01')) return SUPHELI;
  if(k.startsWith('602')) return CIRO_PRIMI;
  return null;
}
/* Bir hesap kodunun ana hesabını düzeltir. mevcut = DB'den gelen AnaHesap. */
function anaDuzelt(kod, mevcut){
  return ANA_OZEL[kod] || anaOzelOnEk(kod) || mevcut || null;
}
/* DB'den gelen hesap sözlüğünü (ACC) özel eşleştirmeye göre düzeltir. */
function normalizeAcc(){
  for(const kod in ACC){
    const yeni = anaDuzelt(kod, ACC[kod][1]);
    if(yeni) ACC[kod][1] = yeni;
  }
}

/* ---- satır tanımı: harfler + ana/alt/hesaplanan kırılımı ---- */
const ROWDEF = [
  {kind:'calc', letter:'a', name:'Normalize Birim Sayısı', formula:'birim'},
  {kind:'ana',  letter:'b', key:'TOPLAM CİRO (IFRS)'},
  {kind:'ana',  letter:'c', key:'HAMMADDE MALİYETİ'},
  {kind:'ana',  letter:'d', key:'PERSONEL MALİYETİ'},
  {kind:'ana',  letter:'e', key:'DİĞER GİDERLER'},
  {kind:'ana',  letter:'f', key:'AMORTİSMAN GİDERLERİ'},
  {kind:'calc', letter:'g', name:'CONTRIBUTION', formula:'contribution'},
  {kind:'ana',  letter:'h', key:'TOPLAM CİRO PRİMİ'},
  /* i) artık hesaplanan değil GERÇEK ana hesaptır: ANA_OZEL ile bağlanan
     860.* / 644.* / 654.* kodlarından toplanır ve açılıp detayı görülebilir. */
  {kind:'ana',  letter:'i', key:'ŞÜPHELİ ALACAK KARŞILIĞI'},
  {kind:'calc', letter:'j', name:'GROSS PROFIT', formula:'gross'},
];

/* ====== HESAPLAMA KURALLARI ======
   ÖNEMLİ: Buradaki fonksiyon EKRANDA GÖRÜNEN değerlerle çalışır (işaret çevirme
   zaten uygulanmıştır). Böylece formüller raporda okunduğu gibi yazılır ve
   "g satırı b..f satırlarının toplamıdır" kuralı gözle doğrulanabilir.

     g) CONTRIBUTION  = b + c + d + e + f
        (b ciro, c hammadde, d personel, e diğer gider, f AMORTİSMAN — amortisman
         önceden toplama DAHİL DEĞİLDİ, düzeltildi.)
     j) GROSS PROFIT  = g + h + i
        (contribution + ciro primi + şüpheli alacak karşılığı)            */
function calcValue(formula, gor){
  const b = gor('TOPLAM CİRO (IFRS)'),   c = gor('HAMMADDE MALİYETİ'),
        d = gor('PERSONEL MALİYETİ'),    e = gor('DİĞER GİDERLER'),
        f = gor('AMORTİSMAN GİDERLERİ'), h = gor('TOPLAM CİRO PRİMİ'),
        i = gor(SUPHELI);
  const g = b + c + d + e + f;
  switch(formula){
    case 'contribution': return g;
    case 'gross':        return g + h + i;
    default:             return 0;
  }
}

/* ---------- seçim modeli (çoklu işletme + periyot) ----------
   SEL_I: seçili işletmeler (boş => Hepsi) · SEL_P: seçili periyotlar (boş => Tümü)
   Kural: tam olarak 1 işletme seçiliyse birden fazla periyot seçilebilir ve
   periyotlar KOLON olur. Aksi halde (çok/hepsi işletme) yalnızca tek periyot,
   işletmeler KOLON olur. */
let SEL_I=[], SEL_P=[];
function isOneBiz(){ return SEL_I.length===1; }
function enforceConstraint(){ if(!isOneBiz() && SEL_P.length>1) SEL_P=SEL_P.slice(0,1); }
function computeCols(){
  enforceConstraint();
  const periodMode = isOneBiz() && SEL_P.length>=2;
  let cols;
  if(periodMode){
    cols=[...SEL_P].sort().map(p=>({key:'per_'+p, header:p, kind:'period', period:p}));
  } else {
    // seçili işletmelerden yalnızca veride kaydı olanlar kolon olur (çakışmayı önler)
    const sel = SEL_I.filter(pc=>pcIndexOf[pc]!==undefined);
    const pcs = sel.length ? [...sel].sort((a,b)=>pcIndexOf[a]-pcIndexOf[b]) : (SEL_I.length ? [] : PCS);
    cols=pcs.map(pc=>({key:'pc_'+pcIndexOf[pc], header:pc, kind:'pc', pc:pc, idx:pcIndexOf[pc]}));
  }
  return {periodMode, cols};
}

/* ---------- toplulaştırma (seçili kolon boyutuna göre) ---------- */
let PIV=null, EXPANDED={}, CUR_COLS=[], CUR_MODE={periodMode:false};
function buildAgg(mode){
  const ana={}, alt={};
  const periodSet = SEL_P.length ? new Set(SEL_P) : null;               // null => tüm periyotlar
  const islSet    = SEL_I.length ? new Set(SEL_I.map(p=>pcIndexOf[p])) : null; // null => tüm PC
  const oneBizIdx = mode.periodMode ? pcIndexOf[SEL_I[0]] : null;
  for(const r of DATA){
    const meta=ACC[r[I_ALT]]; if(!meta) continue;
    const per=r[I_PER], pcIdx=r[I_PC], code=r[I_ALT], v=r[I_TUT], anaName=meta[1];
    let colKey;
    if(mode.periodMode){
      if(pcIdx!==oneBizIdx) continue;
      if(periodSet && !periodSet.has(per)) continue;
      colKey='per_'+per;
    } else {
      if(periodSet && !periodSet.has(per)) continue;
      if(islSet && !islSet.has(pcIdx)) continue;
      colKey='pc_'+pcIdx;
    }
    (ana[anaName]=ana[anaName]||{})[colKey]=(ana[anaName][colKey]||0)+v;
    let a=alt[code]; if(!a){a=alt[code]={ana:anaName,name:meta[0],vals:{}};}
    a.vals[colKey]=(a.vals[colKey]||0)+v;
  }
  /* Normalize birim sayıları: NORM[periyot][pc] -> kolon anahtarına topla
     (hareket verisiyle aynı periyot/işletme filtrelerine uyar). */
  const norm={};
  for(const per in NORM){
    if(periodSet && !periodSet.has(per)) continue;
    const pcMap=NORM[per];
    for(const pc in pcMap){
      const pcIdx=pcIndexOf[pc];
      const val=+pcMap[pc]||0;
      let colKey;
      if(mode.periodMode){
        if(pcIdx!==oneBizIdx) continue;
        colKey='per_'+per;
      } else {
        if(islSet && !islSet.has(pcIdx)) continue;
        if(pcIdx===undefined) continue;   // veride kolonu olmayan PC'yi atla
        colKey='pc_'+pcIdx;
      }
      norm[colKey]=(norm[colKey]||0)+val;
    }
  }
  return {ana,alt,norm};
}

/* ---------- pivot satırlarını (parent + açık çocuklar) üret ---------- */
function buildRows(){
  const mode=computeCols();
  CUR_MODE=mode; CUR_COLS=mode.cols;
  PIV=buildAgg(mode);
  const anaOf = name => (PIV.ana[name]||{});
  /* Normalize Birim Sayısı DIŞINDA gösterilen tüm değerler -1 ile çarpılır. */
  const SIGN=-1;
  const flip = o => { const r={}; for(const k in o) r[k]=SIGN*(o[k]||0); return r; };
  const rows=[];
  for(const def of ROWDEF){
    if(def.kind==='ana'){
      const vals=flip(anaOf(def.key));
      rows.push(mkRow('ana',def.letter,def.key,def.key,vals,true,null));
      if(EXPANDED[def.key]){
        const kids=Object.keys(PIV.alt).filter(k=>PIV.alt[k].ana===def.key).sort();
        for(const k of kids){
          const a=PIV.alt[k];
          rows.push(mkRow('alt','', k+'  '+a.name, def.key, flip(a.vals), false, k));
        }
      }
    } else if(def.formula==='birim'){
      // Normalize Birim Sayısı: 2. sheet verisinden (NORM) — İŞARET ÇEVRİLMEZ
      const vals={};
      for(const col of CUR_COLS){ vals[col.key]=(PIV.norm&&PIV.norm[col.key])||0; }
      rows.push(mkRow('calc',def.letter,def.name,def.name,vals,false,null));
    } else {
      /* diğer hesaplanan satırlar: GÖRÜNEN (işareti çevrilmiş) değerlerle hesaplanır;
         sonuç üzerinde AYRICA işaret çevirme UYGULANMAZ. */
      const vals={};
      for(const col of CUR_COLS){
        const gor = nm => SIGN*((PIV.ana[nm]||{})[col.key]||0);
        vals[col.key]=calcValue(def.formula,gor);
      }
      rows.push(mkRow('calc',def.letter,def.name,def.name,vals,false,null));
    }
  }
  return rows;
}
function mkRow(kind,letter,label,groupKey,vals,expandable,altkod){
  let total=0; for(const col of CUR_COLS){ total+=(vals[col.key]||0); }
  return {kind,letter,label,groupKey,vals,expandable,altkod,total};
}

/* ---------- ilk kolon: hesap adı + aç/kapa ---------- */
function accCellRenderer(p){
  const d=p.data; const el=document.createElement('div'); el.className='acc';
  if(d.kind==='alt'){
    el.innerHTML='<span class="child-pad">'+escapeHtml(d.label)+'</span>';
    return el;
  }
  const caret=document.createElement('span');
  caret.className='caret'+(d.expandable?'':' empty');
  caret.textContent = d.expandable ? (EXPANDED[d.groupKey]?'▾':'▸') : '';
  if(d.expandable){
    caret.addEventListener('click',ev=>{ev.stopPropagation();
      EXPANDED[d.groupKey]=!EXPANDED[d.groupKey]; refreshPivot(true);});
  }
  const lett=document.createElement('span'); lett.className='lett'; lett.textContent=d.letter?d.letter+')':'';
  const nm=document.createElement('span'); nm.textContent=d.label;
  el.appendChild(caret); el.appendChild(lett); el.appendChild(nm);
  return el;
}
function escapeHtml(s){return String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));}

/* ---------- sayı formatı ---------- */
const nf = new Intl.NumberFormat('tr-TR',{minimumFractionDigits:2,maximumFractionDigits:2});
function fmt(v){ return nf.format(v||0); }
function numCellClass(p){ return 'num click-able'+((p.value<0)?' neg':''); }

/* ---------- pivot grid ---------- */
let pivotApi=null, detailApi=null;
/* İşletme kolon başlığı iki satır — üstte kod (BoyutNumarasi), altta ad (Aciklama). */
class PcHeader{
  init(p){
    this.e=document.createElement('div'); this.e.className='pc-hdr';
    const code=escapeHtml(p.code||''); const name=escapeHtml(p.name||'');
    this.e.innerHTML='<div class="pc-code">'+code+'</div><div class="pc-name" title="'+name+'">'+(name||'&nbsp;')+'</div>';
  }
  getGui(){ return this.e; }
  refresh(){ return false; }
}
function dataColumns(){
  return CUR_COLS.map(col=>{
    const c={ colId:col.key, width:132, type:'rightAligned',
      valueGetter:p=>p.data.vals[col.key]||0,
      valueFormatter:p=>fmt(p.value),
      cellClass:numCellClass };
    if(col.kind==='pc'){
      c.headerName=col.pc;                                     // dışa aktarım / yedek metin
      c.headerComponent=PcHeader;
      c.headerComponentParams={code:col.pc, name:(ISLETME_ADI[col.pc]||'')};
    } else {
      c.headerName=col.header;                                 // periyot kolonları tek satır
    }
    return c;
  });
}
function pivotColumnDefs(){
  return [
    {headerName: (CUR_MODE.periodMode?'Hesap Adı (Periyot kolonları)':'Hesap Adı'), colId:'acc', pinned:'left', width:340,
     cellRenderer:accCellRenderer, sortable:false, filter:false},
    ...dataColumns(),
    {headerName:'Toplam', colId:'total', pinned:'right', width:150, type:'rightAligned',
     valueGetter:p=>p.data.total, valueFormatter:p=>fmt(p.value),
     cellClass:p=>'num click-able'+((p.value<0)?' neg':'')+' row-total'}
  ];
}

function pivotRowClass(p){
  if(!p.data) return '';
  if(p.data.kind==='ana') return 'row-ana';
  if(p.data.kind==='calc') return 'row-calc';
  return '';
}

function initPivot(){
  const rows=buildRows();   // CUR_COLS/CUR_MODE'u ayarlar (kolonlardan ÖNCE)
  const opts={
    columnDefs:pivotColumnDefs(),
    rowData:rows,
    headerHeight:44, rowHeight:26,
    suppressColumnVirtualisation:false,
    defaultColDef:{resizable:true,sortable:false,suppressMovable:true},
    getRowClass:pivotRowClass,
    onCellClicked:onPivotCellClicked,
    suppressCellFocus:false,
  };
  const div=document.getElementById('pivot');
  pivotApi=agGrid.createGrid(div,opts);
  updateInfo();
}
function refreshPivot(keepCols){
  if(!pivotApi) return;
  const rows=buildRows();
  if(!keepCols){ pivotApi.setGridOption('columnDefs',pivotColumnDefs()); }
  pivotApi.setGridOption('rowData',rows);
  updateInfo();
}
function rebuildPivot(){
  EXPANDED={};
  const rows=buildRows();
  pivotApi.setGridOption('columnDefs',pivotColumnDefs());
  pivotApi.setGridOption('rowData',rows);
  updateInfo();
}
function updateInfo(){
  let label;
  if(CUR_MODE.periodMode){
    label = (SEL_I[0]||'')+' · '+CUR_COLS.length+' periyot (kolon)';
  } else {
    const islTxt = SEL_I.length ? (SEL_I.length===1?SEL_I[0]:SEL_I.length+' işletme') : 'Tüm işletmeler';
    const perTxt = SEL_P.length ? (SEL_P.length===1?SEL_P[0]:SEL_P.length+' periyot') : 'tüm periyotlar';
    label = islTxt+' · '+perTxt+' · '+CUR_COLS.length+' kolon';
  }
  let extra='';
  if(SEL_P.length===1 && VERSIYONLAR[SEL_P[0]]){
    const v=VERSIYONLAR[SEL_P[0]];
    extra=' <span class="vtag ver">'+SEL_P[0]+' · v'+v.versiyon+'</span>'+(v.final?' <span class="vtag final">Final</span>':'');
  }
  document.getElementById('pivotInfo').innerHTML = '('+label+')'+extra;
}

/* ---------- hücre tıklama -> detay ---------- */
function onPivotCellClicked(e){
  const col=e.column.getColDef(); const d=e.data; if(!d) return;
  if(d.kind==='calc') { showDetail([], 'Hesaplanan satır — detay yok'); return; }

  // hedef alt hesap kodları
  let codes;
  if(d.kind==='alt'){ codes=new Set([d.altkod]); }
  else { codes=new Set(Object.keys(ACC).filter(k=>ACC[k][1]===d.groupKey)); }

  // tıklanan sütunun bağlamı
  const colId=col.colId||'';
  let colPcIdx=null, colPeriod=null, colLabel='';
  if(colId.indexOf('pc_')===0){ colPcIdx=parseInt(colId.slice(3)); colLabel=PCS[colPcIdx]; }
  else if(colId.indexOf('per_')===0){ colPeriod=colId.slice(4); colLabel='Periyot '+colPeriod; }

  // etkin seçim filtreleri (Toplam/Hesap Adı sütunlarında sütun bağlamı yok)
  const periodSet = SEL_P.length ? new Set(SEL_P) : null;
  const islSet    = SEL_I.length ? new Set(SEL_I.map(p=>pcIndexOf[p])) : null;
  const oneBizIdx = CUR_MODE.periodMode ? pcIndexOf[SEL_I[0]] : null;

  const out=[];
  for(const r of DATA){
    if(!codes.has(r[I_ALT])) continue;
    // periyot filtresi
    if(colPeriod!=null){ if(r[I_PER]!==colPeriod) continue; }
    else if(periodSet && !periodSet.has(r[I_PER])) continue;
    // işletme filtresi
    if(colPcIdx!=null){ if(r[I_PC]!==colPcIdx) continue; }
    else if(CUR_MODE.periodMode){ if(r[I_PC]!==oneBizIdx) continue; }
    else if(islSet && !islSet.has(r[I_PC])) continue;
    out.push(toDetail(r));
  }
  const accLabel = (d.kind==='alt') ? d.label : (d.letter+') '+d.label);
  const ctx = colLabel || (CUR_MODE.periodMode ? (SEL_I[0]||'') : (SEL_I.length? (SEL_I.length===1?SEL_I[0]:SEL_I.length+' işletme') : 'Tüm işletmeler'));
  showDetail(out, accLabel+'  •  '+ctx+'  ('+out.length+' kayıt)');
}
function grubuOf(pc){ return pc.replace(/C\d+$/,''); }   // PC100_01C1 -> PC100_01
function toDetail(r){
  const pc=PCS[r[I_PC]]; const meta=ACC[r[I_ALT]]||['',''];
  return {
    pccode:pc, isletme:(ISLETME_ADI[pc]||grubuOf(pc)),
    hesap:r[I_ALT]+' '+meta[0],
    tarih:r[I_DATE], hareket:r[I_HRK],
    olusturan:(r[I_CR]>=0?CRE[r[I_CR]]:''), fis:r[I_FIS],
    tutar:r[I_TUT]           // detay: ham hareket tutarı (DATA satırından — pivottaki işaret çevirme UYGULANMAZ)
  };
}

/* ---------- detay grid ---------- */
function initDetail(){
  const opts={
    columnDefs:[
      {headerName:'PC Code', field:'pccode', width:120},
      {headerName:'İşletme Adı', field:'isletme', width:130},
      {headerName:'Hesap Adı', field:'hesap', flex:2, minWidth:240},
      {headerName:'Tarih', field:'tarih', width:120},
      {headerName:'Hareket Metni', field:'hareket', flex:2, minWidth:240},
      {headerName:'Oluşturan', field:'olusturan', width:120},
      {headerName:'Fiş', field:'fis', width:110},
      {headerName:'Tutar', field:'tutar', width:130, type:'rightAligned',
       valueFormatter:p=>fmt(p.value),
       cellClass:p=>'num'+((p.value<0)?' neg':'')},
    ],
    rowData:[],
    headerHeight:30, rowHeight:26,
    defaultColDef:{resizable:true,sortable:true,filter:true},
    overlayNoRowsTemplate:'<span style="color:#90a0ad">Görüntülenecek kayıt yok — yukarıdan bir kaleme tıklayın.</span>'
  };
  detailApi=agGrid.createGrid(document.getElementById('detail'),opts);
}
let LAST_DETAIL=[];
function showDetail(rows,info){
  LAST_DETAIL=rows;
  detailApi.setGridOption('rowData',rows);
  document.getElementById('detailInfo').textContent = info||'';
}

/* ---------- Excel (.xlsx) dışa aktarım (SheetJS) ---------- */
function r2(x){ return Math.round((x||0)*100)/100; }
function styleNums(ws, firstDataRow, firstNumCol){
  if(!ws['!ref']) return;
  const ref=XLSX.utils.decode_range(ws['!ref']);
  for(let R=firstDataRow; R<=ref.e.r; R++){
    for(let C=firstNumCol; C<=ref.e.c; C++){
      const cell=ws[XLSX.utils.encode_cell({r:R,c:C})];
      if(cell && typeof cell.v==='number') cell.z='#,##0.00';
    }
  }
}
function exportPivotXlsx(){
  const rows=buildRows();   // güncel görünüm (seçim + açık satırlar)
  const colHead=c=> c.kind==='pc' ? (c.pc+' '+(ISLETME_ADI[c.pc]||'')).trim() : c.header;
  const header=['Hesap Adı', ...CUR_COLS.map(colHead), 'Toplam'];
  const aoa=[header];
  for(const r of rows){
    const first = (r.kind==='alt') ? ('    '+r.label) : ((r.letter?r.letter+') ':'')+r.label);
    const line=[first];
    for(const c of CUR_COLS) line.push(r2(r.vals[c.key]));
    line.push(r2(r.total));
    aoa.push(line);
  }
  const ws=XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols']=[{wch:42}, ...CUR_COLS.map(()=>({wch:15})), {wch:16}];
  styleNums(ws, 1, 1);
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Hesap Özeti');
  XLSX.writeFile(wb, 'Karlilik_Rapor.xlsx');
}
function exportDetailXlsx(){
  const header=['PC Code','İşletme Adı','Hesap','Tarih','Hareket Metni','Oluşturan','Fiş','Tutar'];
  const aoa=[header];
  for(const d of (LAST_DETAIL||[])){
    aoa.push([d.pccode, d.isletme, d.hesap, d.tarih, d.hareket, d.olusturan, d.fis, r2(d.tutar)]);
  }
  const ws=XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols']=[{wch:14},{wch:14},{wch:46},{wch:18},{wch:44},{wch:14},{wch:14},{wch:16}];
  styleNums(ws, 1, 7);   // Tutar (0-index 7) -> #,##0.00 biçimi
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Detay');
  XLSX.writeFile(wb, 'Karlilik_Detay.xlsx');
}

/* ---------- filtreler / toolbar (çoklu seçim bileşeni) ---------- */
function updatePeriodHint(){
  const el=document.getElementById('msPeriodHint');
  if(el) el.textContent = isOneBiz() ? '(çoklu seçilebilir)' : '(tek seçim)';
}
/* Yeniden kullanılabilir checkbox/radyo açılır seçici */
function makeMS(rootId, cfg){
  const root=document.getElementById(rootId);
  const btn =root.querySelector('.ms-btn');
  const pop =root.querySelector('.ms-pop');
  const list=root.querySelector('.ms-list');
  const search=root.querySelector('.ms-search');
  const lbl =root.querySelector('.ms-lbl');
  function updateLabel(){
    const sel=cfg.get();
    lbl.textContent = sel.length===0 ? cfg.allLabel : (sel.length===1 ? sel[0] : sel.length+' seçili');
  }
  function render(){
    const q=(search && search.value || '').toLowerCase();
    const sel=new Set(cfg.get());
    const single=cfg.single();
    list.innerHTML='';
    cfg.items().filter(it=>!q || it.label.toLowerCase().includes(q)).forEach(it=>{
      const row=document.createElement('label'); row.className='ms-item';
      const inp=document.createElement('input');
      inp.type= single ? 'radio' : 'checkbox'; inp.name=rootId+'_grp';
      inp.checked=sel.has(it.value);
      inp.addEventListener('change',()=>{
        let cur=cfg.get().slice();
        if(single){ cur=[it.value]; }
        else if(inp.checked){ if(!cur.includes(it.value)) cur.push(it.value); }
        else { cur=cur.filter(v=>v!==it.value); }
        cfg.set(cur); updateLabel(); cfg.onChange();
        if(single) render();   // radyo grubunu tazele
      });
      const sp=document.createElement('span'); sp.textContent=it.label; sp.title=it.label;
      row.appendChild(inp); row.appendChild(sp); list.appendChild(row);
    });
  }
  btn.addEventListener('click',e=>{
    e.stopPropagation();
    const willOpen=!pop.classList.contains('open');
    document.querySelectorAll('.ms-pop.open').forEach(p=>p.classList.remove('open'));
    if(willOpen){ pop.classList.add('open'); render(); if(search){ search.value=''; search.focus(); } }
  });
  pop.addEventListener('click',e=>e.stopPropagation());
  if(search) search.addEventListener('input',render);
  root.querySelectorAll('.ms-acts a').forEach(a=>a.addEventListener('click',e=>{
    e.preventDefault();
    cfg.set([]); updateLabel(); cfg.onChange(); render();
  }));
  return { refresh(){ updateLabel(); if(pop.classList.contains('open')) render(); }, render, updateLabel };
}

let msIsletme=null, msPeriod=null;
/* İşletme filtresi KarMerkezleri tablosundan gelir ("BoyutNumarasi Aciklama").
   Sunucu erişilemezse (önizleme) veri içindeki PC kodlarına düşer. */
function itemsIsletme(){
  if(ISLETMELER.length) return ISLETMELER.map(it=>({value:it.code, label:it.label}));
  return [...PCS].sort().map(pc=>({value:pc, label:pc}));
}
function isletmeKodlari(){
  return ISLETMELER.length ? ISLETMELER.map(it=>it.code) : PCS;
}
function itemsPeriod(){
  return Object.keys(VERSIYONLAR).sort().map(p=>{
    const v=VERSIYONLAR[p];
    return {value:p, label:p+' (v'+v.versiyon+(v.final?' · Final':'')+')'};
  });
}
function onIsletmeChange(){ enforceConstraint(); if(msPeriod) msPeriod.refresh(); updatePeriodHint(); rebuildPivot(); }
function onPeriodChange(){ enforceConstraint(); rebuildPivot(); }

function buildFilterWidgets(){
  // veri/işletme değişince geçersiz seçimleri ayıkla (işletme kümesi KarMerkezleri'ten)
  const pcset=new Set(isletmeKodlari());  SEL_I=SEL_I.filter(p=>pcset.has(p));
  const perset=new Set(Object.keys(VERSIYONLAR)); SEL_P=SEL_P.filter(p=>perset.has(p));
  if(!msIsletme){
    msIsletme=makeMS('msIsletme',{items:itemsIsletme, get:()=>SEL_I, set:v=>{SEL_I=v;}, single:()=>false, allLabel:'Hepsi', onChange:onIsletmeChange});
    msPeriod =makeMS('msPeriod', {items:itemsPeriod,  get:()=>SEL_P, set:v=>{SEL_P=v;}, single:()=>!isOneBiz(), allLabel:'Tümü', onChange:onPeriodChange});
  }
  msIsletme.refresh(); msPeriod.refresh(); updatePeriodHint();
}
/* Sunucudan veriyi yeniden çek (Yenile) */
async function reloadAll(){
  const btn=document.getElementById('btnYenile');
  const eski=btn.textContent; btn.textContent='⟳ Yükleniyor…'; btn.disabled=true;
  try{
    await loadIsletmeler();
    await loadFromServer();
    applyYetki();
    buildFilterWidgets();
    EXPANDED={}; rebuildPivot();
    showDetail([], '— bir kaleme tıklayın');
  } finally { btn.textContent=eski; btn.disabled=false; }
}

/* ---------- olaylar ---------- */
function wire(){
  document.getElementById('btnYenile').addEventListener('click',reloadAll);
  document.getElementById('btnRapor').addEventListener('click',()=>{ for(const d of ROWDEF) if(d.kind==='ana') EXPANDED[d.key]=true; refreshPivot(true); });
  document.getElementById('btnToplam').addEventListener('click',()=>{ EXPANDED={}; refreshPivot(true); });
  document.getElementById('btnXls').addEventListener('click',exportPivotXlsx);
  document.getElementById('detRefresh').addEventListener('click',()=>showDetail(LAST_DETAIL, document.getElementById('detailInfo').textContent));
  document.getElementById('detXls').addEventListener('click',exportDetailXlsx);
  // açılır seçicileri dışarı tıklayınca kapat
  document.addEventListener('click',()=>{ document.querySelectorAll('.ms-pop.open').forEach(p=>p.classList.remove('open')); });
}

document.addEventListener('DOMContentLoaded', async ()=>{
  await loadIsletmeler();                   // KarMerkezleri'ten YETKİLİ işletme listesi
  await loadFromServer();                   // Karlilik_Hareketler'dan YETKİLİ işletmelerin verisi
  applyYetki();                             // yetki rozeti / uyarı çubuğu
  buildFilterWidgets();
  initPivot();
  initDetail();
  wire();
});
</script>
</body>
</html>
