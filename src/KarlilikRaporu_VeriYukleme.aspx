<%@ Page Language="C#" AutoEventWireup="true" %>
<%@ Import Namespace="System.Data" %>
<%@ Import Namespace="System.Data.SqlClient" %>
<%@ Import Namespace="System.Text" %>
<%@ Import Namespace="System.Collections.Generic" %>
<%@ Import Namespace="System.Web.Script.Serialization" %>
<%--
    KarlilikRaporu_VeriYukleme.aspx
    Kâr Merkezi Kârlılık Raporu — VERİ YÜKLEME + RAPOR (yönetici sayfası)
    ----------------------------------------------------------------------------
    Amaç: ERP'den (SAP) dışa aktarılan muhasebe hareketlerini Excel ile içe almak,
    periyot bazında versiyonlayarak veritabanında saklamak ve kâr merkezi (işletme)
    kırılımında hiyerarşik bir kârlılık (P&L) raporu olarak göstermek.

    - Alt hesap kodları ana hesap gruplarına (ciro, hammadde, personel, diğer gider,
      amortisman, ciro primi, şüpheli alacak) eşlenir.
    - Pivot (ana hesap / alt hesap x kâr merkezi veya periyot) ve hesaplanan satırlar
      (CONTRIBUTION, GROSS PROFIT) tarayıcıda AG Grid ile üretilir.
    - Bir kaleme/hücreye tıklanınca alttaki detay tablosu ilgili hareketlerle dolar.

    Kalıcı saklama (SQL Server):
      Excel içe aktarımında ilgili periyodun eski satırları SİLİNİR, yenileri EKLENİR
      (tek transaction). Karlilik_Versiyonlar tablosunda versiyon +1 / final güncellenir.
      Final işaretlenen periyot kilitlenir, bir daha veri yüklenemez.
      Excel'in 2. sheet'i (normalize birim sayıları) Karlilik_BirimSayilari tablosuna
      yazılır ve pivottaki "Normalize Birim Sayısı" satırını besler.
      Filtredeki kâr merkezi listesi KarMerkezleri tablosundan "BoyutNumarasi Aciklama"
      olarak gelir. Kolon başlıkları iki satırdır: üstte kod, altta ad.

    Uçlar (ScriptManager/WebMethod gerekmez):
      ?action=load        -> hareket + versiyon + birim sayısı verisini JSON döner
      ?action=isletmeler  -> KarMerkezleri'nden "BoyutNumarasi Aciklama" listesi döner
      ?action=import (POST)-> {periyot, final, rows[], normalize[]} alır; DB'ye yazar

    Tablo tanımları: sql/schema.sql  (tablolar yoksa ilk içe aktarımda da oluşturulur)

    Ondalık ayracı (kültür) hatası ve çözümü için DCell() açıklamasına bakın.

    NOT: İçe aktarım POST gövdesi büyük olabilir (~25K satır -> birkaç MB).
    Gerekirse web.config'de istek boyutu sınırlarını artırın:
      <system.web><httpRuntime maxRequestLength="51200" /></system.web>
      <system.webServer><security><requestFiltering><requestLimits
        maxAllowedContentLength="52428800" /></requestFiltering></security></system.webServer>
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
          else if (action == "import" &&
                   string.Equals(Request.HttpMethod, "POST", StringComparison.OrdinalIgnoreCase))
                                           Response.Write(ImportJson());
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

  // ---- ?action=load : Karlilik_Hareketler + Karlilik_Versiyonlar -> {pcs,creators,accounts,rows,versiyonlar}
  // Tablo var mı? (OBJECT_ID ile)
  bool TableExists(SqlConnection cn, string name, SqlTransaction tx)
  {
      using (var c = new SqlCommand("SELECT CASE WHEN OBJECT_ID(@n,'U') IS NULL THEN 0 ELSE 1 END", cn, tx))
      { c.Parameters.AddWithValue("@n", "[" + name + "]"); return Convert.ToInt32(c.ExecuteScalar()) == 1; }
  }

  // Yardımcı tabloları (yoksa) oluşturur; böylece tablolar henüz oluşturulmamışsa bile
  // import "Invalid object name" ile patlamaz. (SQL kullanıcısında CREATE TABLE yetkisi gerekir.)
  void EnsureTables(SqlConnection cn, SqlTransaction tx)
  {
      string ddl =
        "IF OBJECT_ID(N'[" + TBL_HAREKET + "]','U') IS NULL CREATE TABLE [" + TBL_HAREKET + "] (" +
        " Id uniqueidentifier NOT NULL, Periyot nvarchar(50) NULL, BoyutNumarasi nvarchar(50) NULL," +
        " AltKod nvarchar(50) NULL, HesapMetin nvarchar(500) NULL, AnaHesap nvarchar(200) NULL," +
        " HareketMetni nvarchar(1000) NULL, Fis nvarchar(100) NULL, Olusturan nvarchar(200) NULL," +
        " IslemTarihi nvarchar(50) NULL, Tutar decimal(19,4) NULL, Ay nvarchar(50) NULL );" +
        "IF OBJECT_ID(N'[" + TBL_VERSIYON + "]','U') IS NULL CREATE TABLE [" + TBL_VERSIYON + "] (" +
        " Id uniqueidentifier NOT NULL, Periyot nvarchar(50) NULL, Versiyon int NULL," +
        " FinalVersiyon bit NULL, GuncellemeTarihi datetime NULL, KayitAdedi int NULL );" +
        "IF OBJECT_ID(N'[" + TBL_NORMALIZE + "]','U') IS NULL CREATE TABLE [" + TBL_NORMALIZE + "] (" +
        " Id uniqueidentifier NOT NULL, Periyot nvarchar(50) NULL, BoyutNumarasi nvarchar(50) NULL," +
        " BirimSayisi decimal(19,4) NULL );";
      using (var c = new SqlCommand(ddl, cn, tx)) c.ExecuteNonQuery();
  }

  string LoadJson()
  {
      var pcs = new List<string>();          var pcIdx = new Dictionary<string,int>();
      var cre = new List<string>();          var crIdx = new Dictionary<string,int>();
      var acc = new Dictionary<string,string[]>();
      var rows = new List<object[]>();

      using (var cn = new SqlConnection(ConnStr()))
      {
          cn.Open();
          // --- hareket satırları ---
          if (TableExists(cn, TBL_HAREKET, null))
          using (var cmd = new SqlCommand(
              "SELECT BoyutNumarasi, AltKod, HesapMetin, AnaHesap, IslemTarihi, HareketMetni, " +
              "Olusturan, Fis, Tutar, Ay, Periyot FROM [" + TBL_HAREKET + "]", cn))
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

                  int pi;
                  if (!pcIdx.TryGetValue(pc, out pi)) { pi = pcs.Count; pcIdx[pc] = pi; pcs.Add(pc); }
                  int ci;
                  if (!crIdx.TryGetValue(olus, out ci)) { ci = cre.Count; crIdx[olus] = ci; cre.Add(olus); }
                  if (!acc.ContainsKey(alt)) acc[alt] = new string[] { met, ana };

                  // istemcinin beklediği 9 alanlı satır: [pcIdx,altKod,tarih,hareket,crIdx,fis,tutar,ay,periyot]
                  rows.Add(new object[] { pi, alt, tar, hrk, ci, fis, tut, ay, per });
              }
          }

          // --- versiyon defteri ---
          var ver = new Dictionary<string, object>();
          if (TableExists(cn, TBL_VERSIYON, null))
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
          var norm = new Dictionary<string, object>();
          if (TableExists(cn, TBL_NORMALIZE, null))
          using (var cmd = new SqlCommand(
              "SELECT Periyot, BoyutNumarasi, BirimSayisi FROM [" + TBL_NORMALIZE + "]", cn))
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

          var payload = new Dictionary<string, object>();
          payload["pcs"] = pcs; payload["creators"] = cre; payload["accounts"] = acc;
          payload["rows"] = rows; payload["versiyonlar"] = ver; payload["normalize"] = norm;
          return new JavaScriptSerializer { MaxJsonLength = int.MaxValue }.Serialize(payload);
      }
  }

  // ---- ?action=isletmeler : KarMerkezleri -> [{code,label}]  (label = "BoyutNumarasi Aciklama")
  string IsletmelerJson()
  {
      var list = new List<object>();
      using (var cn = new SqlConnection(ConnStr()))
      {
          cn.Open();
          // Aktif kolonu varsa aktif işletmeler önce gelir; yoksa bu WHERE'i kaldırın.
          using (var cmd = new SqlCommand(
              "SELECT BoyutNumarasi, Aciklama FROM [" + TBL_KARMERKEZI + "] " +
              "WHERE ISNULL(Aktif,1)=1 AND BoyutNumarasi IS NOT NULL AND LTRIM(RTRIM(BoyutNumarasi))<>'' " +
              "ORDER BY BoyutNumarasi", cn))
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
      return new JavaScriptSerializer { MaxJsonLength = int.MaxValue }.Serialize(list);
  }

  // ---- ?action=import (POST) : {periyot, final, rows:[{...}]} -> Karlilik_Hareketler'a yazar + versiyon
  string ImportJson()
  {
      string body;
      using (var reader = new System.IO.StreamReader(Request.InputStream, Encoding.UTF8))
          body = reader.ReadToEnd();
      var ser = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
      var req = (Dictionary<string, object>)ser.DeserializeObject(body);

      string periyot = Convert.ToString(req["periyot"]);
      bool isFinal   = req.ContainsKey("final") && Convert.ToBoolean(req["final"]);
      var rowsArr    = (object[])req["rows"];
      if (string.IsNullOrEmpty(periyot)) throw new Exception("Periyot boş olamaz.");

      using (var cn = new SqlConnection(ConnStr()))
      {
          cn.Open();
          using (var tx = cn.BeginTransaction())
          {
              EnsureTables(cn, tx);   // Karlilik_Hareketler / Karlilik_Versiyonlar / Karlilik_BirimSayilari yoksa oluştur

              // final kilidi kontrolü + mevcut versiyon
              int mevcutVer = 0; bool mevcutFinal = false; bool varMi = false;
              using (var c = new SqlCommand(
                  "SELECT Versiyon, FinalVersiyon FROM [" + TBL_VERSIYON + "] WHERE Periyot=@p", cn, tx))
              {
                  c.Parameters.AddWithValue("@p", periyot);
                  using (var rd = c.ExecuteReader())
                      if (rd.Read()) { varMi = true; mevcutVer = rd.IsDBNull(0)?0:Convert.ToInt32(rd.GetValue(0));
                                       mevcutFinal = !rd.IsDBNull(1) && Convert.ToBoolean(rd.GetValue(1)); }
              }
              if (varMi && mevcutFinal)
                  throw new Exception("Bu periyot Final olarak kilitli; veri girişi yapılamaz.");

              // ilgili periyodun eski satırlarını sil
              using (var c = new SqlCommand("DELETE FROM [" + TBL_HAREKET + "] WHERE Periyot=@p", cn, tx))
              { c.Parameters.AddWithValue("@p", periyot); c.ExecuteNonQuery(); }

              // yeni satırları TOPLU ekle (SqlBulkCopy — ~28K satır için hızlı)
              var dt = new DataTable();
              dt.Columns.Add("Id",            typeof(Guid));
              dt.Columns.Add("Periyot",       typeof(string));
              dt.Columns.Add("BoyutNumarasi", typeof(string));
              dt.Columns.Add("AltKod",        typeof(string));
              dt.Columns.Add("HesapMetin",    typeof(string));
              dt.Columns.Add("AnaHesap",      typeof(string));
              dt.Columns.Add("HareketMetni",  typeof(string));
              dt.Columns.Add("Fis",           typeof(string));
              dt.Columns.Add("Olusturan",     typeof(string));
              dt.Columns.Add("IslemTarihi",   typeof(string));
              dt.Columns.Add("Tutar",         typeof(decimal));
              dt.Columns.Add("Ay",            typeof(string));
              foreach (object ro in rowsArr)
              {
                  var r = (Dictionary<string, object>)ro;
                  dt.Rows.Add(
                      Guid.NewGuid(), periyot,
                      SVal(r,"BoyutNumarasi"), SVal(r,"AltKod"), SVal(r,"HesapMetin"),
                      SVal(r,"AnaHesap"),      SVal(r,"HareketMetni"), SVal(r,"Fis"),
                      SVal(r,"Olusturan"),     SVal(r,"IslemTarihi"),
                      DCell(r,"Tutar"),        SVal(r,"Ay"));
              }
              int adet = dt.Rows.Count;
              using (var bulk = new SqlBulkCopy(cn, SqlBulkCopyOptions.Default, tx))
              {
                  bulk.DestinationTableName = "[" + TBL_HAREKET + "]";
                  bulk.BatchSize        = 5000;   // 5K'lık partiler
                  bulk.BulkCopyTimeout  = 600;    // saniye
                  foreach (DataColumn col in dt.Columns)
                      bulk.ColumnMappings.Add(col.ColumnName, col.ColumnName);
                  bulk.WriteToServer(dt);
              }

              // --- normalize birim sayıları (2. sheet) : periyodun eskisini sil, yenisini ekle ---
              using (var c = new SqlCommand("DELETE FROM [" + TBL_NORMALIZE + "] WHERE Periyot=@p", cn, tx))
              { c.Parameters.AddWithValue("@p", periyot); c.ExecuteNonQuery(); }
              int normAdet = 0;
              if (req.ContainsKey("normalize") && req["normalize"] != null)
              {
                  var normArr = (object[])req["normalize"];
                  string insN = "INSERT INTO [" + TBL_NORMALIZE + "] (Id, Periyot, BoyutNumarasi, BirimSayisi) " +
                                "VALUES (NEWID(), @p, @b, @t)";
                  foreach (object no in normArr)
                  {
                      var n = (Dictionary<string, object>)no;
                      object boyut = SVal(n, "BoyutNumarasi");
                      if (boyut == DBNull.Value || string.IsNullOrEmpty(Convert.ToString(boyut))) continue;
                      using (var c = new SqlCommand(insN, cn, tx))
                      {
                          c.Parameters.AddWithValue("@p", periyot);
                          c.Parameters.AddWithValue("@b", boyut);
                          c.Parameters.AddWithValue("@t", DCell(n, "BirimSayisi"));
                          c.ExecuteNonQuery(); normAdet++;
                      }
                  }
              }

              // versiyon defterini güncelle (upsert)
              int yeniVer = varMi ? mevcutVer + 1 : 1;
              string upd = varMi
                  ? "UPDATE [" + TBL_VERSIYON + "] SET Versiyon=@v, FinalVersiyon=@f, GuncellemeTarihi=@g, KayitAdedi=@a WHERE Periyot=@p"
                  : "INSERT INTO [" + TBL_VERSIYON + "] (Id, Periyot, Versiyon, FinalVersiyon, GuncellemeTarihi, KayitAdedi) VALUES (NEWID(), @p, @v, @f, @g, @a)";
              using (var c = new SqlCommand(upd, cn, tx))
              {
                  c.Parameters.AddWithValue("@p", periyot);
                  c.Parameters.AddWithValue("@v", yeniVer);
                  c.Parameters.AddWithValue("@f", isFinal);
                  c.Parameters.AddWithValue("@g", DateTime.Now);
                  c.Parameters.AddWithValue("@a", adet);
                  c.ExecuteNonQuery();
              }

              tx.Commit();
              var res = new Dictionary<string, object> { {"ok",true}, {"versiyon",yeniVer}, {"adet",adet}, {"normAdet",normAdet} };
              return ser.Serialize(res);
          }
      }
  }

  // ---- yardımcılar ----
  static string SafeStr(SqlDataReader rd, int i)
  { return rd.IsDBNull(i) ? "" : Convert.ToString(rd.GetValue(i), System.Globalization.CultureInfo.InvariantCulture); }
  static object SVal(Dictionary<string, object> r, string k)
  {
      object v;
      if (!r.TryGetValue(k, out v) || v == null || v == DBNull.Value) return DBNull.Value;
      // InvariantCulture: sayı içeren metin alanları da sunucu kültüründen etkilenmesin
      return (object)Convert.ToString(v, System.Globalization.CultureInfo.InvariantCulture);
  }
  // ---------------------------------------------------------------------------
  //  DCell — JSON'dan gelen sayıyı decimal'e çevirir.
  //
  //  DİKKAT / GEÇMİŞ HATA: Bu metot eskiden şöyleydi:
  //      decimal.TryParse(Convert.ToString(v), NumberStyles.Any, InvariantCulture, out d)
  //  Convert.ToString(v) SUNUCUNUN KÜLTÜRÜNÜ kullanır. Sunucu tr-TR olduğunda
  //  16382.07 sayısı önce "16382,07" metnine dönüyor, sonra InvariantCulture ile
  //  ayrıştırıldığında virgül BİNLİK ayracı sayıldığı için 1638207 (x100) oluyordu.
  //  Sonuç: iki ondalıklı tutarlar x100, tek ondalıklılar x10 kaydediliyor; toplamlar
  //  şişiyor ve karışık işaretli satırlarda toplamın YÖNÜ bile değişebiliyordu.
  //
  //  Çözüm: sayısal tipler metne hiç çevrilmeden doğrudan dönüştürülür. Yalnızca
  //  değer gerçekten metinse ayrıştırma yapılır ve orada da hem "1234.56" hem
  //  "1234,56" biçimleri doğru okunur.
  // ---------------------------------------------------------------------------
  static decimal DCell(Dictionary<string, object> r, string k)
  {
      object v;
      if (!r.TryGetValue(k, out v) || v == null || v == DBNull.Value) return 0m;

      // 1) Sayısal tipler: metne çevirmeden doğrudan (kültürden etkilenmez)
      if (v is decimal) return (decimal)v;
      if (v is double)  { double dd = (double)v;  return double.IsNaN(dd) || double.IsInfinity(dd) ? 0m : (decimal)dd; }
      if (v is float)   { float ff = (float)v;    return float.IsNaN(ff)  || float.IsInfinity(ff)  ? 0m : (decimal)ff; }
      if (v is int)  return (int)v;
      if (v is long) return (long)v;
      if (v is short) return (short)v;
      if (v is byte)  return (byte)v;
      if (v is bool)  return ((bool)v) ? 1m : 0m;

      // 2) Metin: hem "1234.56" hem "1234,56" biçimini doğru oku
      string s = Convert.ToString(v, System.Globalization.CultureInfo.InvariantCulture);
      if (string.IsNullOrEmpty(s)) return 0m;
      s = s.Trim().Replace("\u00a0", "").Replace(" ", "");
      int nokta = s.LastIndexOf('.'), virgul = s.LastIndexOf(',');
      if (nokta >= 0 && virgul >= 0)
      {
          // en sağdaki ayraç ondalık ayracıdır, diğeri binliktir
          if (virgul > nokta) s = s.Replace(".", "").Replace(',', '.');
          else                s = s.Replace(",", "");
      }
      else if (virgul >= 0)
      {
          // tek tür ayraç var: son gruptaki hane sayısı 3 ise binlik, değilse ondalık
          string son = s.Substring(virgul + 1);
          s = (son.Length == 3 && s.IndexOf(',') != virgul) ? s.Replace(",", "") : s.Replace(',', '.');
      }
      decimal d;
      if (decimal.TryParse(s, System.Globalization.NumberStyles.Any,
                           System.Globalization.CultureInfo.InvariantCulture, out d)) return d;
      return 0m;
  }
</script>
<!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>Kâr Merkezi Kârlılık Raporu</title>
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
  /* ---- İçe aktarım modalı ---- */
  .modal-ov{position:fixed;inset:0;background:rgba(25,38,52,.45);display:none;align-items:center;justify-content:center;z-index:1000}
  .modal-ov.open{display:flex}
  .modal{background:#fff;border-radius:8px;width:460px;max-width:94vw;box-shadow:0 12px 40px rgba(0,0,0,.25);overflow:hidden}
  .modal .mh{display:flex;align-items:center;justify-content:space-between;padding:12px 16px;background:#fafbfc;border-bottom:1px solid var(--line)}
  .modal .mh h3{margin:0;font-size:15px;color:#33475b}
  .modal .mx{cursor:pointer;color:#90a0ad;font-size:18px;line-height:1;border:none;background:none}
  .modal .mb{padding:16px}
  .modal .mrow{display:flex;flex-direction:column;gap:4px;margin-bottom:14px}
  .modal .mrow label{font-size:11px;color:#7a8a99;font-weight:600;text-transform:uppercase;letter-spacing:.3px}
  .modal .mrow select,.modal .mrow input[type=file]{padding:7px 9px;border:1px solid #c7d2db;border-radius:4px;font-size:13px;background:#fff}
  .chk{display:flex;align-items:center;gap:8px;margin-bottom:6px}
  .chk input{width:16px;height:16px}
  .chk label{font-size:13px;color:var(--txt);font-weight:600;text-transform:none;letter-spacing:0}
  .chk-hint{font-size:11px;color:#90a0ad;margin:0 0 14px 24px}
  .modal .mf{display:flex;justify-content:flex-end;gap:10px;padding:12px 16px;border-top:1px solid var(--line);background:#fafbfc}
  .mstatus{font-size:12px;padding:8px 10px;border-radius:4px;margin-top:4px;display:none}
  .mstatus.info{display:block;background:#eef4fb;color:#2f5f8a}
  .mstatus.err{display:block;background:#fdecea;color:#c0392b}
  .mstatus.ok{display:block;background:#e8f5ec;color:#1d7a46}
</style>
</head>
<body>
<div class="wrap">
  <h1>Kâr Merkezi Kârlılık Raporu</h1>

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
    <button class="btn green" id="btnImport">⤒ Excel İçe Aktar</button>
    <div class="spacer"></div>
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

<!-- ====== Excel İçe Aktarım Modalı ====== -->
<div class="modal-ov" id="impOverlay">
  <div class="modal">
    <div class="mh">
      <h3>Excel İçe Aktar</h3>
      <button class="mx" id="impClose" title="Kapat">✕</button>
    </div>
    <div class="mb">
      <div class="mrow">
        <label>Excel Dosyası (.xls / .xlsx)</label>
        <input type="file" id="impFile" accept=".xls,.xlsx" />
      </div>
      <div class="mrow">
        <label>Periyot</label>
        <select id="impPeriod"></select>
      </div>
      <div class="chk">
        <input type="checkbox" id="impFinal" />
        <label for="impFinal">Final Versiyon</label>
      </div>
      <p class="chk-hint">İşaretlenirse bu periyoda bir daha veri girilemez ve periyot içe aktarım listesinden kaldırılır. Filtrede görüntülenmeye devam eder.</p>
      <div class="mstatus" id="impStatus"></div>
    </div>
    <div class="mf">
      <button class="btn ghost" id="impCancel">İptal</button>
      <button class="btn green" id="impRun">İçe Aktar</button>
    </div>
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
    if(!res.ok) return false;
    const d=await res.json();
    if(!d || !d.rows || !d.rows.length) return false;
    PCS=d.pcs; CRE=d.creators; ACC=d.accounts; DATA=d.rows;
    normalizeAcc();          // hesap -> ana hesap özel eşleştirmesini uygula
    reindexPCS();
    for(const k in VERSIYONLAR) delete VERSIYONLAR[k];
    Object.assign(VERSIYONLAR, d.versiyonlar||{});
    NORM = d.normalize || {};
    return true;
  }catch(e){ return false; }   // sunucu yok / önizleme -> boş rapor gösterilir
}
/* İçe aktarımı sunucuya gönder: ilgili periyot için DB'de delete+insert+versiyon.
   dbRows: mapExcelRowsForDb() çıktısı (adlandırılmış alanlı kayıtlar). */
async function importToServer(periyot, isFinal, dbRows, normRows){
  const res=await fetch(dataUrl('import'),{method:'POST',headers:{'Content-Type':'application/json'},
            body:JSON.stringify({periyot:periyot, final:!!isFinal, rows:dbRows, normalize:normRows||[]})});
  if(!res.ok){
    let msg='DB kaydı başarısız (HTTP '+res.status+').';
    try{ const j=await res.json(); if(j&&j.error) msg=j.error; }catch(e){}
    throw new Error(msg);
  }
  const j=await res.json();
  if(j && j.ok===false) throw new Error(j.error||'Kayıt hatası');
  return j;   // {ok, versiyon, adet}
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

/* Yetkili AltKod -> AnaHesap eşleştirmesi (alt hesap tanım tablosundan).
   İçe aktarımda yeni gelen kodların doğru ana hesaba düşmesi için kullanılır. */
const ALTMAP = {
  /* ÖRNEK eşleştirme — gerçek kurulumda alt hesap tanım tablosundan doldurulur */
  "600.01.01.01":"TOPLAM CİRO (IFRS)",   "600.01.02.01":"TOPLAM CİRO (IFRS)",
  "740.01.01.01":"HAMMADDE MALİYETİ",    "740.01.02.01":"HAMMADDE MALİYETİ",
  "740.02.01.01":"PERSONEL MALİYETİ",    "770.02.01.01":"PERSONEL MALİYETİ",
  "740.03.01.01":"DİĞER GİDERLER",       "770.03.01.01":"DİĞER GİDERLER",
  "874.01.03.01":"AMORTİSMAN GİDERLERİ", "602.01.01.01":"TOPLAM CİRO PRİMİ"
};

/* Şemada olmayan kodlar için ön ek mantığı (veri hattındaki fallback ile birebir) */
function fallbackAna(k){
  if(!k) return 'DİĞER GİDERLER';
  if(k.startsWith('600')||k.startsWith('601')) return 'TOPLAM CİRO (IFRS)';
  if(k.startsWith('602')) return 'TOPLAM CİRO PRİMİ';
  if(k.startsWith('860.01')||k.startsWith('644.01')||k.startsWith('654.01')) return 'ŞÜPHELİ ALACAK KARŞILIĞI';
  if(k.startsWith('740.01')) return 'HAMMADDE MALİYETİ';
  if(k.startsWith('740.02')||k.startsWith('770.02')||k.startsWith('874.01.01')||k.startsWith('877.01.01')) return 'PERSONEL MALİYETİ';
  if(k.startsWith('874.01.03')||k.startsWith('877.01.03')) return 'AMORTİSMAN GİDERLERİ';
  return 'DİĞER GİDERLER';
}
/* Öncelik: ÖZEL eşleştirme > şema paketi (ALTMAP) > mevcut sözlük > ön ek kuralı.
   ANA_OZEL en başta gelir; aksi halde ALTMAP'teki eski (yanlış) grup kazanırdı. */
function anaOfCode(code){
  return ANA_OZEL[code] || anaOzelOnEk(code) || ALTMAP[code] || (ACC[code]&&ACC[code][1]) || fallbackAna(code);
}

/* İçe aktarımda seçilebilecek periyot listesi.
   >>> ÜRETİM: bu listeyi bir periyot tablosundan (ör. Karlilik_Versiyonlar)
   sunucu ucu ile doldurun. */
const TUM_PERIYOTLAR = ['2025-04','2025-05','2025-06','2025-07','2025-08','2025-09','2025-10','2025-11','2025-12','2026-01','2026-02','2026-03','2026-04','2026-05','2026-06','2026-07','2026-08','2026-09','2026-10','2026-11','2026-12'];

/* Periyot -> {versiyon, final, guncelleme, adet} kayıt defteri.
   >>> ÜRETİM: Karlilik_Versiyonlar tablosuna karşılık gelir. */
const VERSIYONLAR = {};

/* Normalize birim sayıları: NORM[periyot][BoyutNumarasi] = birim sayısı.
   Excel'in 2. sheet'i (normalize) -> Karlilik_BirimSayilari tablosundan gelir. */
let NORM = {};


/* ---- Excel kolon eşleştirme yardımcıları ---- */
function normKey(s){ return String(s||'').replace(/\u00a0/g,' ').trim().toLowerCase(); }
function pick(obj, names){
  const map={}; for(const k in obj) map[normKey(k)]=obj[k];
  for(const n of names){ const v=map[normKey(n)]; if(v!==undefined && v!==null) return v; }
  return undefined;
}
function extractAltKod(hesapAdi){
  const s=String(hesapAdi||'').replace(/\u00a0/g,' ');
  const m=s.match(/\s*([0-9]{3}(?:\.[0-9]{2}){3})/);
  return m?m[1]:null;
}
function extractHesapMetin(hesapAdi){
  let s=String(hesapAdi||'').replace(/\u00a0/g,' ');
  s=s.replace(/^\s*[0-9]{3}(?:\.[0-9]{2}){3}/,'');
  return s.replace(/^\s*-\s*/,'').trim();
}
function ayOf(tarih){
  if(tarih==null || tarih==='') return '';
  let d;
  if(tarih instanceof Date) d=tarih;
  else if(typeof tarih==='number') d=new Date(Math.round((tarih-25569)*86400*1000));
  else d=new Date(String(tarih));
  if(isNaN(d)){ const t=String(tarih); const m=t.match(/(\d{4})[-\/.](\d{2})/); return m?m[1]+'-'+m[2]:''; }
  return d.getUTCFullYear()+'-'+String(d.getUTCMonth()+1).padStart(2,'0');
}
function tarih16(v){
  if(v==null || v==='') return '';
  if(v instanceof Date) return v.toISOString().slice(0,16).replace('T',' ');
  if(typeof v==='number'){ const d=new Date(Math.round((v-25569)*86400*1000)); return d.toISOString().slice(0,16).replace('T',' '); }
  return String(v).slice(0,16);
}
/* Excel'in F sütunu ("Tarih") saat içermeyen bir GÜN değeridir; yalnızca
   YYYY-AA-GG olarak biçimlendirilir. (Y sütunu "Oluşturulma tarihi ve saati"
   idi ve detayda yanlışlıkla o gösteriliyordu.) */
function tarihGun(v){
  if(v==null || v==='') return '';
  if(v instanceof Date) return v.toISOString().slice(0,10);
  if(typeof v==='number'){ const d=new Date(Math.round((v-25569)*86400*1000)); return d.toISOString().slice(0,10); }
  const s=String(v).trim();
  const m=s.match(/(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/);        // 2026-08-01
  if(m) return m[1]+'-'+String(m[2]).padStart(2,'0')+'-'+String(m[3]).padStart(2,'0');
  const m2=s.match(/(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})/);       // 01.08.2026 (gün.ay.yıl)
  if(m2) return m2[3]+'-'+String(m2[2]).padStart(2,'0')+'-'+String(m2[1]).padStart(2,'0');
  return s.slice(0,10);
}
function toNum(v){
  if(typeof v==='number') return v;
  if(v==null) return 0;
  let s=String(v).trim().replace(/\s/g,'');
  if(s.indexOf(',')>=0 && s.indexOf('.')>=0) s=s.replace(/\./g,'').replace(',','.');
  else if(s.indexOf(',')>=0) s=s.replace(',','.');
  const n=parseFloat(s); return isNaN(n)?0:n;
}

/* ---- Excel satırlarını payload satırlarına dönüştür ---- */
function mapExcelRows(json, periyot){
  const out=[];
  for(const row of json){
    const hesapAdi=pick(row,['Hesap adı','Hesap adi','HesapAdi']);
    const altKod=extractAltKod(hesapAdi);
    if(!altKod) continue;
    const metin=extractHesapMetin(hesapAdi);
    if(!ACC[altKod]) ACC[altKod]=[metin, anaOfCode(altKod)];   // yeni hesabı sözlüğe ekle
    const pc=String(pick(row,['Profit Center (Kâr merkezi)','Profit Center','ProfitCenter'])||'').trim();
    if(!pc) continue;
    if(pcIndexOf[pc]===undefined){ pcIndexOf[pc]=PCS.length; PCS.push(pc); }
    const pcIdx=pcIndexOf[pc];
    const olusturan=String(pick(row,['Deftere nakleden','DeftereNakleden'])||'').trim();
    let crIdx=CRE.indexOf(olusturan);
    if(crIdx<0){ crIdx=CRE.length; CRE.push(olusturan); }
    // Detayda gösterilecek tarih: Excel'in F sütunu ("Tarih")
    const tarihStr=tarihGun(pick(row,['Tarih']));
    const hareket=String(pick(row,['Hareket metni','HareketMetni'])||'');
    const fis=String(pick(row,['Fiş','Fis'])||'');
    const tutar=Math.round(toNum(pick(row,['Tutar']))*100)/100;
    const ay=ayOf(pick(row,['Tarih']));
    out.push([pcIdx, altKod, tarihStr, hareket, crIdx, fis, tutar, ay, periyot]);
  }
  return out;
}

/* ---- Excel satırlarını DB kayıtlarına (adlandırılmış alanlar) dönüştür ----
   Sunucudaki ?action=import ucu bu kayıtları Karlilik_Hareketler tablosuna INSERT eder.
   AnaHesap istemcide (ALTMAP + fallback) hesaplanıp gönderilir. */
function mapExcelRowsForDb(json){
  const out=[];
  for(const row of json){
    const hesapAdi=pick(row,['Hesap adı','Hesap adi','HesapAdi']);
    const altKod=extractAltKod(hesapAdi);
    if(!altKod) continue;
    const metin=extractHesapMetin(hesapAdi);
    const pc=String(pick(row,['Profit Center (Kâr merkezi)','Profit Center','ProfitCenter'])||'').trim();
    if(!pc) continue;
    const olusturan=String(pick(row,['Deftere nakleden','DeftereNakleden'])||'').trim();
    // Detayda gösterilecek tarih: Excel'in F sütunu ("Tarih")
    const tarihStr=tarihGun(pick(row,['Tarih']));
    const hareket=String(pick(row,['Hareket metni','HareketMetni'])||'');
    const fis=String(pick(row,['Fiş','Fis'])||'');
    const tutar=Math.round(toNum(pick(row,['Tutar']))*100)/100;
    const ay=ayOf(pick(row,['Tarih']));
    out.push({
      BoyutNumarasi:pc, AltKod:altKod, HesapMetin:metin, AnaHesap:anaOfCode(altKod),
      HareketMetni:hareket, Fis:fis, Olusturan:olusturan, IslemTarihi:tarihStr, Tutar:tutar, Ay:ay
    });
  }
  return out;
}

/* ---- Normalize sheet (2. sheet: 'normalize') -> [{BoyutNumarasi, BirimSayisi}] ----
   Kolonlar: PROFITCENTER (kâr merkezi kodu) , BIRIMSAYISI (normalize birim sayısı). */
function mapNormalizeRows(json){
  const out=[];
  for(const row of json){
    const pc=String(pick(row,['PROFITCENTER','ProfitCenter','Profit Center','BoyutNumarasi'])||'').trim();
    if(!pc) continue;
    const tk=toNum(pick(row,['BIRIMSAYISI','BirimSayisi','Birim Sayısı','Units']));
    out.push({BoyutNumarasi:pc, BirimSayisi:tk});
  }
  return out;
}

/* ---- İçe aktarım / versiyonlama çekirdeği (ÖNİZLEME / offline seed için) ----
   Üretimde bu iş sunucuda (?action=import) yapılır: Karlilik_Hareketler'da periyoda ait
   eski satırları DELETE, yenilerini INSERT; Karlilik_Versiyonlar'nda Versiyon +1
   ve FinalVersiyon güncellemesi. */
function importPeriyot(periyot, isFinal, excelRows){
  const eski=VERSIYONLAR[periyot];
  let versiyon=1;
  if(eski){
    if(eski.final) throw new Error('Bu periyot Final olarak kilitli; veri girişi yapılamaz.');
    for(let i=DATA.length-1;i>=0;i--){ if(DATA[i][I_PER]===periyot) DATA.splice(i,1); }   // eski sürümü sil
    versiyon=eski.versiyon+1;
  }
  const yeni=mapExcelRows(excelRows, periyot);
  if(!yeni.length) throw new Error('Geçerli satır bulunamadı (Hesap adı / Profit Center kolonlarını kontrol edin).');
  for(const r of yeni) DATA.push(r);
  VERSIYONLAR[periyot]={versiyon, final:!!isFinal,
    guncelleme:new Date().toISOString().slice(0,16).replace('T',' '), adet:yeni.length};
  return {versiyon, adet:yeni.length};
}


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
/* Import sonrası veri/filtre tazeleme */
function refreshAfterData(periyot){
  if(periyot){ SEL_P=[periyot]; }   // içe aktarılan periyodu seçili getir
  buildFilterWidgets();
  EXPANDED={}; rebuildPivot();
}

/* ---------- Excel içe aktarım modalı ---------- */
function populateImportPeriods(){
  const sel=document.getElementById('impPeriod');
  sel.innerHTML='';
  // Final olan periyotlar listeden çıkarılır (artık veri girilemez)
  const secilebilir=TUM_PERIYOTLAR.filter(p=>!(VERSIYONLAR[p] && VERSIYONLAR[p].final));
  secilebilir.forEach(p=>{
    const o=document.createElement('option'); o.value=p;
    const v=VERSIYONLAR[p];
    o.textContent = v ? (p+'  (mevcut v'+v.versiyon+' → v'+(v.versiyon+1)+')') : (p+'  (yeni · v1)');
    sel.appendChild(o);
  });
  if(!secilebilir.length){ const o=document.createElement('option'); o.value=''; o.textContent='Uygun periyot yok'; sel.appendChild(o); }
}
function setImpStatus(msg,type){
  const el=document.getElementById('impStatus');
  el.className='mstatus '+(type||'info'); el.textContent=msg;
}
function openImportModal(){
  document.getElementById('impFile').value='';
  document.getElementById('impFinal').checked=false;
  document.getElementById('impStatus').className='mstatus';
  document.getElementById('impStatus').textContent='';
  populateImportPeriods();
  document.getElementById('impOverlay').classList.add('open');
}
function closeImportModal(){ document.getElementById('impOverlay').classList.remove('open'); }
function runImport(){
  const file=document.getElementById('impFile').files[0];
  const periyot=document.getElementById('impPeriod').value;
  const isFinal=document.getElementById('impFinal').checked;
  if(!file){ setImpStatus('Lütfen bir Excel dosyası seçin.','err'); return; }
  if(!periyot){ setImpStatus('Lütfen bir periyot seçin.','err'); return; }
  setImpStatus('Dosya okunuyor…','info');
  const reader=new FileReader();
  reader.onload=function(e){
    try{
      const wb=XLSX.read(new Uint8Array(e.target.result),{type:'array',cellDates:true});
      // 1. sheet: hareketler · 2. sheet: normalize birim sayıları
      const names=wb.SheetNames;
      const dataName = names.find(n=>/hareket|data/i.test(n)) || names[0];
      const normName = names.find(n=>/normal/i.test(n)) || (names.length>1 ? names[1] : null);
      const json     = XLSX.utils.sheet_to_json(wb.Sheets[dataName], {defval:null});
      const normJson = normName ? XLSX.utils.sheet_to_json(wb.Sheets[normName], {defval:null}) : [];
      setImpStatus(json.length+' hareket + '+normJson.length+' normalize satırı işleniyor…','info');
      setTimeout(()=>{
        try{
          const dbRows=mapExcelRowsForDb(json);
          const normRows=mapNormalizeRows(normJson);
          if(!dbRows.length){
            setImpStatus('Geçerli hareket satırı bulunamadı (hareket sheet\'inde Hesap adı / Profit Center kolonlarını kontrol edin).','err');
            return;
          }
          setImpStatus('Veritabanına (Karlilik_Hareketler + Karlilik_BirimSayilari) kaydediliyor…','info');
          importToServer(periyot, isFinal, dbRows, normRows).then(async res=>{
            await loadFromServer();          // DB tek kaynak: güncel veriyi yeniden çek
            refreshAfterData(periyot);
            setImpStatus('Kaydedildi: '+periyot+' · Versiyon '+res.versiyon+(isFinal?' (Final)':'')+' — '+
                         res.adet+' hareket, '+(res.normAdet!=null?res.normAdet:normRows.length)+' normalize kaydı.','ok');
            setTimeout(closeImportModal, 1800);
          }).catch(err=>{
            setImpStatus('DB kaydı başarısız: '+err.message,'err');
          });
        }catch(err){ setImpStatus('Hata: '+err.message,'err'); }
      },30);
    }catch(err){ setImpStatus('Dosya okunamadı: '+err.message,'err'); }
  };
  reader.onerror=function(){ setImpStatus('Dosya okuma hatası.','err'); };
  reader.readAsArrayBuffer(file);
}

/* ---------- olaylar ---------- */
function wire(){
  document.getElementById('btnYenile').addEventListener('click',rebuildPivot);
  document.getElementById('btnRapor').addEventListener('click',()=>{ for(const d of ROWDEF) if(d.kind==='ana') EXPANDED[d.key]=true; refreshPivot(true); });
  document.getElementById('btnToplam').addEventListener('click',()=>{ EXPANDED={}; refreshPivot(true); });
  document.getElementById('btnXls').addEventListener('click',exportPivotXlsx);
  document.getElementById('detRefresh').addEventListener('click',()=>showDetail(LAST_DETAIL, document.getElementById('detailInfo').textContent));
  document.getElementById('detXls').addEventListener('click',exportDetailXlsx);
  // açılır seçicileri dışarı tıklayınca kapat
  document.addEventListener('click',()=>{ document.querySelectorAll('.ms-pop.open').forEach(p=>p.classList.remove('open')); });
  // içe aktarım
  document.getElementById('btnImport').addEventListener('click',openImportModal);
  document.getElementById('impClose').addEventListener('click',closeImportModal);
  document.getElementById('impCancel').addEventListener('click',closeImportModal);
  document.getElementById('impRun').addEventListener('click',runImport);
  document.getElementById('impOverlay').addEventListener('click',(e)=>{ if(e.target.id==='impOverlay') closeImportModal(); });
}

document.addEventListener('DOMContentLoaded', async ()=>{
  await loadIsletmeler();                   // KarMerkezleri'ten işletme filtre listesi
  const loaded = await loadFromServer();    // Karlilik_Hareketler tablosundan veriyi yükle
  // Not: gömülü önizleme verisi kaldırıldı; DB boşsa rapor da boş gelir.
  buildFilterWidgets();
  initPivot();
  initDetail();
  wire();
});
</script>
</body>
</html>
