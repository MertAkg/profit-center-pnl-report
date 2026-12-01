/* =============================================================================
   DEMO VERİSİ — Kâr Merkezi Kârlılık Raporu
   Sunucu (SQL Server) olmadan sayfayı tarayıcıda çalıştırmak için ?action=load ve
   ?action=isletmeler isteklerini SENTETİK veriyle yanıtlar. Tüm şirket, kâr merkezi,
   hesap ve tutar bilgileri uydurmadır.
   ============================================================================= */
(function () {
  // Tekrarlanabilir sonuç için basit tohumlu rastgele sayı üreteci
  let seed = 20260101;
  const rnd = () => ((seed = (seed * 1664525 + 1013904223) >>> 0) / 4294967296);
  const between = (a, b) => a + (b - a) * rnd();
  const r2 = x => Math.round(x * 100) / 100;

  const KAR_MERKEZLERI = [
    ['PC100_01', 'Örnek İşletme 1'], ['PC100_02', 'Örnek İşletme 2'], ['PC100_03', 'Örnek İşletme 3'],
    ['PC100_04', 'Örnek İşletme 4'], ['PC100_05', 'Örnek İşletme 5'], ['PC100_06', 'Örnek İşletme 6'],
    ['PC100_07', 'Örnek İşletme 7'], ['PC100_08', 'Örnek İşletme 8']
  ];
  const PERIYOTLAR = ['2026-01', '2026-02', '2026-03', '2026-04', '2026-05', '2026-06'];
  const AY_ADI = { '01': 'Ocak', '02': 'Şubat', '03': 'Mart', '04': 'Nisan', '05': 'Mayıs', '06': 'Haziran' };

  // [kod, hesap adı, ana hesap, cirodaki payı (min,max)]  — pozitif = gider (borç), negatif = gelir (alacak)
  const HESAPLAR = [
    ['600.01.01.01', 'Yurt içi satışlar',               'TOPLAM CİRO (IFRS)',       [-0.70, -0.70]],
    ['600.01.02.01', 'Hizmet satışları',                'TOPLAM CİRO (IFRS)',       [-0.30, -0.30]],
    ['740.01.01.01', 'Hammadde kullanımı',              'HAMMADDE MALİYETİ',        [0.24, 0.30]],
    ['740.01.02.01', 'Ambalaj malzemesi',               'HAMMADDE MALİYETİ',        [0.04, 0.07]],
    ['740.02.01.01', 'Ücretler',                        'PERSONEL MALİYETİ',        [0.15, 0.19]],
    ['740.02.01.02', 'SGK işveren payı',                'PERSONEL MALİYETİ',        [0.03, 0.04]],
    ['770.02.01.01', 'Yönetim personeli ücretleri',     'PERSONEL MALİYETİ',        [0.05, 0.07]],
    ['740.03.01.01', 'Enerji giderleri',                'DİĞER GİDERLER',           [0.03, 0.05]],
    ['740.03.02.01', 'Bakım onarım giderleri',          'DİĞER GİDERLER',           [0.01, 0.03]],
    ['770.03.01.01', 'Kira giderleri',                  'DİĞER GİDERLER',           [0.02, 0.04]],
    ['770.03.02.01', 'Danışmanlık giderleri',           'DİĞER GİDERLER',           [0.00, 0.02]],
    ['874.01.03.01', 'Amortisman giderleri',            'AMORTİSMAN GİDERLERİ',     [0.02, 0.03]],
    ['602.01.01.01', 'Ciro primi gelirleri',            'TOPLAM CİRO PRİMİ',        [-0.02, -0.01]],
    ['860.01.01.01', 'Şüpheli alacak karşılık giderleri','ŞÜPHELİ ALACAK KARŞILIĞI', [0.002, 0.008]]
  ];
  const OLUSTURANLAR = ['demo.kullanici1', 'demo.kullanici2', 'demo.kullanici3'];

  const pcs = KAR_MERKEZLERI.map(k => k[0]);
  const accounts = {};
  HESAPLAR.forEach(h => { accounts[h[0]] = [h[1], h[2]]; });

  const rows = [], versiyonlar = {}, normalize = {};
  let fisNo = 1900004000;
  PERIYOTLAR.forEach((per, pi) => {
    const ay = per.slice(5);
    normalize[per] = {};
    let adet = 0;
    pcs.forEach((pc, pcIdx) => {
      const ciro = between(350000, 1200000) * (1 + pcIdx * 0.08);       // kâr merkezinin aylık cirosu
      normalize[per][pc] = Math.round(ciro / between(140, 180));          // normalize birim sayısı
      HESAPLAR.forEach(([kod, ad, , pay]) => {
        const toplam = ciro * between(pay[0], pay[1]);
        if (Math.abs(toplam) < 1) return;
        const parca = 2 + Math.floor(rnd() * 4);                          // hesap başına 2-5 hareket
        for (let i = 0; i < parca; i++) {
          const gun = String(1 + Math.floor(rnd() * 27)).padStart(2, '0');
          rows.push([pcIdx, kod, per + '-' + gun, AY_ADI[ay] + ' ' + ad.toLowerCase(),
                     Math.floor(rnd() * OLUSTURANLAR.length), String(fisNo++), r2(toplam / parca), per, per]);
          adet++;
        }
      });
    });
    versiyonlar[per] = { versiyon: 1 + (pi % 3), final: pi < 4,
                         guncelleme: per + '-28 17:30', adet: adet };
  });

  const LOAD = {
    pcs: pcs, creators: OLUSTURANLAR, accounts: accounts, rows: rows,
    versiyonlar: versiyonlar, normalize: normalize,
    yetki: pcs, yetkisiz: false, hata: '',
    kullanici: { ad: 'demo', employeeId: '', tamYetkili: true, isletmeSayisi: -1 }
  };
  const ISLETMELER = KAR_MERKEZLERI.map(k => ({ code: k[0], label: k[0] + ' ' + k[1] }));

  const realFetch = window.fetch.bind(window);
  window.fetch = function (url, opts) {
    const u = String(url);
    const json = body => Promise.resolve(new Response(JSON.stringify(body),
                   { status: 200, headers: { 'Content-Type': 'application/json' } }));
    if (u.indexOf('action=load') >= 0) return json(LOAD);
    if (u.indexOf('action=isletmeler') >= 0) return json(ISLETMELER);
    return realFetch(url, opts);
  };
})();
