# Pivot Stüdyo — JavaScript kütüphanesi (v1.20.1)

Web uygulamalarına gömülebilen, bağımlılıksız pivot tablo ve grafik bileşeni. İnternet bağlantısı gerektirmez, kapalı ağda çalışır.

### Dosyalar

| Dosya | Ne işe yarar |
|---|---|
| `pivot-studyo.js` | Tam sürüm. Stilleri içinde gömülüdür; tek başına yeterlidir. |
| `pivot-studyo.slim.js` | Stilsiz sürüm. Stilleri yanındaki `pivot-studyo.css` dosyasından alır. |
| `pivot-studyo.css` | Stil dosyası. İsterseniz kendi kopyanızı düzenleyip kullanabilirsiniz. |
| `pivot-studyo-yardim.html` | Yardım içeriği (HTML). Tarayıcıda doğrudan okunabilir, düzenlenip `helpUrl` ile yüklenebilir. |
| `pivot-studyo-yardim.json` | Aynı yardım içeriği JSON biçiminde. |

Yardım dosyaları isteğe bağlıdır: verilmezse kütüphanedeki yerleşik yardım kullanılır.

## Hızlı başlangıç

```html
<div id="rapor"></div>
<script src="pivot-studyo.js"></script>
<script>
  const pv = PivotStudyo.create('#rapor', {
    data: [{ Bölge: 'Marmara', Tarih: '2025-01-15', Tutar: 1250 }, /* … */],
    layout: { rows: [{ f: 'Bölge' }], cols: [{ f: 'Tarih', grp: 'y' }], vals: [{ f: 'Tutar', agg: 'sum' }] }
  });
</script>
```

Modül olarak da kullanılabilir (UMD): `const PivotStudyo = require('./pivot-studyo.js')` veya AMD.

## `PivotStudyo.create(hedef, ayarlar)`

`hedef`: DOM öğesi veya CSS seçicisi. Aynı sayfada istediğiniz kadar örnek oluşturabilirsiniz; her biri bağımsızdır.

| Ayar | Tür | Açıklama |
|---|---|---|
| `data` | dizi / nesne / metin | Başlangıç verisi. Aşağıdaki "Veri biçimleri"ne bakın. |
| `url` | metin | Veriyi bu adresten getirir (JSON veya CSV). |
| `request` | nesne | `url` için: `{ method, headers, body, path, credentials }`. `path`: JSON içindeki dizi yolu (ör. `"value"`, `"data.items"`). |
| `name` | metin | Veri kümesinin adı (başlıkta ve dosya adlarında görünür). |
| `fieldTypes` | nesne / fonksiyon | Tür zorlama. Tam ad, joker (`'*_NO'`, `'*TARIH*'`) veya düzenli ifade (`'/_ID$/'`) kullanılabilir; büyük/küçük harf duyarsız. Değer `text`/`number`/`date` ya da veritabanı tipi (`VARCHAR2`, `NUMBER`, `DATE`…). Fonksiyon da olabilir: `name => …`. Ayrıntı: "Alan türleri". |
| `typeDetect` | `'auto'` / `'native'` | `auto` (varsayılan): değerlerin içeriğine bakar. `native`: yalnızca JSON'daki gerçek tipe bakar — sayı → sayı, ISO tarih (`2026-01-15`, `2026-01-15T10:00:00`) → tarih, diğer her metin → metin. |
| `layout` | nesne | Başlangıç düzeni (aşağıda). |
| `calculatedFields` | dizi | Hesaplanan alanlar: `[{ name, formula, level, type }]`. Aşağıdaki "Hesaplanan alanlar" bölümüne bakın. |
| `view` | `'table'` \| `'chart'` \| `'raw'` | Başlangıç görünümü. |
| `chart` | metin | `bar`, `stack`, `stack100`, `hbar`, `line`, `area`, `barline` (sütun + çizgi), `pie`, `donut`, `treemap` (ağaç haritası), `heatmap` (ısı haritası) |
| `conditionalFormats` | dizi | Başlangıç koşullu biçim kuralları (aşağıdaki "Koşullu biçimlendirme" bölümü). |
| `dashboards` | nesne | Başlangıç panoları: `{ list: [pano, …], cur: id }` (aşağıdaki "Panolar" bölümü). |
| `dashboardStorage` | nesne | Panoları tarayıcı yerine sunucunuzda saklamak için: `{ load(), save(obj) }` (Promise döndürebilir). |
| `showDashboard` | boolean | `false`: Pano sekmesini ve "Panoya ekle" düğmesini gizler. |
| `options` | nesne | `{ tot, sub, heat, dec, lbl, max }` — toplamlar, ara toplamlar, ısı haritası, ondalık, değer etiketleri, en fazla kategori. |
| `height` | sayı / metin | Yükseklik (`600` veya `'80vh'`). Verilmezse kapsayıcının yüksekliği, o da yoksa 680px. |
| `title` | metin | Başlık çubuğundaki ad. |
| `showHeader` | boolean | `false`: üst çubuğun tamamını gizler. |
| `showSource` / `showViews` / `showExport` | boolean | Veri Kaynağı, Görünümler ve Dışa Aktar düğmeleri (`showReports`, `showViews` ile aynıdır). Çalışırken `setVisible` ile değiştirilebilir. |
| `showBackup` | boolean | `false`: **Yedek** düğmesini gizler (yedekleme yine koddan yapılabilir). |
| `showPanel` | boolean | `false`: soldaki Alanlar + Değerler paneli kapalı başlar. |
| `showPanelButton` | boolean | `false`: kullanıcının paneli açıp kapattığı **Panel** düğmesini gizler. |
| `showThemes` | boolean | `false`: **Tema** düğmesini gizler (tema yine koddan değiştirilebilir). |
| `showHelp` | boolean | `false`: **Yardım** düğmesini ve ekrandaki tüm **?** işaretlerini gizler. |
| `showSample` | boolean | `false`: "Örnek veri" seçeneğini gizler. |
| `theme` | metin | Başlangıç teması: `'acik'`, `'koyu'`, `'lacivert'`, `'kum'`. Verilmezse kullanıcının son seçimi, o da yoksa `'acik'`. |
| `rememberTheme` | boolean | `false`: kullanıcının tema seçimi tarayıcıda saklanmaz. |
| `cssVariables` | nesne | CSS değişkenlerini değiştirir: `{ accent: '#7a1f5c', 'head-bg': '#3a0f2c' }` ("CSS'i kodla değiştirme"). |
| `customCSS` | metin | Ek CSS kuralları; `:scope` bu bileşene daraltılır. |
| `themes` | nesne | Ek temalar: `{ firma: { name, base, vars, chart } }`. |
| `chartColors` | nesne | Grafik renkleri: `{ palette: [...], grid, text, … }`. |
| `className` | metin | Kök öğeye ve pencere katmanına eklenecek ek sınıf. |
| `cssUrl` | metin | Stil dosyasının adresi (verilirse gömülü stil yerine bu dosya yüklenir). |
| `injectCSS` | boolean | `false`: kütüphane hiç stil eklemez (stili siz sağlarsınız). |
| `helpUrl` | metin | Yardım içeriğini bu HTML/JSON dosyasından yükler. |
| `help` | dizi / nesne | Yardım konuları: `[{ id, title, html }]`. |
| `helpMode` | metin | `helpUrl` / `help` için: `'merge'` (varsayılan), `'replace'`, `'append'`. |
| `helpHandler(konu, bilgi)` | fonksiyon | **?** veya Yardım tıklandığında çağrılır; `false` dönerse yerleşik yardım açılmaz. |
| `emptyText` | metin | `showSource:false` iken veri gelmeden gösterilecek yazı. |
| `notify` | boolean | `false`: "x kayıt yüklendi" bildirimini kapatır. |
| `viewStorage` | nesne | Görünümleri tarayıcı yerine kendi sunucunuzda saklamak için: `{ list(), save(görünüm), remove(ad) }` (her biri Promise döndürebilir). Aşağıdaki örneğe bakın. |
| `applyDefaultView` | boolean | `false`: varsayılan görünüm, veri yüklenince otomatik uygulanmaz. |
| `overlayContainer` | öğe / seçici | Açılan pencerelerin (menüler, pencereler, yardım, ipuçları) ekleneceği yer. Varsayılan `document.body`; genellikle değiştirmeniz gerekmez. |
| `storageKey` | metin | Kaydedilen raporlar için tarayıcı depolama anahtarı (her ekran için farklı verin). |
| `maxColumnWidth` | sayı | Tabloda satır alanı sütunlarının otomatik genişlik üst sınırı (varsayılan 320 piksel). Uzun metin … ile kısaltılır. |
| `wrapText` | boolean | `false`: tabloda **Metni kaydır** varsayılan olarak kapalı gelir (varsayılan: açık). |
| `showChartHelp` | boolean | `false`: **📊 Grafik Yardımı** düğmelerini gizler (varsayılan: görünür). |
| `thousands` | boolean | `true`: tüm sayı alanlarında binlik ayırıcı varsayılan olarak açık (varsayılan: kapalı, ör. 100000). |
| `numberFormats` | nesne | Alan bazında sayı biçimi: `{ Tutar: { thousands: true, decimals: 2 }, Yıl: { thousands: false } }`. |
| `settingsUrl` | metin | Kişisel ayarları sunucuda saklar (bkz. "Ayarları sunucuda saklama"). Tarayıcı verisi silinse de ayarlar kaybolmaz. |
| `settingsStorage` | nesne | `settingsUrl` yerine kendi saklama kodunuz: `{ load(), save(belge) }` (Promise döndürebilir). |
| `settingsRequest` | nesne | `settingsUrl` için: `{ headers, credentials, method }`. `headers` fonksiyon da olabilir. |
| `syncConnection` | boolean | `true`: Web servisi bağlantı bilgisi de sunucuya yazılır (varsayılan: yerelde kalır, başlıklarda anahtar olabilir). |
| `migrateLocalSettings` | boolean | `false`: sunucuda kayıt yokken tarayıcıdaki eski ayarları otomatik taşıma. |
| `onChange(layout)` | fonksiyon | Kullanıcı düzeni her değiştirdiğinde. Düzeni sunucunuza kaydetmek için idealdir. |
| `onCellClick(info)` | fonksiyon | Hücre tıklandığında. `false` döndürürseniz varsayılan detay penceresi açılmaz. |
| `onData(info)` | fonksiyon | Veri yüklendiğinde: `{ name, records, fields }`. |
| `onError(err)` | fonksiyon | `loadUrl` hata verdiğinde. |

### Düzen (layout) nesnesi

```js
{
  rows: [{ f: 'Bölge', sort: 'vdesc' }, { f: 'Kategori' }],
  cols: [{ f: 'Tarih', grp: 'ym' }],
  vals: [{ f: 'Tutar', agg: 'sum' }, { f: 'Tutar', agg: 'sum', show: 'pg' }, { f: '__count', agg: 'count' }],
  filters: { 'Kanal': { mode: 'list', ex: ['Bayi'] }, 'Tutar': { mode: 'range', min: 1000, max: null } },
  view: 'table', chart: 'bar', opts: { dec: 0 }
}
```

- `sort`: `asc`, `desc`, `vdesc` (değere göre azalan), `vasc`
- `grp` (tarih alanları): `y` yıl, `q` çeyrek, `ym` yıl-ay, `m` ay, `d` gün, `wd` haftanın günü
- `agg`: `sum`, `count`, `avg`, `min`, `max`, `distinct`
- `show`: `v` değer, `pg` % genel toplam, `pr` % satır toplamı, `pc` % sütun toplamı
- `__count`: "Kayıt Sayısı" alanı
- `collapsed`, `hidden`: daraltılmış satır grupları ve gizlenen grafik serileri (görünümle birlikte saklanır).

### Filtreler

Liste filtresi iki şekilde tanımlanabilir:

```js
filters: {
  'Bölge': { mode: 'list', in: ['Ege', 'Marmara'] },   // IN: yalnızca bu değerler
  'Kanal': { mode: 'list', ex: ['Bayi'] }              // EX: bu değerler hariç, geri kalan her şey
}
```

- `in` ile verilen listede olmayan değerler (veriye sonradan eklenenler dahil) görünmez; `ex` ile ise yeni değerler otomatik görünür.
- Değerler verideki değerle birebir eşleşir (büyük/küçük harf duyarlı). Sayı alanlarında `10`, `'10'` veya `'1.234,5'`; tarih alanlarında `'2025-01-15'` veya `'15.01.2025'` yazılabilir. Boş kayıtlar için `'(Boş)'` kullanılır.
- `in: []` filtre uygulanmamış sayılır.
- Kullanıcı filtreyi arayüzden düzenlerse filtre türü korunur: `in` ile tanımlanan filtre `in` olarak kaydedilir.
- Arayüzdeki etkin filtre çubuğunda `Bölge: IN (Ege, Marmara)` şeklinde görünür.

Koddan kısa yazımlar:

```js
pv.setFilter('Bölge', { in: ['Ege', 'Marmara'] });   // = { mode:'list', in:[...] }
pv.setFilter('Kanal', { ex: ['Bayi'] });             // = { mode:'list', ex:[...] }
pv.clearFilter('Bölge'); pv.clearFilters(); pv.getFilters();
```

Ek olarak koşullu filtreler de vardır (büyük/küçük harfe duyarsız): `{ mode:'cond', op, vals, v, v2 }` veya kısaca `{ op:'contains', value:'masa' }`, `{ op:'between', value:1000, value2:50000 }`, `{ op:'gte', value:'2025-01-01' }`, `{ op:'blank' }`. İşleçler: `in`, `notin`, `eq`, `ne`, `contains`, `notcontains`, `starts`, `ends`, `gt`, `gte`, `lt`, `lte`, `between`, `blank`, `notblank`.

## Örnek metotları

Tüm metotlar zincirlenebilir (örneği döndürür); `getX` ve `exportX` hariç.

| Metot | Açıklama |
|---|---|
| `setData(veri, { name, header, path })` | Veriyi değiştirir. Düzen korunur; yeni veride olmayan alanlar düşer. Aynı yapıda güncel veriyle "yenile" için kullanın. |
| `loadUrl(url, { method, headers, body, path, name })` | Sunucudan veri getirir. Promise döndürür. |
| `loadFile(File)` | Bir `File` nesnesini (Excel/CSV/JSON) yükler. |
| `loadSample()` | Örnek satış verisini yükler. |
| `getLayout()` / `setLayout(düzen)` | Düzeni okur veya uygular (kısmi düzen verilebilir). |
| `setView('table'\|'chart'\|'raw')`, `setChart(tür)`, `setOptions({...})` | Görünüm ayarları. |
| `setFieldType(alan, 'text'\|'number'\|'date')` | Alan türünü değiştirir. |
| `getFields()` | `[{ name, type }]` |
| `getRecords(filtreli = true)` | Kayıtları nesne dizisi olarak verir (tarihler UTC milisaniye). |
| `getResult()` | Pivot sonucunu `{ headerRows, matrix }` (2 boyutlu dizi) olarak verir. |
| `exportExcel()`, `exportCSV()`, `exportPNG()`, `exportSVG()` | Dosya indirir (PNG/SVG grafik görünümündeyken). |
| `openSource(sekme)`, `openReports()` | Veri kaynağı / rapor pencerelerini açar. |
| `addCalculatedField({ name, formula, level, type })` | Hesaplanan alan ekler. Formül hatalıysa açıklayıcı bir mesajla `Error` fırlatır. |
| `updateCalculatedField(ad, { ... })` | Var olan hesaplanan alanı değiştirir (yeniden adlandırma dahil; düzendeki ve diğer formüllerdeki başvurular güncellenir). |
| `removeCalculatedField(ad)` | Siler; düzenden de kaldırır. |
| `getCalculatedFields()` | `[{ name, formula, level, type, error }]`. `error`: yeni veride eksik alan gibi sorunlar. |
| `validateFormula(formül, level)` | Eklemeden denetler: `{ valid, error }`. |
| `openCalculatedField(ad?)` | Hesaplanan alan penceresini açar (ad verilirse düzenleme). |
| `setFilter(alan, filtre)`, `clearFilter(alan)`, `clearFilters()`, `getFilters()`, `openFilter(alan)` | Filtreleri koddan yönetir (yukarıdaki "Filtreler" bölümü). |
| `saveView(ad, { default })` | Geçerli düzeni (veri olmadan) kaydeder. Promise döndürür. |
| `applyView(ad \| görünümNesnesi)` | Kayıtlı görünümü uygular. Promise döndürür. |
| `getViews()` | Kayıtlı görünümler (Promise). |
| `deleteView(ad)`, `setDefaultView(ad \| null)` | Siler / varsayılanı ayarlar (Promise). |
| `getCurrentView()` | `{ name, ...düzen }` — o anki düzen ve uygulanan görünümün adı. |
| `resetView()` | Tüm alanları ve filtreleri kaldırır. |
| `openViews()`, `openViewsMenu()` | Görünüm yönetim penceresini / menüsünü açar. |
| `setVisible({ ... })` | Arayüz parçalarını çalışırken açar/kapatır: `header`, `source`, `views` (= `reports`), `export`, `themes`, `help`, `panel`, `panelButton`, `sample`. Yalnızca verdiğiniz anahtarlar değişir. |
| `getVisible()` | Geçerli görünürlük durumu (kullanıcının Panel düğmesiyle yaptığı değişiklik dahil). |
| `showPanel()`, `hidePanel()`, `togglePanel()` | Alanlar + Değerler panelini açar / kapatır. |
| `setTheme(ad)`, `getTheme()`, `getThemes()` | Tema değiştirir / okur / listeler (`[{ id, name }]`). |
| `openHelp(konu)`, `closeHelp()`, `getHelpTopics()` | Yardım menüsünü belirli bir konuda açar. |
| `on(olay, fn)`, `off(olay, fn)` | `change`, `cellClick`, `data`, `error`, `theme`, `visibility`, `viewSaved`, `viewApplied`, `viewDeleted`, `dashboardChange`, `backupCreated`, `backupRestored`, `destroy` |
| `refresh()` | Yeniden çizer. |
| `diagnose()` | Pencere konumlandırma sorunlarını incelemek için tanı bilgisi döndürür ve konsola yazar: bileşenin üst öğelerinde `transform`, `filter`, `zoom`, `overflow` gibi özellikler, sayfanın quirks modunda olup olmadığı vb. |
| `destroy()` | Bileşeni ve olay dinleyicilerini kaldırır. |
| `element` | Bileşenin kök DOM öğesi. |

### `onCellClick` bilgisi

```js
{
  rows: { 'Bölge': 'Marmara', 'Kategori': 'Mobilya' },  // tıklanan satırın alan değerleri
  cols: { 'Tarih': '2025' },                            // toplam sütununda {}
  measure: 'Toplam: Tutar', value: 1150531,
  isTotal: false, count: 128,
  records: () => [ {…}, … ]                             // o hücreyi oluşturan kayıtlar
}
```

Örneğin hücreye tıklayınca kendi uygulamanızda ilgili ekranı açabilirsiniz:

```js
onCellClick: info => { window.open('/siparisler?bolge=' + encodeURIComponent(info.rows['Bölge'])); return false; }
```

## Hesaplanan alanlar

Kullanıcı alan listesinin üstündeki **＋ Hesaplanan Alan** düğmesiyle; geliştirici `calculatedFields` ayarı veya `addCalculatedField` ile ekler.

```js
pv.addCalculatedField({ name: 'Maliyet',     formula: '[Tutar] - [Kâr]',                          level: 'row' });
pv.addCalculatedField({ name: 'Boyut',       formula: 'EĞER([Tutar] >= 50000; "Büyük"; "Standart")', level: 'row' });
pv.addCalculatedField({ name: 'Kâr Marjı %', formula: '[Kâr] / [Tutar] * 100',                     level: 'agg' });
pv.setLayout({ vals: [{ f: 'Tutar', agg: 'sum' }, { f: 'Kâr Marjı %', agg: 'calc' }] });
```

| Alan | Açıklama |
|---|---|
| `name` | Görünen ad. Veri alanlarıyla ve diğer hesaplanan alanlarla çakışamaz. |
| `formula` | Formül (aşağıda). |
| `level` | `'row'` (varsayılan): **her kayıt için** hesaplanır; sonuç normal alan gibi satır, sütun, değer ve filtrede kullanılır. `'agg'`: **toplamlar üzerinden** hesaplanır; her hücrede formüldeki alanların o hücredeki toplamları kullanılır. Oran/yüzde için doğru yöntemdir; yalnızca Değerler'de (`agg: 'calc'`) kullanılır ve yalnızca sayı alanları ile `[Kayıt Sayısı]` içerebilir. |
| `type` | `'row'` için sonuç türü: `'auto'` (varsayılan), `'number'`, `'text'`, `'date'`. |

**Formül yazımı:** alanlar `[köşeli parantez]`, metinler `"tırnak"` içinde; bağımsız değişken ayırıcı `;` (veya `,`); ondalık ayırıcı nokta. İşleçler `+ - * / ^ %`, birleştirme `&`, karşılaştırma `= <> < > <= >=`; sabitler `DOĞRU`, `YANLIŞ`, `BOŞ`. Boş değerle yapılan hesap ve sıfıra bölme boş sonuç verir. Formüller güvenli bir ayrıştırıcıyla çalışır (`eval` kullanılmaz), bu yüzden raporlarla paylaşılan formüller kod çalıştıramaz.

**Fonksiyonlar** (Türkçe veya İngilizce adla, Türkçe karaktersiz de yazılabilir):
`EĞER/IF`, `VE/AND`, `YADA/OR`, `DEĞİL/NOT`, `BOŞSA/IFNULL`, `BÖL/DIVIDE(pay; payda; sıfırsa)`, `YUVARLA/ROUND`, `YUKARIYUVARLA/CEILING`, `AŞAĞIYUVARLA/FLOOR`, `MUTLAK/ABS`, `KAREKÖK/SQRT`, `MİN/MIN`, `MAKS/MAX`, `YIL/YEAR`, `AY/MONTH`, `GÜN/DAY`, `ÇEYREK/QUARTER`, `HAFTANINGÜNÜ/WEEKDAY`, `TARİH/DATE(yıl; ay; gün)`, `BUGÜN/TODAY()`, `GÜNFARK/DAYS(başlangıç; bitiş)`, `GÜNEKLE/ADDDAYS(tarih; gün)`, `BİRLEŞTİR/CONCAT`, `SOLDAN/LEFT`, `SAĞDAN/RIGHT`, `PARÇAAL/MID`, `UZUNLUK/LEN`, `BÜYÜKHARF/UPPER`, `KÜÇÜKHARF/LOWER`, `KIRP/TRIM`, `İÇERİR/CONTAINS`, `METİN/TEXT`, `SAYI/VALUE`.

Hesaplanan alanlar `getLayout()` çıktısında (`calcs`) ve kaydedilen raporlarda yer alır; `setLayout` ile geri yüklenir. Veri yenilendiğinde otomatik yeniden hesaplanır.

## Koşullu biçimlendirme

Tablo sekmesindeki **Koşullu biçimlendirme…** düğmesi Excel'deki gibi kurallar ekler. Kurallar listede yukarıdan aşağıya öncelikle uygulanır (aynı özelliği iki kural değiştiriyorsa üstteki geçerlidir); görünümlerle ve panoya eklenen tablolarla birlikte saklanır.

```js
pv.addConditionalFormat({ type: 'scale', value: { f: 'Tutar', agg: 'sum' }, colors: 'yuksek-iyi' });
pv.addConditionalFormat({ type: 'bar', color: '#5a8ac6', hideVal: false });
pv.addConditionalFormat({ type: 'icon', value: { f: 'Kâr', agg: 'sum' }, set: 'lights', th: 'pct', t1: 67, t2: 33, percol: true });
pv.addConditionalFormat({ type: 'rule', op: 'lt', value1: 1000000, fmt: 'red' });
pv.addConditionalFormat({ type: 'rule', op: 'top', value1: 10, fmt: { bg: '#c6efce', fg: '#006100', bold: true } });
pv.getConditionalFormats(); pv.setConditionalFormats([]); pv.removeConditionalFormat(id); pv.openConditionalFormatting();
```

| Alan | Açıklama |
|---|---|
| `type` | `scale` (renk ölçeği), `bar` (veri çubuğu), `icon` (simge kümesi), `rule` (hücre kuralı) |
| `value` | Hangi değer alanına uygulanacağı: `{ f, agg }`; verilmezse tüm değer alanları |
| `percol` | `true`: her sütun (ör. her yıl) kendi içinde değerlendirilir |
| `totals` | `true`: toplam ve ara toplam hücrelerine de uygulanır |
| `on` | `false`: kural devre dışı |
| scale | `colors`: `'yuksek-iyi'`, `'dusuk-iyi'`, `'beyaz-yesil'`, `'beyaz-kirmizi'`, `'mavi-beyaz-kirmizi'`, `'beyaz-mavi'` veya `[enDüşük, orta, enYüksek]` renkleri (`orta` boş ise 2 renkli). Orta renk medyana denk gelir. |
| bar | `color`, `negColor`, `hideVal` (yalnızca çubuk) |
| icon | `set`: `arrows`, `lights`, `signs`, `flags`, `stars`; `th`: `'pct'` (aralığın yüzdesi) veya `'num'` (sayı); `t1`, `t2` eşikleri; `reverse`; `iconOnly` |
| rule | `op`: `gt`, `gte`, `lt`, `lte`, `between`, `notbetween`, `eq`, `ne`, `top`, `bottom`, `toppct`, `bottompct`, `aboveavg`, `belowavg`; `value1`, `value2`; `fmt`: `'red'`, `'yellow'`, `'green'`, `'redfill'`, `'redtext'`, `'greentext'`, `'bold'` veya `{ bg, fg, bold }` |

Yüzde olarak gösterilen değer alanlarında (`show: 'pg'` vb.) eşikleri yüzde olarak verin (ör. `25`). Excel'e aktarmada değerler aktarılır, biçimler aktarılmaz.

## Grafik tasarımı

Grafik sekmesindeki **Tasarım…** düğmesi ve pano bileşenleri aynı tasarım nesnesini kullanır:

```js
pv.setDesign({
  title: 'Bölgelere göre satış', subtitle: '2025, KDV hariç', showTitle: true,
  palette: 'kurumsal',          // 'tema' | 'okyanus' | 'gunbatimi' | 'kurumsal' | 'toprak' | 'tek'
  color: '#1f4e8c',             // 'tek' paletinin ana rengi
  legend: 'bottom',             // 'top' | 'bottom' | 'none'
  labels: true, grid: true, smooth: false, markers: true,
  dec: 0, prefix: '₺', suffix: '', compact: true,
  xTitle: '', yTitle: 'Tutar (₺)', yMin: '', yMax: '',
  target: 2000000, targetLabel: 'Hedef'
});
pv.getDesign();
```

Tasarım, `getLayout()` çıktısında (`design`) ve kaydedilen görünümlerde yer alır.

## Panolar

**Pano** sekmesi, Pivot'a yüklenen veriden oluşturulan bileşenleri (grafik, KPI kartı, tablo, metin) 12 sütunluk bir ızgarada toplar. Ayrı veri kaynağı yoktur; panolar her zaman bileşenin güncel verisini (hesaplanan alanlar dahil) kullanır. Kullanıcı arayüzden: otomatik pano oluşturur, bileşen ekler/düzenler, **Düzenle** modunda sürükleyerek sıralar ve köşeden boyutlandırır, **dilimleyicilerle** tüm panoyu süzer, bir grafikteki değere tıklayarak **çapraz filtre** uygular, panoyu **PNG** olarak indirir. Pivot ekranındaki **＋ Panoya ekle** düğmesi geçerli tablo/grafiği panoya sabitler.

```js
await pv.createDashboard('Satış Panosu', { auto: true });   // veriden otomatik bileşenlerle
await pv.addWidget({
  type: 'chart', title: 'Bölgelere göre kâr', w: 6, h: 4,
  L: { rows: [{ f: 'Bölge', sort: 'vdesc' }], cols: [], vals: [{ f: 'Kâr', agg: 'sum' }], chart: 'hbar', max: 10,
       filters: { Kanal: { in: ['Online'] } } },
  D: { palette: 'gunbatimi', labels: true }
}, 'Satış Panosu');
await pv.addWidget({ type: 'kpi', title: 'Toplam kâr', w: 3, h: 2,
  K: { f: 'Kâr', agg: 'sum', dateF: 'Tarih', grain: 'q', cmp: 'prev', good: 'up' }, D: { prefix: '₺' } });
await pv.openDashboard('Satış Panosu');
pv.setDashboardEditMode(true);
await pv.exportDashboardPNG();
```

| Bileşen | Alanlar |
|---|---|
| ortak | `id`, `type` (`chart` \| `kpi` \| `table` \| `text`), `title`, `w` (1–12 sütun), `h` (satır, 1 satır ≈ 84 px), `D` (tasarım) |
| `chart` | `L: { rows, cols, vals, filters, chart, max }` — pivot düzeniyle aynı yapı; `hidden`: gizlenen seriler |
| `table` | `L` (aynı) ve `T: { heat, tot, limit, cf }` — `cf`: koşullu biçim kuralları |
| `kpi` | `K: { f, agg, dateF, grain ('y'\|'q'\|'ym'\|'d'), show ('total'\|'last'), cmp ('none'\|'prev'\|'target'), target, good ('up'\|'down'), spark }` |
| `text` | `X: { body, size ('sm'\|'md'\|'lg'\|'xl'), align ('left'\|'center') }` — `**kalın**` desteklenir |

Pano nesnesi: `{ id, name, widgets: [...], slicers: ['Bölge', 'Tarih'], sf: { alan: filtre }, usePivot: false }`. `sf` dilimleyici seçimleridir (filtre biçimi "Filtreler" bölümündekiyle aynı).

| Metot | Açıklama |
|---|---|
| `getDashboards()` | `{ list, cur }` (Promise) |
| `setDashboards({ list, cur })` | Tüm panoları değiştirir. |
| `createDashboard(ad, { auto })` | Yeni pano; `auto: true` ise veriden bileşen önerir (Promise → pano). |
| `openDashboard(id \| ad?)` | Pano sekmesine geçer (Promise). |
| `addWidget(bileşen, pano?)` | Bileşen ekler, kimliğini döndürür (Promise). |
| `removeWidget(id)`, `setDashboardEditMode(bool)`, `exportDashboardPNG()` | |
| `getDesign()`, `setDesign(D)` | Pivot grafiğinin tasarımı. |

Olay: `dashboardChange` (pano her değiştiğinde `{ list, cur }`). Kullanıcıya özel sunucuda saklamak için:

```js
PivotStudyo.create('#rapor', {
  url: '/api/raporlar/satis',
  dashboardStorage: {
    load: () => fetch('/api/panolar/satis').then(r => r.ok ? r.json() : null),
    save: obj => fetch('/api/panolar/satis', { method: 'PUT', headers: {'Content-Type':'application/json'}, body: JSON.stringify(obj) })
  }
});
```

## Görünümleri kaydetme ve geri getirme

Görünüm yalnızca **düzeni** saklar, **veriyi saklamaz**: satır ve sütun alanları, değerler, filtreler (IN listeleri dahil), hesaplanan alanlar, sıralama, tarih gruplama, daraltılmış gruplar, gizlenen grafik serileri, tablo/grafik seçimi ve seçenekleri. Kullanıcı üst çubuktaki **Görünümler** menüsünden kaydeder, listeden tıklayarak geri getirir, birini **varsayılan** yapabilir (düzen boşken veri yüklenince otomatik uygulanır), dosyaya aktarıp başkasıyla paylaşabilir.

Varsayılan olarak görünümler tarayıcıda (`storageKey` ile ayrılmış olarak) saklanır. Kullanıcıya özel, sunucuda saklamak için:

```js
PivotStudyo.create('#rapor', {
  url: '/api/raporlar/stok',
  viewStorage: {
    list:   ()  => fetch('/api/gorunumler/stok').then(r => r.json()),                       // [{ name, ... }, …]
    save:   v   => fetch('/api/gorunumler/stok', { method: 'PUT', headers: {'Content-Type':'application/json'}, body: JSON.stringify(v) }),
    remove: ad  => fetch('/api/gorunumler/stok/' + encodeURIComponent(ad), { method: 'DELETE' })
  }
});
```

Görünüm nesnesi düz JSON'dur (`getCurrentView()` ile aynı yapı, ayrıca `name`, `saved`, `default`); olduğu gibi saklayıp geri döndürmeniz yeterlidir.

## Ayarları sunucuda saklama (yedeğe gerek kalmadan)

Kişisel ayarlar varsayılan olarak tarayıcıda saklanır ve tarayıcı verisi silinince kaybolur. `settingsUrl` verildiğinde **tüm kişisel ayarlar** (görünümler ve varsayılan görünüm, hesaplanan alanlar, koşullu biçimler ve grafik tasarımları dahil düzenler, panolar, tema) kullanıcının sunucudaki kaydına yazılır. Kullanıcının bir şey yapması gerekmez:

```js
PivotStudyo.create('#rapor', {
  storageKey: 'satis-raporu',                       // ekran başına ayrı ayar belgesi
  settingsUrl: '/api/pivot-ayarlar/satis-raporu'    // kullanıcı, sunucuda oturumdan belirlenir
});
```

**Nasıl çalışır**
- Açılışta ayarlar sunucudan okunur. Her değişiklik ~1 sn sonra sunucuya yazılır; sayfa kapanırken bekleyen değişiklik de gönderilir.
- Tarayıcı yalnızca **önbellek** olarak kullanılır. Sunucu geçici olarak erişilemezse son kopya ile çalışmaya devam edilir, değişiklikler kaybolmaz ve sunucu dönünce otomatik gönderilir (5 sn, 15 sn, 1 dk, 5 dk aralıklarla yeniden denenir).
- Sunucuda kullanıcının kaydı yoksa (ilk kullanım), tarayıcıdaki eski ayarları otomatik olarak sunucuya taşınır.
- Sunucu saklama açıkken **Yedek** düğmesi varsayılan olarak gizlenir (`showBackup: true` ile gösterilebilir). Yedekleme API'leri çalışmaya devam eder.
- Web servisi bağlantı bilgisi (başlıklarda erişim anahtarı olabileceği için) varsayılan olarak tarayıcıda kalır; `syncConnection: true` ile o da sunucuya yazılır.
- Kod tarafında ayrıca `viewStorage` / `dashboardStorage` verdiyseniz, görünümler / panolar için onlar kullanılır.

**Sunucu sözleşmesi** (iki uç yeterli)

| İstek | Yanıt |
|---|---|
| `GET {settingsUrl}` | `200` + belge (JSON) veya kayıt yoksa `404` / `204` |
| `PUT {settingsUrl}` (gövde: belge) | `200` veya `204` |

Belge biçimi: `{ "format": "pivot-studyo-ayarlar", "version": 1, "storageKey": "satis-raporu", "updatedAt": "…", "settings": { … } }`. Sunucu belgeyi olduğu gibi saklayıp aynen geri döndürmelidir; içini yorumlaması gerekmez.

> **Güvenlik:** Kullanıcı kimliğini istekten (URL, gövde) **değil**, sunucudaki oturumdan (Windows kimlik doğrulama, oturum çerezi vb.) alın. Böylece bir kullanıcı başkasının ayarlarını okuyamaz/değiştiremez.

**Örnek Oracle tablosu**

```sql
CREATE TABLE PIVOT_KULLANICI_AYAR (
  KULLANICI     VARCHAR2(100)  NOT NULL,
  EKRAN         VARCHAR2(100)  NOT NULL,   -- storageKey
  AYAR_JSON     CLOB           NOT NULL,
  GUNCELLEME    TIMESTAMP      DEFAULT SYSTIMESTAMP NOT NULL,
  CONSTRAINT PK_PIVOT_KULLANICI_AYAR PRIMARY KEY (KULLANICI, EKRAN)
);

-- GET
SELECT AYAR_JSON FROM PIVOT_KULLANICI_AYAR WHERE KULLANICI = :kullanici AND EKRAN = :ekran;

-- PUT
MERGE INTO PIVOT_KULLANICI_AYAR t
USING (SELECT :kullanici KULLANICI, :ekran EKRAN FROM dual) s
   ON (t.KULLANICI = s.KULLANICI AND t.EKRAN = s.EKRAN)
 WHEN MATCHED THEN UPDATE SET t.AYAR_JSON = :json, t.GUNCELLEME = SYSTIMESTAMP
 WHEN NOT MATCHED THEN INSERT (KULLANICI, EKRAN, AYAR_JSON) VALUES (s.KULLANICI, s.EKRAN, :json);
```

**Kendi saklama kodunuzla** (ör. mevcut bir servis katmanınız varsa):

```js
PivotStudyo.create(el, {
  settingsStorage: {
    load: () => benimServis.ayarOku('satis-raporu'),        // belge veya null
    save: belge => benimServis.ayarYaz('satis-raporu', belge)
  }
});
```

**Durum ve olaylar**

```js
pv.getSettingsStatus();   // { mode: 'server' | 'offline' | 'loading' | 'local', dirty, lastLoaded, lastSaved, error }
await pv.syncSettings();  // bekleyen değişiklikleri hemen gönder (true/false)
await pv.reloadSettings();// sunucudan yeniden oku
await pv.settingsReady(); // ilk okuma bitene kadar bekle
pv.on('settingsSaved', d => …); pv.on('settingsError', d => …); pv.on('settingsLoaded', d => …);
```

Aynı kullanıcı aynı ekranı iki sekmede/bilgisayarda aynı anda değiştirirse son kaydedilen geçerli olur.

## Ayarları yedekleme ve geri yükleme

Görünümler, panolar, tema ve son Web/API bağlantısı varsayılan olarak tarayıcıda (`storageKey` önekiyle) saklanır. Tarayıcı verileri silinirse kaybolmamaları için kullanıcı üst çubuktaki **Yedek ▾** menüsünden tek bir `.json` dosyası indirir ve gerektiğinde **Yedekten geri yükle** ile yükler. Yedek dosyası uygulamanın üzerine sürüklenip bırakılarak da yüklenebilir.

Yedeğe giren bölümler (veri **girmez**):

| Bölüm | İçerik |
|---|---|
| `views` | Kayıtlı görünümler (varsayılan görünüm işaretiyle) |
| `dashboards` | Panolar: bileşenler, tasarım, dilimleyiciler, seçili pano |
| `workspace` | O anki çalışma düzeni: satırlar, sütunlar, değerler, filtreler, hesaplanan alanlar, koşullu biçimler, grafik tasarımı |
| `theme` | Seçili tema |
| `connection` | Son Web/API bağlantısı (adres, yöntem, JSON yolu). İstek başlıkları yetki anahtarı içerebileceği için yalnızca kullanıcı işaretlerse eklenir. |

Geri yüklerken bölümler tek tek seçilebilir. **Birleştir** mevcutları korur, aynı adlı görünümlerin ve aynı kimlikli panoların üzerine yazar; **Değiştir** seçilen bölümlerdeki mevcut görünüm ve panoları silip yedektekileri yükler. Veri henüz yüklenmemişse çalışma düzeni veri yüklendiğinde uygulanır. Özel `viewStorage` / `dashboardStorage` kullanıyorsanız yedekleme o depolardan okur ve onlara yazar.

```js
const yedek = await pv.exportSettings();                       // { type:'pivotStudyo.backup', version:1, created, parts:{…} }
await pv.downloadSettings({ includeHeaders: false });          // dosya olarak indir
await pv.importSettings(yedek, { mode: 'merge', parts: ['views', 'dashboards'] });   // mode: 'merge' | 'replace'
pv.openBackup(); pv.openRestore();                             // pencereleri açar
pv.getLastBackupDate();                                         // son yedek tarihi (ISO) veya null
```

Olaylar: `backupCreated`, `backupRestored`. Yedeği sunucuda saklamak isterseniz `exportSettings()` çıktısını kendi servisinize gönderip `importSettings()` ile geri yükleyebilirsiniz.

## Görünüm, temalar ve yardım

```js
// Düğmeleri ve paneli çalışırken aç/kapat
pv.setVisible({ source: false, reports: false });   // Veri Kaynağı ve Raporlar düğmeleri gizlenir
pv.setVisible({ export: true });                     // Dışa Aktar geri gelir
pv.hidePanel();                                       // Alanlar + Değerler paneli gizlenir
pv.setVisible({ panelButton: false });               // kullanıcı paneli geri açamasın

// Tema
pv.setTheme('koyu');                                  // 'acik' | 'koyu' | 'lacivert' | 'kum'
pv.on('theme', ad => console.log('Yeni tema:', ad));
PivotStudyo.themes;                                   // ['acik','koyu','lacivert','kum']

// Yardım
pv.openHelp('filtre');
pv.getHelpTopics();                                   // [{ id, title }, …]
```

Temalar tablo, menüler, pencereler ve grafik renklerini birlikte değiştirir. Kullanıcı da üst çubuktaki **Tema** düğmesinden seçebilir.

Yardım konuları: `baslangic`, `kaynak`, `alanlar`, `duzen`, `degerler`, `gosterim`, `tarih`, `siralama`, `filtre`, `tablo`, `grafik`, `detay`, `rapor`, `disa`, `gorunum`, `ipucu`. Arayüzdeki **?** işaretleri (Alanlar, Satırlar, Sütunlar, Değerler, özetleme ve gösterim menüleri, tarih gruplama, sıralama, filtre penceresi ve filtre çubuğu, tablo ve grafik seçenekleri, veri kaynağı, raporlar, dışa aktarma, detay ve tema menüsü) ilgili konuyu açar. Yardım penceresinde konu listesi ve arama kutusu vardır.

## Pano bileşenleri

`addWidget(tanım, pano)` ile veya panoda **＋ Bileşen ▾** menüsünden eklenir. Ortak alanlar: `type`, `title`, `w` (1–12 sütun), `h` (yükseklik birimi), `D` (renk/biçim), `L.filters` (bileşene özel filtre).

| `type` | Ne gösterir | Ayar nesnesi |
|---|---|---|
| `chart` | 19 grafik türü | `L: { rows, cols, vals, chart, max }`, `D` |
| `kpi` | Tek sayı, eğilim, dönem / hedef karşılaştırması | `K: { f, agg, dateF, grain, cmp, target, good }` |
| `table` | Pivot tablo | `L`, `T: { heat, tot, wrap, cf }` |
| `text` | Not | `X: { body, size, align }` |
| `progress` | Hedef ilerlemesi: halka, kadran veya çubuk | `P: { f, agg, tmode: 'fixed'\|'field', target, targetF, tagg, style: 'ring'\|'gauge'\|'bar', good: 'up'\|'down' }` |
| `rank` | Sıralama (İlk N): madalya, çubuk, pay | `R: { cat, f, agg, n, order: 'desc'\|'asc', share }` |
| `insight` | Öne çıkanlar: otomatik cümleler | `I: { f, agg, cat, dateF, grain, n }` |
| `calendar` | Takvim ısı haritası (günlük) | `C: { dateF, f, agg, year }` |
| `list` | Kayıt listesi | `Lst: { cols: [...], sort, dir, n }` |
| `header` | Bölüm başlığı | `X: { body, sub, icon, style: 'band'\|'soft'\|'line', align }`, `D.color` |
| `image` | Görsel / logo | `G: { src, fit: 'contain'\|'cover', cap }` (`src`: adres veya `data:image/...`) |

```js
await pv.addWidget({ type: 'header', w: 12, h: 1, X: { body: 'Satış performansı', icon: '📈', style: 'band' } });
await pv.addWidget({ type: 'progress', w: 3, h: 3, title: 'Yıllık ciro hedefi',
  P: { f: 'Tutar', agg: 'sum', tmode: 'fixed', target: 100000000, style: 'ring' } });
await pv.addWidget({ type: 'rank', w: 4, h: 4, R: { cat: 'Satış Temsilcisi', f: 'Tutar', agg: 'sum', n: 5 } });
await pv.addWidget({ type: 'insight', w: 6, h: 4, I: { f: 'Tutar', agg: 'sum', cat: 'Bölge', dateF: 'Tarih' } });
await pv.addWidget({ type: 'calendar', w: 12, h: 3, C: { dateF: 'Tarih', f: 'Tutar', agg: 'sum' } });
await pv.addWidget({ type: 'list', w: 12, h: 4, Lst: { cols: ['Sipariş No', 'Tarih', 'Ürün', 'Tutar'], sort: 'Tutar', dir: 'desc', n: 10 } });
```

Tüm bileşenler dilimleyicilerle ve çapraz filtreyle süzülür, yedeğe ve pano dışa aktarımına dahildir, **PNG** çıktısına çizilir. Gömülü görseller pano kaydının boyutunu büyütür; ~500 KB altı dosyalar önerilir.

## Grafik Yardımı (grafik kılavuzu)

Yardım menüsünden ayrı, grafiklere özel bir kılavuzdur. Grafik araç çubuğundaki, pano araç çubuğundaki ve Tasarım penceresindeki **📊 Grafik Yardımı** bağlantısıyla açılır. İçeriği:

- **Doğru grafiği seçme:** amaca göre tür seçimi tablosu ve genel kurallar.
- **Görsel özellikler:** aynı grafiğin beş efektle (düz, gölgeli, 3B, silindir, parıltı) canlı karşılaştırması; palet, açıklama, animasyon, sayı biçimi, eksenler, hedef çizgisi, tema ve panoya taşıma.
- **19 grafik türü:** her biri için canlı örnek (kütüphanenin kendi motoruyla çizilir, dış dosya gerektirmez), ne zaman kullanılır / kaçının, Satırlar–Sütunlar–Değerler yerleşimi, kurulum adımları, görsel ipuçları ve **Bu grafiği kullan** düğmesi (mevcut verinizi o türle çizer).

```js
pv.openChartHelp();          // açık grafik türünün sayfasıyla açılır
pv.openChartHelp('funnel');  // belirli tür; 'sec' = seçim rehberi, 'gorsel' = görsel özellikler
pv.closeChartHelp();
pv.getChartTypes();          // [{ id, name, group, uses }]
PivotStudyo.create(el, { showChartHelp: false });   // düğmeleri gizle
```

## Hedef takibi grafikleri ve 3B efekt

Grafik türleri (`chart`): `bar`, `stack`, `stack100`, `hbar`, `line`, `area`, `barline`, `pie`, `donut`, `treemap`, `heatmap` ve hedef takibi için:

| Tür | Ne gösterir | Veri |
|---|---|---|
| `radar` | Her köşe bir kategori; hedef (`design.target`) kesikli çokgen | Satır: hedef adı · Değer: tamamlanma % |
| `gauge` | Her kategori için bir kadran; hedef ve üstü yeşil, `warnRatio` (varsayılan 0,8) × hedef üstü sarı, altı kırmızı | Satır: hedef · Değer: % |
| `bullet` | Hedef / gerçekleşen / aşım çubuğu, sağda hedefe göre % | 1 değer: `design.target` hedef olur · 2 değer: ikincisi satır hedefi |
| `waterfall` | Dönemlik artışlar ve toplam | Satır: dönem · `design.wfCum: true` → değerler kümülatifse farkları alınır |
| `pie3d` | Eğik, kalınlıklı 3B pasta (`design.tilt` 0,3–0,9 eğim) | Tek seri |
| `rose` | Gül / kutupsal alan: eşit açılı dilimler, yarıçap değere göre | Tek seri |
| `funnel` | Huni: adımlar arası düşüş, sağda ilk adıma göre % | Satır sırası = adım sırası |
| `lollipop` | Çizgi + daire; `design.target` verilirse yeşil/sarı/kırmızı | Tek seri |

Efekt (`design.fx`): `''` düz, `'shadow'` gölgeli, `'3d'` derinlik ve ışık (çubuklarda üst/yan yüz, pasta/halkada kalınlık, işaretçilerde küre), `'cylinder'` silindir çubuklar, `'glow'` parıltı (neon; koyu temada en iyi). `design.anim: true` grafik açılırken çubukları büyütür, dilimleri belirtir (hareket azaltma tercihi olan kullanıcılarda kapalıdır). Tasarım penceresinde **Efekt** seçeneğidir; panoda her bileşen için ayrı seçilebilir, PNG dışa aktarımına da yansır.

```js
pv.setLayout({ view: 'chart', chart: 'gauge',
  rows: [{ f: 'OBJECTIVE_DESCRIPTION' }], vals: [{ f: 'COMPLETED_PERCENTAGE', agg: 'max', label: 'Tamamlanma %' }],
  design: { target: 100, suffix: ' %', fx: '3d' } });
```

Değer alanlarına `label` verilerek tablo başlıklarında, açıklamalarda ve ipuçlarında görünen ad değiştirilebilir (ör. `label: 'Gerçekleşen'`).

## Sayı biçimi (alan bazında)

Sayılar varsayılan olarak **binlik ayırıcı olmadan** gösterilir (100000; ondalık ayırıcı virgül). Kullanıcı sayı alanına tıklayıp menüdeki **Sayı biçimi** bölümünden o alan için binlik ayırıcıyı açabilir ve ondalık basamağı seçebilir (Oto = araç çubuğundaki Ondalık ayarı). Biçim tablo, grafik değer etiketleri, pano, filtre listeleri ve ham veride geçerlidir; görünümle ve yedekle birlikte saklanır. Grafik eksenleri kısaltılmış biçimde (ör. 2,3 Mn) kalır.

```js
pv.setNumberFormat('TUTAR', { thousands: true, decimals: 2 });
pv.setNumberFormat('YIL', { thousands: false });
pv.setNumberFormat('TUTAR', null);        // varsayılana dön
pv.getNumberFormats();                    // { TUTAR: { thousands: true, decimals: 2 } }
pv.setDefaultThousands(true);             // tüm alanlar için varsayılanı değiştir
// Kayıt Sayısı için alan adı: '__count'
```

## Tablo sütun genişlikleri

Tabloda başlığın sağ kenarı sürüklenerek sütun daraltılıp genişletilebilir; çift tıklama otomatik genişliğe döndürür. Uzun metinli satır alanları varsayılan olarak `maxColumnWidth` (320 px) ile sınırlanır. **Metni kaydır** seçeneği (varsayılan açık) sığmayan metni Excel'deki gibi alt satırlara kaydırır; kapatılırsa metin … ile kısaltılır ve fareyle üzerine gelince tamamı görünür. Koddan: `pv.setLayout({ opts: { wrap: false } })`; panodaki tablolarda bileşen ayarlarında ayrı seçenektir. Bir değer sütunu daraltıldığında aynı değer alanının tüm sütunları birlikte değişir. Genişlikler görünüme, panoya eklenen tabloya ve yedeğe dahildir.

```js
pv.setColumnWidths({ 'OBJECTIVE_DESCRIPTION': 260, 'COMPLETED_PERCENTAGE': 110 });  // alan adıyla
pv.setColumnWidths({ 'r:Bölge': 140, 'v:Tutar|sum|v': 120 });                      // tam anahtarla
pv.getColumnWidths();     // { 'r:Bölge': 140, … }
pv.resetColumnWidths();
pv.on('columnResized', d => console.log(d.key, d.width));
```

## CSS'i kodla değiştirme

Stil dört katmanda değiştirilebilir. Hepsi yalnızca o bileşen örneğini etkiler (sayfada iki pivot varsa birbirine karışmaz).

### 1) Ayrı CSS dosyası

```html
<link rel="stylesheet" href="/static/pivot-studyo.css">      <!-- kendi düzenlediğiniz kopya olabilir -->
<script src="/static/pivot-studyo.slim.js"></script>          <!-- veya pivot-studyo.js -->
```

- Kütüphane stilin sayfada olup olmadığını **dosya adına bakmadan** anlar. Dosya adı değişmiş olsa da, başka bir CSS içinden `@import` ile ya da paketleyiciyle (`import './pivot-studyo.css'`) eklenmiş olsa da gömülü stili tekrar eklemez.
- Kütüphane kendi stilini eklemek zorunda kalırsa `<head>`'in **en başına** ekler. Böylece sayfanızdaki CSS dosyaları her zaman sonra gelir ve kütüphane stilinin üstüne yazabilir. Script'i CSS'ten önce ya da sonra yüklemeniz fark etmez.
- `pivot-studyo.slim.js` sayfada stil bulamazsa kendi bulunduğu klasördeki `pivot-studyo.css` dosyasını yükler. Bu, `<script type="module">` ve `import` ile yüklemede de çalışır. Paketleyicide (webpack, vite vb.) dosyanın yeri bilinemediği için orada CSS'i kendiniz ekleyin veya `cssUrl` verin.
- Dosya adı veya yeri farklıysa: `PivotStudyo.create(el, { cssUrl: '/assets/rapor.css' })`. Yüklenemezse konsola hata yazılır.
- Stil eklemeyi tamamen kapatmak için: `{ injectCSS: false }` (stilleri kendi paketleme sürecinizle veriyorsanız).

**Kendi CSS dosyanızla değiştirme**

```css
/* firma-pivot.css — pivot-studyo.css'ten SONRA yüklenmesi yeterli */
.pvs { --accent: #7a1f5c; --head-bg: #3a0f2c; --head-text: #fff; }   /* tüm temalarda geçerli */
.pvs[data-pvs-theme="koyu"] { --accent: #e07bb0; }                     /* yalnızca Koyu temada */
.pvs header { border-bottom: 3px solid var(--accent); }
.pvs .pv th { font-size: 13px; }
```

Hazır temaların renkleri de CSS dosyasında `.pvs:where([data-pvs-theme="koyu"])` kurallarıyla tanımlıdır; düşük öncelikli oldukları için `.pvs { … }` ile yazdığınız değerler tüm temalarda geçerli olur. Yalnızca bir temayı değiştirmek için `.pvs[data-pvs-theme="…"]` kullanın. Açılan pencereler de `.pvs` sınıfını taşıdığı için aynı kurallar onlara da uygulanır.

Not: Kodla verilen `setCSSVariables` / `cssVariables` değerleri, CSS dosyasındaki değerlerden önceliklidir.

### 2) CSS değişkenleri (renkler)

```js
PivotStudyo.create(el, {
  cssVariables: { accent: '#7a1f5c', 'head-bg': '#3a0f2c', 'head-text': '#fff' }
});

pv.setCSSVariables({ accent: '#c0392b', 'z-cols': '#d4145a' });   // değiştir
pv.setCSSVariable('--line', '#d0d7e2');                           // tek değişken ('--' yazmak isteğe bağlı)
pv.setCSSVariables({ accent: null });                             // geri al (temanın değeri döner)
pv.setCSSVariables({}, { replace: true });                        // tüm değişiklikleri sıfırla
pv.getCSSVariables();                                             // sizin verdikleriniz
pv.getCSSVariables({ computed: true });                           // ekrandaki son değerler
PivotStudyo.cssVariables;                                         // tüm değişkenler ve varsayılanları
```

Verdiğiniz değişkenler tema değişse de korunur (temanın üstüne yazılır). Yalnızca belirli bir temayı değiştirmek istiyorsanız 4. maddedeki `addTheme` daha uygundur.

### 3) Özel CSS kuralları

```js
pv.setCustomCSS(`
  :scope .pv th        { font-size: 13px; }
  :scope header        { border-bottom: 3px solid var(--accent); }
  :scope .fld          { border-radius: 2px; }
`);
pv.addCustomCSS(':scope .pvs-modal .mb { max-height: 70vh; }');  // sona ekler
pv.getCustomCSS(); pv.clearCustomCSS();
// veya başlangıçta: { customCSS: '...' }
```

`:scope` yazdığınız yer otomatik olarak bu bileşen örneğine (ana alan ve açılan pencereler) daraltılır. `:scope` kullanmazsanız kural sayfadaki tüm Pivot Stüdyo bileşenlerini etkiler. Kök öğeye ek sınıf vermek için `{ className: 'firma-pivot' }` kullanabilirsiniz; bu sınıf açılan pencerelerin katmanına da eklenir.

### 4) Kendi temanız ve grafik renkleri

```js
pv.addTheme('firma', {
  name: 'Firma kurumsal',          // Tema menüsünde görünen ad
  base: 'lacivert',                // eksik değerler bu temadan alınır (acik | koyu | lacivert | kum)
  vars:  { accent: '#7a1f5c', 'head-bg': '#3a0f2c', 'head-text': '#ffffff' },
  chart: { palette: ['#7a1f5c', '#e0a100', '#1f7a5c', '#2b6cb0'], grid: '#ece4ea' },
  apply: true                      // hemen uygula
});
pv.removeTheme('firma');

pv.setChartColors({ palette: ['#1f4e8c', '#e07b00', '#2e8b57'], text: '#222', grid: '#eee' });
pv.setChartColors(null);           // grafik renklerini temaya bırak
pv.getChartColors();
// Başlangıçta: { themes: { firma: {...} }, theme: 'firma', chartColors: {...} }
```

Grafik renk anahtarları: `palette`, `bg`, `text`, `label`, `axis`, `faint`, `grid`, `zero`, `other`, `heat` (`'r,g,b'` biçiminde, ısı haritası için).

Tüm stil ayarlarını tek seferde almak/vermek için `pv.getStyle()` / `pv.setStyle({ theme, cssVariables, customCSS, chartColors, themes })`. Bu sayede firma stilini bir JSON olarak saklayıp tüm sayfalarda aynen uygulayabilirsiniz.

### CSS değişkenleri

| Değişken | Varsayılan (açık tema) |
|---|---|
| `--bg` | `#f4f6f9` |
| `--surface` | `#fff` |
| `--soft` | `#f7f9fb` |
| `--hover` | `#eef2f7` |
| `--line` | `#e3e7ee` |
| `--line2` | `#eef1f5` |
| `--dash` | `#cfd6e0` |
| `--text` | `#1d2430` |
| `--text2` | `#394250` |
| `--muted` | `#5b6575` |
| `--faint` | `#8a93a3` |
| `--accent` | `#257de0` |
| `--accent-h` | `#1f6fc9` |
| `--accent-soft` | `#e8f1fc` |
| `--accent-ink` | `#1757ac` |
| `--accent-line` | `#c9ddf6` |
| `--danger` | `#d9363e` |
| `--danger-soft` | `#fdecec` |
| `--neg` | `#c0392b` |
| `--ok` | `#007a62` |
| `--gt` | `#eef3fa` |
| `--gt2` | `#e4ecf7` |
| `--tdate-bg` | `#fff1e8` |
| `--tdate-fg` | `#b4501b` |
| `--tcount-bg` | `#e6f7f2` |
| `--tipbg` | `#1d2430` |
| `--overlay` | `rgba(255,255,255,.6)` |
| `--head-bg` | `#fff` |
| `--head-text` | `#1d2430` |
| `--head-muted` | `#5b6575` |
| `--z-filt` | `#8a93a3` |
| `--z-cols` | `#f47230` |
| `--z-rows` | `#00a888` |
| `--z-vals` | `#257de0` |
| `--calc-fg` | `#5b3fd0` |


Önemli olanlar: `accent` (ana renk), `head-bg` / `head-text` (üst çubuk), `bg` / `surface` (zemin), `text` / `muted` (yazı), `line` (çizgiler), `gt` / `gt2` (ara toplam ve genel toplam satırları), `z-cols` / `z-rows` / `z-vals` (Sütunlar / Satırlar / Değerler bölge renkleri), `neg` (negatif sayılar).

## Yardımı ayrı dosyadan kullanma

```js
// HTML veya JSON dosyasından
PivotStudyo.create(el, { helpUrl: '/static/pivot-studyo-yardim.html' });
await pv.loadHelp('/static/pivot-studyo-yardim.json');
await pv.loadHelp('/static/firma-ek-konular.html', { mode: 'merge' });

// Koddan
pv.setHelp([{ id: 'firma-sss', title: 'Sık sorulanlar', html: '<p>…</p>' }]);
pv.setHelp({ filtre: '<p>Bizim filtre kurallarımız…</p>' }, { mode: 'append' });
pv.getHelp();      // [{ id, title, html }, …] — dosyaya kaydedip düzenleyebilirsiniz
pv.resetHelp();    // yerleşik yardıma dön
```

- **mode**: `'merge'` (varsayılan; aynı kimlikli konunun yerine geçer, yenileri sona eklenir), `'replace'` (yalnızca verilen konular kalır), `'append'` (aynı kimlikli konunun sonuna ekler).
- **HTML biçimi**: her konu `<section data-help-id="filtre" data-title="Filtreler">…</section>`. `data-title` yoksa bölümdeki ilk başlık (h1–h3) konu adı olur. Konular arası bağlantı: `<a data-ht="kosullu">Koşullu biçimlendirme</a>`.
- **JSON biçimi**: `[{ "id": "filtre", "title": "Filtreler", "html": "<p>…</p>" }, …]`.
- Arayüzdeki **?** işaretleri konu kimliğiyle bağlıdır (`baslangic`, `kaynak`, `alanlar`, `hesaplanan`, `duzen`, `degerler`, `gosterim`, `tarih`, `siralama`, `filtre`, `tablo`, `kosullu`, `grafik`, `pano`, `tasarim`, `detay`, `rapor`, `disa`, `yedek`, `gorunum`, `ipucu`). Bu kimlikleri koruyun; olmayan bir kimlik istenirse ilk konu açılır.
- Güvenlik: yüklenen içerikteki `<script>`, `<iframe>`, `<style>`, `on…=` olay öznitelikleri ve `javascript:` bağlantıları temizlenir. İçerik tamamen sizin kontrolünüzdeyse `{ sanitize: false }` ile kapatılabilir (başlangıçta `sanitizeHelp: false`).
- Kendi yardım sisteminize yönlendirmek için: `{ helpHandler: (konu, bilgi) => { window.open('/kilavuz#' + konu); return false; } }`. `false` dönerse yerleşik pencere açılmaz.

## Kurumsal veriyle kullanım (ör. Oracle / IFS view'ları)

Tarayıcı veritabanına doğrudan bağlanamaz. View'ı JSON döndüren bir uç nokta üzerinden yayınlayın; yetki kontrolünü sunucu tarafında yapın:

```js
PivotStudyo.create('#rapor', {
  url: '/api/raporlar/stok-durumu',       // sunucu, kullanıcının yetkisini kontrol edip JSON döndürür
  request: { credentials: 'include' },
  showSource: false,                      // kullanıcı başka kaynak yükleyemesin
  storageKey: 'rapor.stok',
  onChange: l => fetch('/api/kullanici-duzen/stok', { method: 'PUT', body: JSON.stringify(l) })
});
```

Kullanıcının kaydettiği düzeni bir sonraki açılışta `layout` olarak geri verebilirsiniz.

## Sorun giderme: pencereler yanlış yerde veya yarım açılıyor

Kütüphane, açılan pencereleri (Veri Kaynağı, Görünümler, filtre, hesaplanan alan, yardım, menüler) bileşenin içinde değil, sayfanın `<body>` öğesine eklenmiş ayrı bir katmanda gösterir. Böylece bileşeni koyduğunuz kapsayıcıdaki `transform`, `filter`, `overflow: hidden`, `contain` gibi özellikler pencereleri kaydıramaz veya kırpamaz. Bu özellikler yan menülü yönetim paneli şablonlarında sık bulunur. Pencereler her zaman ekranın ortasında açılır.

Sorun sürerse tarayıcı konsolunda şunu çalıştırıp çıktıyı paylaşın:

```js
pv.diagnose();   // { version, quirksMode, overlayParent, viewport, ancestors: ['div.content-wrapper → transform, overflow: hidden', …] }
```

- `quirksMode: true` ise sayfanın en başına `<!DOCTYPE html>` ekleyin.
- `html` veya `body` üzerinde `zoom` varsa (bazı kurumsal uygulamalar ekranı böyle ölçekler) pencere boyutları etkilenebilir.

## Notlar

- Tarayıcı desteği: güncel Chrome, Edge, Firefox ve Safari. Excel okuma için `DecompressionStream`, dar ekran düzeni için CSS container query gerekir.
- Bütün hesaplama tarayıcıda yapılır. Birkaç yüz bin satıra kadar akıcıdır; daha büyük veriler için sunucuda özetleyip gönderin.
- Arayüz dili Türkçedir.
- Stiller `.pvs` sınıfıyla sınırlandırılmıştır; sayfanızın stillerini etkilemez. Açılan pencereler `pvs-` önekli sınıflar kullanır ve her zaman ekranın ortasında açılır (Bootstrap gibi kütüphanelerin `.modal`, `.toast` sınıflarıyla çakışmaz).


## Alan türleri (v1.15)

Öncelik sırası: `setFieldTypes` ile verilenler → `fieldTypes` seçeneği → veriyle gelen kaynak tipleri → otomatik algılama (`typeDetect`).

**1. Tek satırda kurallar (joker / düzenli ifade)**
```js
PivotStudyo.create(el, {
  fieldTypes: {
    '*_NO': 'text', '*_ID': 'text', '*PERIOD*': 'text',   // numara, kimlik, dönem alanları metin
    '*_DATE': 'date', '*TARIH*': 'date',
    '/^(QTY|AMOUNT|PRICE)/': 'number'
  }
});
```

**2. Yalnızca JSON'daki gerçek tipe güven**
```js
PivotStudyo.create(el, { typeDetect: 'native' });   // "1001" metin kalır, 1001 sayı olur
```

**3. Tipleri veriyle birlikte gönder (IFS / Oracle için önerilen)**
Servis şu biçimlerden birini döndürürse tipler kaynaktan alınır, tahmin yapılmaz:
```json
{ "columns": [ {"name":"ORDER_NO","type":"VARCHAR2"}, {"name":"QTY","type":"NUMBER"}, {"name":"DUE_DATE","type":"DATE"} ],
  "rows": [ ["A-1001", 5, "2026-01-15"], ... ] }
```
```json
{ "headers": ["ORDER_NO","QTY"], "types": ["VARCHAR2","NUMBER"], "rows": [["A-1001",5]] }
```
`rows` dizi ya da nesne olabilir; sütun bilgisinde `name`/`COLUMN_NAME` ve `type`/`DATA_TYPE` adları tanınır. Oracle tipleri: `VARCHAR2/CHAR/CLOB` → metin, `NUMBER/INTEGER/FLOAT` → sayı, `DATE/TIMESTAMP` → tarih.

Oracle tarafında sütun tipleri: `SELECT column_name, data_type FROM all_tab_columns WHERE table_name = 'GOREV_VIEW' ORDER BY column_id`

**4. Sonradan toplu değiştirme**
```js
pv.setFieldTypes({ '*_NO': 'text', PERIOD: 'text' });   // yeniden yüklemelerde de geçerli kalır
pv.setFieldTypes({ X: 'number' }, { keep: false });      // yalnızca mevcut veri için
pv.on('fieldtypes', e => console.log(e.changed));
```


## Dilim vurgusu (v1.16)
Pasta, halka, 3B pasta ve gül grafiklerde Tasarım penceresinde görünür; panodaki her grafik için ayrı ayarlanabilir.

| Tasarım anahtarı | Değerler | Açıklama |
|---|---|---|
| `pop` | `'shift'` (varsayılan), `'scale'`, `'ring'`, `'none'` | Üzerine gelince: dışa kaydır, büyüt, dış halka (renkli yay), yok. Eski `false` değeri `'none'` sayılır. |
| `popDim` | `true`/`false` | Üzerine gelinen dışındaki dilimler soluklaşır. |
| `popCenter` | `true`/`false` | Yalnızca halka: ortadaki toplamın yerine dilimin değeri, adı ve payı gösterilir. |
| `popClick` | `true`/`false` | Tıklanan dilim ayrık kalır; tekrar tıklayınca geri döner. |
| `explode` | `''`, `'max'`, `'cat'`, `'all'` | Baştan ayrık çizilen dilim: en büyük, seçilen kategori, tümü. |
| `explodeCat` | metin | `explode:'cat'` için kategori adı; birden çoksa virgülle (`'Ege, Akdeniz'`). |

```js
pv.setDesign({ pop: 'scale', popDim: true, popCenter: true, explode: 'max' });
pv.addWidget({ type: 'chart', L: { rows:[{f:'Bölge'}], vals:[{f:'Tutar',agg:'sum'}], chart:'donut' },
               D: { pop: 'ring', explode: 'cat', explodeCat: 'Marmara' } });
```
Ayrık dilimler (baştan ya da tıklanarak) PNG dışa aktarımına da yansır. Hareket azaltma tercihi olan kullanıcılarda geçişler animasyonsuzdur.


## Tam ekran (v1.17–1.18)
**Tablo ve grafik:** Araç çubuğundaki **⛶ Tam ekran** düğmesi tabloyu ya da grafiği tam ekrana alır. Uygulama başlığı ve durum çubuğu gizlenir; Alanlar paneli, araç çubuğu, filtre çubuğu ve Satırlar/Sütunlar alanları görünür kalır. Panel tam ekranda da **Panel** düğmesiyle açılıp kapatılabilir; böylece tam ekrandan çıkmadan alan eklenebilir. Tam ekrandayken Tablo / Grafik / Pano arasında geçilebilir. `pv.fullscreen(true|false)`, `pv.isFullscreen()`.

**Pano:**
Pano araç çubuğundaki **⛶ Tam ekran** düğmesi seçili panoyu tam ekranda gösterir; uygulama başlığı, alanlar paneli ve durum çubuğu gizlenir, pano tüm genişliği kullanır. Üstteki **Tablo / Grafik / Pano / Ham Veri** sekmeleri görünür kalır, tam ekrandan çıkmadan görünümler arasında geçilebilir. Dilimleyiciler, çapraz filtre, ipuçları ve bileşen düzenleme tam ekranda da çalışır.
Çıkmak için **Esc** tuşuna ya da **✕ Tam ekrandan çık** düğmesine basın. Tarayıcı gerçek tam ekrana izin vermiyorsa (ör. izinsiz iframe) pano sayfayı kaplayan bir görünümde açılır; Esc ve düğme yine çalışır.

```js
pv.panoFullscreen(true);      // panoya geçer ve tam ekran yapar
pv.panoFullscreen(false);     // tam ekrandan çıkar
pv.isPanoFullscreen();        // true / false
```
Sayfanızda iframe içinde kullanıyorsanız gerçek tam ekran için iframe'e `allow="fullscreen"` ekleyin.


## Alan görünen adları / takma ad (v1.19)
Veritabanından gelen alan adları (ör. `REGION_CODE`) değişmeden kalır; tablolar, grafik başlıkları, açıklamalar, filtreler, dilimleyiciler, pano bileşenleri ve dışa aktarılan tablolar **görünen adlarla** gösterilir. Görünümler, filtreler ve panolar alanın kaynak adıyla saklandığı için ad değiştirmek kayıtlı hiçbir şeyi bozmaz.

**Kullanıcı:** Alan listesinde alana tıklayıp **Görünen ad…**, satır/sütun çipi menüsünden **Görünen ad…** ya da listenin üstündeki **Aa Görünen adlar** düğmesi (tüm alanlar tek tabloda). Kaynak ad listede küçük gri yazıyla görünür.

**Öncelik:** kullanıcının verdiği ad → koddan verilen ad → veriyle gelen ad → kaynak ad.

**Kalıcılık:** Kullanıcı adları kişisel ayarlarda saklanır (`settingsUrl` varsa sunucuda). **Görünüm kaydedildiğinde** o anki adlar görünümle birlikte saklanır, görünüm açılınca geri yüklenir. Kullanıcı adları **Yedek ▾ → Ayarları yedekle** dosyasına da "Alan görünen adları" bölümü olarak eklenir (koddan verilen adlar koddan geldiği için yedeğe yazılmaz); geri yüklemede Birleştir aynı alanların adlarını günceller, Değiştir mevcut kullanıcı adlarını silip yedektekileri yükler.

**Kod:**
```js
PivotStudyo.create(el, { fieldAliases: { REGION_CODE: 'Bölge', AMOUNT: 'Tutar (TL)' } });

pv.setFieldAliases({ CHANNEL: 'Satış Kanalı' });                 // koddan (kullanıcı adı varsa o öncelikli)
pv.setFieldAliases({ CHANNEL: 'Satış Kanalı' }, { override: true }); // kullanıcının o alana verdiği adı da kaldırır
pv.setFieldAliases({ CHANNEL: 'Kanal' }, { user: true });        // kullanıcı adı olarak yaz
pv.setFieldAlias('AMOUNT', 'Ciro');
pv.getFieldAliases();      // { REGION_CODE: 'Bölge', ... } (geçerli adlar)
pv.getFieldAlias('AMOUNT');
pv.openAliasEditor('AMOUNT');
pv.on('aliasChanged', m => console.log(m));
```

**Veriyle birlikte göndermek:** `columns` biçiminde `alias` / `caption` / `comments` / `label` verilirse görünen ad olarak kullanılır (Oracle'da `ALL_COL_COMMENTS.COMMENTS` bunun için idealdir):
```json
{ "columns": [ {"name":"REGION_CODE","type":"VARCHAR2","comments":"Bölge"}, {"name":"AMOUNT","type":"NUMBER","alias":"Tutar"} ],
  "rows": [ ["Marmara", 120] ] }
```
`{ headers, types, aliases, rows }` biçiminde `aliases` dizi ya da nesne olabilir.


## Uygulama adı ve kurum amblemi (v1.20)
Başlıkta varsayılan ad **SDT ERP Pivot**'tur. Kod ile değiştirilebilir:
```js
PivotStudyo.create(el, {
  title: 'SDT ERP Pivot',
  logo: '/static/sdt-logo.svg'          // resim adresi, data:image/... adresi ya da doğrudan <svg>…</svg> metni
});
```
Varsayılan olarak başlıkta SDT amblemi gösterilir; amblem dosyaya gömülüdür (dış bağlantı gerekmez) ve temanın yazı rengini alır, böylece açık ve koyu temalarda okunur. `logo` verilirse amblemin yerine geçer. Amblem başlıkta 24 px yüksekliğe sığdırılır. Kapalı ağda dış bağlantı gerekmemesi için amblemi kendi sunucunuzdan ya da data: adresi olarak verin. Tek dosyalık uygulamada (pivot-studyo-uygulama.html) aynı işi dosyadaki `BRAND_LOGO` sabiti görür.
