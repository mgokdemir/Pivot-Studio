# Pivot Stüdyo — JavaScript kütüphanesi (v1.5.1)

Web uygulamalarına gömülebilen, bağımlılıksız pivot tablo ve grafik bileşeni. Tek dosyadır (`pivot-studyo.js`, ~110 KB), stillerini kendisi ekler, internet bağlantısı gerektirmez. Kapalı ağda çalışır.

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
| `fieldTypes` | nesne | Tür zorlama: `{ 'Sipariş No': 'text', 'Tarih': 'date', 'Tutar': 'number' }`. Verilmezse otomatik algılanır. |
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
| `showPanel` | boolean | `false`: soldaki Alanlar + Değerler paneli kapalı başlar. |
| `showPanelButton` | boolean | `false`: kullanıcının paneli açıp kapattığı **Panel** düğmesini gizler. |
| `showThemes` | boolean | `false`: **Tema** düğmesini gizler (tema yine koddan değiştirilebilir). |
| `showHelp` | boolean | `false`: **Yardım** düğmesini ve ekrandaki tüm **?** işaretlerini gizler. |
| `showSample` | boolean | `false`: "Örnek veri" seçeneğini gizler. |
| `theme` | metin | Başlangıç teması: `'acik'`, `'koyu'`, `'lacivert'`, `'kum'`. Verilmezse kullanıcının son seçimi, o da yoksa `'acik'`. |
| `rememberTheme` | boolean | `false`: kullanıcının tema seçimi tarayıcıda saklanmaz. |
| `emptyText` | metin | `showSource:false` iken veri gelmeden gösterilecek yazı. |
| `notify` | boolean | `false`: "x kayıt yüklendi" bildirimini kapatır. |
| `viewStorage` | nesne | Görünümleri tarayıcı yerine kendi sunucunuzda saklamak için: `{ list(), save(görünüm), remove(ad) }` (her biri Promise döndürebilir). Aşağıdaki örneğe bakın. |
| `applyDefaultView` | boolean | `false`: varsayılan görünüm, veri yüklenince otomatik uygulanmaz. |
| `overlayContainer` | öğe / seçici | Açılan pencerelerin (menüler, pencereler, yardım, ipuçları) ekleneceği yer. Varsayılan `document.body`; genellikle değiştirmeniz gerekmez. |
| `storageKey` | metin | Kaydedilen raporlar için tarayıcı depolama anahtarı (her ekran için farklı verin). |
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
- `show`: `v` değer, `pg` % genel toplam, `pr` % satır toplamı, `pc` % sütun toplamı, `rr` satırlarda birikimli toplam, `rc` sütunlarda birikimli toplam
- `__count`: "Kayıt Sayısı" alanı
- `collapsed`, `hidden`: daraltılmış satır grupları ve gizlenen grafik serileri (görünümle birlikte saklanır).

Birikimli toplam, filtre sonrası hücre değerlerini seçilen eksendeki mevcut sıralamada toplar; iç içe gruplarda her üst grup için yeniden başlar. Ara toplamlar kendi seviyelerinde birikir, genel toplamlar normal özet değeridir. Eksen yoksa normal değer gösterilir. Boş hücreler boş kalır; Toplam ve Adet dışındaki özetlerde hesaplanan hücre değerleri toplanır. Tarih alanlarının en küçük/en büyük özetleri biriktirilmez.

### Filtreler

Filtre penceresinde değer listesi varsayılan olarak açılır. Bir değerin yanındaki **Yalnızca** düğmesi tüm diğer seçimleri kaldırır; aramayla değerleri bulabilir ve ardından **Uygula**'ya basabilirsiniz. Mevcut koşul filtreleri koşul sekmesinde açılır.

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
| `on(olay, fn)`, `off(olay, fn)` | `change`, `cellClick`, `data`, `error`, `theme`, `visibility`, `viewSaved`, `viewApplied`, `viewDeleted`, `destroy` |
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
