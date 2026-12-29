# XKT Model Görüntüleyici

**Türkçe** | [English](README_EN.md) | [Русский](README_RU.md)

xeokit `.xkt` modellerini tarayıcıda gösteren bir **web görüntüleyici ve sunucusu**, ve bu görüntüleyiciyi Excel'in yanında açıp Excel satırlarıyla 3B modeli iki yönlü eşleştiren bir **Excel eklentisi** (K-Tech_addons).

- **Sunucu** (`server.mjs`): Node.js ile yazılmış, tek dosyalık bir HTTP sunucusu. Bir klasör ağacındaki `.xkt` dosyalarını, görüntüleyici sayfasını ve Excel eklentisinin dosyalarını verir. PostgreSQL bağlıyken kullanıcı girişi, yönetim sayfası ve görünüm paylaşımı da açılır.
- **Görüntüleyici** (`viewer/`): xeokit SDK üzerinde çalışan sayfa. Dosya seçme, model ağacı, gruplama, renklendirme, gizleme / ayırma, ölçüm, kesit, öznitelik tabloları, Excel'e aktarma ve paylaşılan görünümler. Arayüz Türkçe, İngilizce ve Rusça.
- **Excel eklentisi** (`addin-xll/`, `viewer/addin/`): Excel'de satır seçince bileşenleri modelde gösterir, modelde bileşen seçince Excel satırlarını seçer. Satırları hücre rengine göre modelde renklendirir, modelden öznitelik değerlerini Excel'e yazar.

Sürüm: **1.2.4** (sunucu ve eklenti aynı sürüm numarasını taşır).

---

## İçindekiler

- [Mimari](#mimari)
- [Depo yapısı](#depo-yapısı)
- [Sunucu](#sunucu)
  - [Gereksinimler](#gereksinimler)
  - [Hızlı başlangıç (yerel geliştirme)](#hızlı-başlangıç-yerel-geliştirme)
  - [Çalışma kipleri](#çalışma-kipleri)
  - [Komut satırı seçenekleri](#komut-satırı-seçenekleri)
  - [Ortam değişkenleri ve `.env`](#ortam-değişkenleri-ve-env)
  - [Model klasörü ve sunucunun yazdığı dosyalar](#model-klasörü-ve-sunucunun-yazdığı-dosyalar)
  - [Veritabanı](#veritabanı)
  - [Kullanıcılar ve yönetim](#kullanıcılar-ve-yönetim)
  - [Oturum ve güvenlik](#oturum-ve-güvenlik)
  - [Yayına alma](#yayına-alma)
  - [API özeti](#api-özeti)
  - [Sunucu sorun giderme](#sunucu-sorun-giderme)
- [Excel eklentisi](#excel-eklentisi)
  - [Ne yapar](#ne-yapar)
  - [Dağıtım yolları](#dağıtım-yolları)
  - [XLL eklentisi: kurulum](#xll-eklentisi-kurulum)
  - [XLL eklentisi: kullanım](#xll-eklentisi-kullanım)
  - [Model verisi grubu](#model-verisi-grubu)
  - [Eşleştirme kuralları ve sınırlar](#eşleştirme-kuralları-ve-sınırlar)
  - [Güncelleme ve kaldırma](#güncelleme-ve-kaldırma)
  - [Office Add-in (manifest) yolu](#office-add-in-manifest-yolu)
  - [Şablonlar ve `Ayarlar` sayfası](#şablonlar-ve-ayarlar-sayfası)
  - [Eklenti sorun giderme](#eklenti-sorun-giderme)
  - [Eklentiyi derlemek](#eklentiyi-derlemek)
- [Testler](#testler)
- [Sürüm çıkarma](#sürüm-çıkarma)
- [Ayrıntılı belgeler](#ayrıntılı-belgeler)
- [Lisans](#lisans)

---

## Mimari

```mermaid
flowchart LR
  subgraph PC["Kullanıcı bilgisayarı"]
    B["Tarayıcı<br/>görüntüleyici (viewer/)"]
    subgraph X["Excel"]
      XLL["K-Tech_addons.xll<br/>Model sekmesi"]
      WV["WebView2 bölmesi<br/>görüntüleyici"]
      XLL <--> WV
    end
  end
  subgraph S["Sunucu"]
    N["server.mjs<br/>Node.js"]
    M[("models/<br/>.xkt dosyaları")]
    DB[("PostgreSQL<br/>kullanıcılar, oturumlar,<br/>paylaşılan görünümler")]
    N --> M
    N --> DB
  end
  B -- "HTTP(S)" --> N
  WV -- "HTTP(S)" --> N
```

- Görüntüleyici sayfası model dosyalarını sunucudan opak kimliklerle ister (`/api/xkt/<id>`); sunucu yalnız kendi taradığı klasör ağacındaki dosyaları verir, hiçbir zaman bir dosya yolu kabul etmez.
- Excel eklentisi görüntüleyicinin aynısını Excel'in sağ bölmesinde açar ve Excel ile sayfa arasında seçim iletileri taşır. Eşleştirme sunucudaki **öznitelik dizini** üzerinden yapılır: hangi anahtar değerinin hangi model dosyasında olduğu bilinir, yalnız gereken dosyalar yüklenir.
- `.xkt` dosyaları hiçbir zaman değiştirilmez. Excel'den eklenen değerler ayrı, geçici öznitelikler olarak (`Excel · Status`) saklanır.

## Depo yapısı

| Yol | İçerik |
|---|---|
| `server.mjs` | Sunucunun tamamı: dosya sunma, giriş, yönetim, paylaşım, öznitelik dizini, şablonlar |
| `db/` | Sunucunun modülleri: şema (`schema.mjs`), şifre özetleri, oturum sınırı, e-posta, paylaşılan görünümler, öznitelik dizini, `.env` okuyucu, kullanıcı aracı (`user.mjs`) |
| `db/init/*.sql` | Veritabanı şeması; sunucu her açılışta ad sırasıyla uygular |
| `viewer/` | Görüntüleyici sayfası (`index.html`), giriş, yönetim ve kurulum sayfaları, `lib/` (xeokit SDK ve sayfa modülleri), `i18n.js` |
| `viewer/addin/` | Office Add-in manifesti ve bölme sayfası; `dist/` altında XLL eklentisinin indirilen paketi (`K-Tech_addons.zip`, `version.txt`) |
| `addin-xll/` | XLL eklentisinin C# kaynağı (Excel-DNA, .NET Framework 4.8), `kur.bat`, `kaldir.bat`, `guncelle.ps1`, `build.bat`, testler |
| `test/` | Node testleri (`node --test`) |
| `docs/` | Ayrıntılı belgeler: [`sunucu.md`](docs/sunucu.md), [`excel-eklentisi.md`](docs/excel-eklentisi.md) |
| `docker-compose.yml` | Geliştirme için PostgreSQL 17 |
| `Dockerfile` | Sunucunun Docker imajı |
| `start.bat`, `start.sh` | Sunucuyu ortam değişkenleriyle başlatan betikler |

---

## Sunucu

### Gereksinimler

- **Node.js 20.12 veya üstü.** Sunucu yalnız Node.js'in kendi modüllerini kullanır.
- **npm paketleri** (`npm install`): `pg` (PostgreSQL) ve `nodemailer` (e-posta). Yalnız veritabanlı kipte gerekir; veritabanı olmadan hiçbir paket gerekmez.
- **PostgreSQL** (isteğe bağlı): giriş, yönetim ve paylaşım için. Geliştirmede `docker-compose.yml` PostgreSQL 17 başlatır.
- **SMTP sunucusu** (isteğe bağlı): yeni kullanıcılara ve sıfırlanan şifrelere e-posta göndermek için. Yoksa yönetim sayfası şifreyi yöneticiye gösterir.

### Hızlı başlangıç (yerel geliştirme)

```bash
# 1. Paketler
npm install

# 2. .env dosyası (depoya girmez; örnek aşağıda)
#    POSTGRES_PASSWORD ve PG* değerlerini yazın

# 3. PostgreSQL (Docker Desktop açık olmalı). İlk açılışta db/init/ şeması kurulur.
docker compose up -d

# 4. İlk yönetici
node db/user.mjs add admin --name "Yönetici" --email admin@firma.com --admin

# 5. Sunucu (models/ klasöründeki .xkt dosyalarıyla)
node server.mjs --models models
```

Tarayıcıda `http://127.0.0.1:3002` adresini açın ve giriş yapın.

Geliştirme için `.env` örneği (`docker-compose.yml` ile uyumlu; parolayı kendiniz seçin):

```ini
# docker compose bu parolayla veritabanını kurar
POSTGRES_PASSWORD=degistirin

# sunucunun bağlantısı
PGHOST=127.0.0.1
PGPORT=5433
PGDATABASE=httpdjcp1_xkt
PGUSER=httpdjcp1_xkt
PGPASSWORD=degistirin

# isteğe bağlı: e-posta
SMTP_HOST=smtp.firma.com
SMTP_PORT=587
SMTP_SECURE=false
SMTP_USER=bildirim@firma.com
SMTP_PASS=...
SMTP_FROM=XKT Görüntüleyici <bildirim@firma.com>
```

> `docker-compose.yml` veritabanını yalnız `127.0.0.1:5433` adresine açar (5432 başka bir konteynere bırakılmıştır). Veriler `xkt-pgdata` biriminde kalır: `docker compose down` veriyi korur, `docker compose down -v` siler.

### Çalışma kipleri

Sunucu açılırken nasıl ayarlandığına göre üç kipten birinde çalışır:

| Kip | Ne zaman | Davranış |
|---|---|---|
| **Veritabanlı** | `.env` (ya da ortam) `PG*` değerlerini taşıyor | Her ziyaretçi önce giriş yapar (`/login`). Yönetim sayfası (`/admin`), paylaşılan görünümler, kullanıcı başına Excel listeleri, oturum yönetimi açıktır. |
| **HTTP Basic** | Veritabanı yok, `--user` verilmiş | Bütün site tek bir kullanıcı adı ve parolayla korunur (`--password` ya da `PYIVIEWCAD_WEB_PASSWORD`). Giriş sayfası, paylaşım ve yönetim yoktur. Bu koruma `/addin/` dosyalarını da kapatır, bu yüzden Excel eklentisiyle önerilmez. |
| **Kurulum bekliyor** | Veritabanı yok, `--user` yok | Her sayfa kurulum sihirbazını (`/install`) gösterir. |

**Kurulum sihirbazı** (`/install`): veritabanı ve e-posta ayarlarını sayfada dener, sonra bunları `.env` dosyasına yazar, tabloları kurar, ilk yönetici hesabını oluşturur ve çalışan sunucuyu yeniden başlatmadan veritabanlı kipe geçirir. Barındırma panellerinde (Plesk, cPanel) ilk kurulumun en kolay yolu budur.

### Komut satırı seçenekleri

```
node server.mjs --models <klasör> [--port 3002] [--host 127.0.0.1]
                [--user <ad>] [--password <parola>]
                [--settings <dosya.json>] [--index <dosya.json>] [--updates <dosya.json>]
                [--users <klasör>] [--env <dosya>]
```

| Seçenek | Varsayılan | Açıklama |
|---|---|---|
| `--models` | `.` (çalışılan klasör) | `.xkt` dosyalarının klasörü. Alt klasörler taranır (ör. `DKS/G0-A71/*.xkt`). |
| `--port` | `PORT` ortam değişkeni, yoksa `3002` | Dinlenecek port. Sayı değilse adlandırılmış kanal / soket yolu sayılır (iisnode). |
| `--host` | `127.0.0.1` | Dinlenecek adres. Ağdan erişim için `0.0.0.0` (`npm start` bunu kullanır). |
| `--user`, `--password` | — | HTTP Basic koruması (yalnız veritabanı yokken). Parola `PYIVIEWCAD_WEB_PASSWORD` ile de verilir. |
| `--settings` | `<models>/viewer-settings.json` | Anahtar öznitelikler ve eklenti kataloğu ayarı |
| `--index` | `<models>/attribute-index.json` | Öznitelik dizini dosyası |
| `--updates` | `<models>/attribute-updates.json` | Veritabanı olmayan kipte Excel'den eklenen tablolar |
| `--users` | `USERS_DIR`, yoksa `server.mjs` yanındaki `public/` | Veritabanlı kipte kullanıcı klasörleri (`<klasör>/<kullanıcı>/attribute-updates.json`) |
| `--env` | `server.mjs` yanındaki `.env` | Başka bir ayar dosyası (testler kendi dosyalarıyla başlatır) |

`npm start` şunu çalıştırır: `node server.mjs --models models --host 0.0.0.0`.

### Ortam değişkenleri ve `.env`

Sunucu açılışta `server.mjs` yanındaki `.env` dosyasını okur (`KEY=value`, tırnaklı değerler, `#` yorumlar). Ortamda zaten tanımlı olan değişken `.env` dosyasındakinden önce gelir.

| Değişken | Kullanan | Açıklama |
|---|---|---|
| `PGHOST`, `PGPORT`, `PGDATABASE`, `PGUSER`, `PGPASSWORD`, `PGSSLMODE` | sunucu, `db/user.mjs` | PostgreSQL bağlantısı. Verilirse veritabanlı kip açılır. |
| `POSTGRES_PASSWORD` | `docker-compose.yml` | Geliştirme veritabanının parolası (zorunlu) |
| `SMTP_HOST`, `SMTP_PORT`, `SMTP_SECURE`, `SMTP_USER`, `SMTP_PASS`, `SMTP_FROM` | sunucu | E-posta. `SMTP_HOST` yoksa e-posta gönderilmez, şifre yöneticiye gösterilir. |
| `PORT` | sunucu | `--port` verilmezse port |
| `PYIVIEWCAD_WEB_PASSWORD` | sunucu | HTTP Basic parolası (`--password` yerine) |
| `USERS_DIR` | sunucu | `--users` verilmezse kullanıcı klasörleri |
| `XKT_PASSWORD` | `db/user.mjs` | `add` / `passwd` komutlarında şifreyi sormadan verir |
| `XKT_TEST_PGHOST`, `XKT_TEST_PGPORT`, `XKT_TEST_PGUSER`, `XKT_TEST_PGPASSWORD` | testler | Veritabanı testlerinin bağlantısı ([Testler](#testler)) |

`.env` depoya girmez (`.gitignore`). İçinde parolalar bulunur; sunucuda yalnız uygulamanın okuyabileceği izinlerle tutun.

### Model klasörü ve sunucunun yazdığı dosyalar

Model klasörü (`--models`) `.xkt` dosyalarının yanında şu dosyaları taşır:

| Dosya | İçerik |
|---|---|
| `viewer-settings.json` | `keyAttributes` (Excel eşleştirmesinde kullanılan anahtar öznitelik adları) ve `addin.store` (Office Add-in kataloğunun ağ yolu). Her istekte yeniden okunur. |
| `attribute-index.json` | Öznitelik dizini: hangi anahtar değerinin hangi model dosyasında olduğu. Sunucu açılışta ve dosya listesi her alındığında günceller; yalnız değişen dosyalar yeniden okunur. |
| `attribute-updates.json` | Veritabanı olmayan kipte görüntüleyicide Excel'den eklenen tablolar |

`viewer-settings.json` örneği:

```json
{
  "keyAttributes": ["Pipeline Reference", "Unique Spool", "UID", "Name"],
  "addin": { "store": "\\\\sunucu\\eklentiler" }
}
```

- `keyAttributes` yazılmazsa varsayılan liste kullanılır: `Pipeline Reference, Unique Spool, SpoolNumber, ISOKEY-Unique, ISOKEY-SPL, TestPackage, UniqueNumbers, Test Company, Montage Company, CWA` (en çok 50 ad, her biri en çok 64 karakter).
- Ayarlar `POST api/settings` ile de değiştirilir. Veritabanlı kipte yalnız yönetici değiştirebilir. Anahtar listesi değişince dizin hemen yeniden kurulur.
- Dizini baştan kurmak için yönetim sayfasındaki **Öznitelik dizini → Yeniden kur** düğmesi ya da `POST api/index/rebuild` kullanılır. Kurulum arka planda sürer; ilerleme `GET api/index/status` ile okunur.

### Veritabanı

- Şema `db/init/` altındaki SQL dosyalarıdır (`001-users`, `002-shared-views`, `003-users-email-admin`, `004-sessions`, `005-shared-view-sharing`). Sunucu **her açılışta** bunları ad sırasıyla çalıştırır (`db/schema.mjs`). Dosyalar tekrar çalıştırılabilecek biçimde yazılır (`IF NOT EXISTS`, `DO $$ … $$`). Böylece boş bir veritabanı da eski bir veritabanı da güncel şemaya gelir.
- Şemayı değiştirmek için yeni bir `db/init/00N-*.sql` dosyası ekleyin. Dosya, hem boş veritabanında hem de önceki her sürümün veritabanında ikinci kez çalıştığında hata vermemelidir.
- `docker compose` aynı klasörü konteynerin ilk açılışında (boş birim) `/docker-entrypoint-initdb.d` olarak da çalıştırır.
- Tablolar: `users`, `sessions`, `shared_views`, `shared_view_users` (görünümün paylaşıldığı kullanıcılar ve okunma zamanları), `shared_view_thumbs` (önizleme resimleri).

### Kullanıcılar ve yönetim

**Tarayıcıda** (`/admin`, yalnız yönetici): kullanıcı ekleme, etkinleştirme / devre dışı bırakma, ad, e-posta ve yönetici yetkisini değiştirme, şifre sıfırlama, açık oturumları görme ve kapatma, öznitelik dizininin durumu ve yeniden kurulması. Yeni ya da sıfırlanan şifre rastgele üretilir ve kullanıcıya e-postayla gider; e-posta gönderilemezse (SMTP yok ya da hata) şifre yöneticiye gösterilir.

**Konsolda** (`db/user.mjs`): ilk yönetici ve onarımlar için. Veritabanı bağlantısını `.env` dosyasından alır.

```bash
node db/user.mjs add <kullanıcı> [--name "Görünen ad"] [--email a@b.c] [--admin]   # şifreyi sorar
node db/user.mjs edit <kullanıcı> [--name "..."] [--email ...] [--admin yes|no]
node db/user.mjs passwd <kullanıcı>            # yeni şifre
node db/user.mjs enable|disable <kullanıcı>    # devre dışı kullanıcı giriş yapamaz
node db/user.mjs remove <kullanıcı>            # kullanıcıyı ve paylaştığı görünümleri siler
node db/user.mjs list
```

Kullanıcı adı 3–64 karakterdir (harf, rakam, `.`, `_`, `-`); şifre en az 6 karakterdir. Şifreler `scrypt` ile özetlenerek saklanır.

> **Yönetici şifresini unuttuysanız** sunucu klasöründe `node db/user.mjs passwd admin` çalıştırın. Komut şifreyi ekrana yazdırmadan sorar; sunucuyu yeniden başlatmak gerekmez.

### Oturum ve güvenlik

- **Oturum:** 12 saat geçerlidir ve kullanıldıkça uzar. Oturumlar `sessions` tablosunda tutulur, bu yüzden sunucunun yeniden başlaması kimsenin oturumunu kapatmaz. Çerez `HttpOnly` ve `SameSite=Lax`'tır, `x-forwarded-proto: https` geldiğinde `Secure` işaretini de alır. Sunucu birden çok süreçle çalışıyorsa başka bir süreçte kapatılan oturum en geç bir dakika içinde her yerde geçersiz olur.
- **Giriş denemesi sınırı:** aynı kullanıcı adı için ve aynı adresten 15 dakikada en çok 5 yanlış deneme. Aşılınca `429` ve `Retry-After` döner. Sayaçlar süreç belleğindedir.
- **İstemci adresi** `x-forwarded-for` başlığının **son** değerinden alınır. Sunucu yalnız güvenilen bir ters vekil sunucunun arkasında açılmalıdır; doğrudan erişilen bir sunucu bu başlığa güvenemez.
- **Dosya erişimi:** yalnız taranan model dosyaları opak kimlikle, görüntüleyici sayfası ve `viewer/lib/` dosyaları verilir. Kullanıcı klasörlerine (`public/`) Apache'nin dosya vermemesi için bir `.htaccess` (`Require all denied`) yazılır.
- **Önbellek:** her dosya `ETag`, `Last-Modified` ve `Cache-Control: private, no-cache` ile verilir; değişmeyen dosya `304` alır. Tek aralıklı `Range` istekleri (`206`) desteklenir; görüntüleyici yarıda kesilen indirmeyi kaldığı bayttan sürdürür.

### Yayına alma

**Docker imajı.** `Dockerfile` yalnız sunucuyu paketler; veritabanı ayrıdır.

```bash
docker build -t xkt-viewer .
docker run -d --name xkt-viewer -p 3002:3002 \
  -v /veri/models:/app/models \
  -e PGHOST=db.firma.local -e PGPORT=5432 -e PGDATABASE=httpdjcp1_xkt \
  -e PGUSER=httpdjcp1_xkt -e PGPASSWORD=... \
  xkt-viewer
```

Veritabanı yoksa site kurulum sihirbazını gösterir. Bunun yerine HTTP Basic koruması için `-e WEB_USER=ali -e PYIVIEWCAD_WEB_PASSWORD=...` verilir. Konteynerin içinden ana makinedeki geliştirme veritabanına bağlanmak için Docker Desktop'ta `PGHOST=host.docker.internal` kullanılabilir.

**Betikler.** `start.bat` (Windows) ve `start.sh` (Linux / macOS) sunucuyu `0.0.0.0` üzerinde başlatır. Okudukları değişkenler: `PORT` (3002), `MODELS` (`models`), `HOST` (yalnız `start.sh`), `WEB_USER` ve `PYIVIEWCAD_WEB_PASSWORD` (HTTP Basic).

**Barındırma panelleri** (Plesk, cPanel, iisnode, Passenger): panel uygulamayı `npm start` ile başlatır ve portu `PORT` değişkeniyle verir; iisnode adlandırılmış bir kanal verir, sunucu bunu da kabul eder. İlk kurulum `/install` sihirbazıyla yapılır.

**Ters vekil sunucu ve HTTPS.** Sunucu kendisi yalnız `http` dinler. Önüne TLS sonlandıran bir ters vekil sunucu (nginx, Apache, IIS) konmalıdır. Ters vekil sunucu şunları yapmalıdır:

- `x-forwarded-host` başlığını geçirmeli (ya da özgün `Host` başlığını korumalı). Eklenti manifestindeki ve şablonlardaki adresler bundan üretilir.
- `x-forwarded-proto` başlığını geçirmeli. `https` olduğunda oturum çerezi `Secure` olur.
- `x-forwarded-for` başlığına kendi değerini **sona** eklemeli ya da başlığı kendisi yazmalı.

Office Add-in yolu kullanılacaksa görüntüleyici alan adının **köküne** kurulmalıdır (`https://model.firma.com/`); alt yol (`https://firma.com/model/`) desteklenmez.

nginx için kısa bir örnek:

```nginx
location / {
    proxy_pass http://127.0.0.1:3002;
    proxy_set_header Host              $host;
    proxy_set_header X-Forwarded-Host  $host;
    proxy_set_header X-Forwarded-Proto $scheme;
    proxy_set_header X-Forwarded-For   $proxy_add_x_forwarded_for;
    client_max_body_size 64m;   # Excel'den eklenen tablolar en çok 64 MB
}
```

### API özeti

Veritabanlı kipte `/addin/`, `/login`, `/api/login` ve kurulum yolları dışındaki her yol oturum ister (`401 giriş gerekli`). "Yönetici" işaretli yollar veritabanlı kipte yalnız yönetici hesabına açıktır.

| Yöntem ve yol | İş |
|---|---|
| `GET /api/tree` | Model klasörünün ağacı (dosyalar opak kimliklerle) |
| `GET /api/xkt/<id>` | Model dosyası (`ETag`, `Range` destekli) |
| `POST /api/find` | Anahtar değerlerinin geçtiği model dosyalarını dizinden bulur (Excel eşleştirmesi) |
| `GET /api/index/values` | Dizindeki anahtar değerlerini arar (Öznitelik listesi → Dizin sekmesi) |
| `GET /api/index/status` | Dizin durumu: dosya sayısı, ilerleme, kurulum zamanı, okunamayan dosyalar (yönetici) |
| `POST /api/index/rebuild` | Dizini baştan kurar, hemen `202` döner (yönetici) |
| `GET`, `POST /api/settings` | `keyAttributes` ve `addin.store` (değiştirmek yönetici işidir) |
| `GET`, `POST /api/updates` | Excel'den eklenen tablolar (veritabanlı kipte kullanıcı başına) |
| `GET /api/template.xlsx?mode=catalog\|central\|sideload` | Excel şablonu (`Ayarlar` sayfalı) |
| `POST /api/login`, `POST /api/logout`, `GET /api/me`, `POST /api/account` | Giriş, çıkış, oturumdaki kullanıcı, hesap bilgileri |
| `POST /api/share`, `GET /api/share/<token>` | Görünümü kaydetme ve açma |
| `GET /api/views?scope=mine\|shared&q=&offset=&limit=` | Kayıtlı / paylaşılan görünümlerin listesi (sayfalı arama) |
| `PATCH`, `DELETE /api/views/<token>` | Görünümün adını, notunu, paylaşımını değiştirme; silme (yalnız sahibi) |
| `GET`, `PUT /api/views/<token>/thumb` | Önizleme resmi |
| `GET /api/views/unread`, `POST /api/views/read-all` | Açılmamış görünüm sayısı; hepsini okundu sayma |
| `GET /api/users/pick?q=` | Paylaşım için kullanıcı seçici |
| `GET`, `POST /api/admin/users`, `POST /api/admin/users/<id>`, `POST /api/admin/users/<id>/password` | Kullanıcı listesi, ekleme, değiştirme, şifre sıfırlama (yönetici) |
| `GET /api/admin/sessions`, `POST /api/admin/sessions/revoke` | Açık oturumlar ve kapatma (yönetici) |
| `POST /api/install/db`, `POST /api/install/mail`, `POST /api/install` | Kurulum sihirbazı (yalnız kurulum bekliyorken) |
| `GET /addin/...` | Eklenti manifesti, bölme sayfası, simgeler, `K-Tech_addons.zip`, `version.txt` (oturum istemez) |

Paylaşılan görünümlerin kuralları ve yanıt biçimleri için [docs/sunucu.md](docs/sunucu.md#3-kayıtlı-ve-paylaşılan-görünümler) belgesine bakın.

### Sunucu sorun giderme

| Belirti | Neden ve çözüm |
|---|---|
| `failed to connect to the docker API at npipe:////./pipe/dockerDesktopLinuxEngine` | Docker Desktop kapalı. Açın, sonra `docker compose up -d`. |
| `docker compose up` "set POSTGRES_PASSWORD in .env" diyor | `.env` dosyasında `POSTGRES_PASSWORD` yok. |
| Her istek `503 Veritabanına bağlanılamıyor: …` | Sunucu veritabanını kullanamıyor. Asıl neden konsolda `cannot use the database (…)` satırında yazar: veritabanı kapalı, `.env` değerleri yanlış ya da bir `db/init` dosyası hata veriyor. Sunucu her istekte yeniden dener; nedeni giderince yeniden başlatmak gerekmez. |
| Her sayfa kurulum sihirbazını gösteriyor | `.env` dosyasında `PG*` değerleri yok ve `--user` verilmedi ([Çalışma kipleri](#çalışma-kipleri)). |
| `the pg package is missing` | `server.mjs` yanında `npm install` çalıştırın. |
| `models folder not found` | `--models` yanlış bir klasörü gösteriyor. |
| `viewer page or xeokit-sdk missing` | `viewer/index.html` ya da `viewer/lib/xeokit/xeokit-sdk.min.es.js` eksik. |
| `Excel templates off (api/template.xlsx answers 503)` | `viewer/lib/xlsx-write.mjs` ya da `viewer/addin/` eksik. |
| Giriş `429 Çok fazla deneme` | 15 dakikada 5 yanlış deneme aşıldı; bekleyin ya da sunucuyu yeniden başlatın. |

---

## Excel eklentisi

### Ne yapar

Excel'de satır seçince sağdaki bölmede 3B görüntüleyici açılır. Seçili satırların bileşenleri modelde bulunur, gereken model dosyaları yüklenir ve bileşenler seçilir. Ters yönde, bölmedeki modelde bir bileşen seçilince Excel'de o bileşenin satırları seçilir.

Eşleştirme **anahtar öznitelikler** ile yapılır: veri sayfasındaki sütun başlıkları modeldeki öznitelik adlarıyla (`Pipeline Reference`, `Unique Spool`, `UID`, `Name` …), hücre değerleri de bu özniteliklerin değerleriyle karşılaştırılır. Anahtar listesi sunucudaki `keyAttributes` ayarıdır.

Ayrıca **Model verisi** grubu toplu işler yapar: satırları `Color` hücrelerinin rengine göre modelde renklendirir, modeldeki öznitelik değerlerini Excel'e yazar, modelde karşılığı olmayan satırları raporlar.

### Dağıtım yolları

| | **XLL eklentisi** (önerilen) | **Office Add-in** (manifest) |
|---|---|---|
| Dosyalar | `addin-xll/` → `K-Tech_addons.zip` | `viewer/addin/manifest.xml`, `taskpane.*` |
| Kurulum | Kullanıcı ZIP'i açıp `kur.bat` çalıştırır; yönetici hakkı gerekmez | Microsoft 365 yönetim merkezi, ağ paylaşımı kataloğu ya da yan yükleme |
| Excel | Windows masaüstü Excel 2016+ / Microsoft 365, 32 ve 64 bit | Office Add-in altyapısını destekleyen Excel |
| Sunucu adresi | `http://` ya da `https://` (kurum içi `http` olur) | Yalnız `https://` (`localhost` dışında) |
| Şerit | **Model** sekmesi: bölme, sunucu adresi, Model verisi grubu, sürüm | **Giriş** sekmesinde **Modelde göster** |
| Model verisi işleri | Var | Yok (yalnız iki yönlü seçim) |
| Güncelleme | Görüntüleyicideki **Güncelle** düğmesi | Manifest yeniden yüklenir |

### XLL eklentisi: kurulum

**Gereksinimler**

- Windows'ta masaüstü Excel 2016 ve sonrası ya da Microsoft 365, 32 veya 64 bit. Mac, web, mobil Excel ve WPS Office desteklenmez.
- [Microsoft Edge WebView2 Runtime](https://go.microsoft.com/fwlink/p/?LinkId=2124703) (Windows 11'de hazır gelir).
- Yönetici hakkı gerekmez: kurulum yalnız kullanıcının klasörüne ve `HKCU` kayıt defteri dalına yazar.

**Adımlar**

1. **Paketi indirin:** `https://<sunucu>/addin/K-Tech_addons.zip`. Aynı dosya görüntüleyicide **Excel'den öznitelik ekle** diyaloğundaki **Excel eklentisini indir (ZIP)** bağlantısıyla da iner. İndirme oturum istemez.
2. **Excel'i kapatın.** `kur.bat` Excel açıkken hiçbir şeyi değiştirmeden durur (`HATA: Excel açık.`).
3. **(Önerilir)** ZIP'e sağ tıklayın → **Özellikler** → **Engellemeyi kaldır** → **Tamam**.
4. **ZIP'in tamamını bir klasöre açın.** İçinde iki XLL (`K-Tech_addons-AddIn-packed.xll`, `K-Tech_addons-AddIn64-packed.xll`), `x86\` ve `x64\WebView2Loader.dll`, `kur.bat`, `kaldir.bat`, `guncelle.ps1` ve `OKUBENI.txt` vardır.
5. **`kur.bat`'ı çalıştırın.** Sunucu adresini de vermek için komut isteminden:

   ```bat
   kur.bat https://model.firma.com
   ```

6. **Excel'i açın.** Şeritte **Model** sekmesi görünür.

**`kur.bat` ne yapar:**

- Dosyaları `%LOCALAPPDATA%\K-Tech_addons` klasörüne kopyalar.
- Office'in bit sayısına uyan XLL'i Excel'in eklenti listesine ekler (`HKCU\Software\Microsoft\Office\16.0\Excel\Options`, ilk boş `OPEN…` değeri). Zaten kayıtlıysa ikinci bir kayıt açmaz.
- Adres verildiyse `HKCU\Software\K-Tech_addons\ServerUrl` altına saklar.
- Eski sürümün (`XktExcelAddin`) kurulumunu, ayarlarını ve oturumunu yeni adlara taşır.
- WebView2 yoksa ya da dosyalar "internetten indirildi" olarak işaretliyse bunu yalnız bildirir.

**Hiçbir güvenlik ayarını değiştirmez:** dosya engelini kaldırmaz, Güven Merkezi'ne ve Güvenilen Konumlar'a dokunmaz.

### XLL eklentisi: kullanım

- **Bölmeyi açmak:** **Model** → **Modelde göster**. Aynı düğme bölmeyi gizler ve yeniden gösterir.
- **Sunucu adresi** şu sırayla aranır: dosyadaki `Ayarlar` sayfasının `Sunucu` satırı, sonra kayıtlı adres. İkisi de yoksa adres sorulur. Değiştirmek için **Model** → **Sunucu adresi…**.
- **Kendiliğinden açılma:** `Ayarlar` sayfası olan ve geçerli adres taşıyan bir dosya açılınca bölme oturum başına, dosya başına bir kez kendiliğinden açılır.
- **Giriş:** veritabanlı sunucuda bölmede giriş sayfası açılır. Oturum `%LOCALAPPDATA%\K-Tech_addons\WebView2` içinde saklanır; Excel yeniden açılınca tekrar giriş gerekmez (oturum süresi dolana kadar).
- **Excel'den modele:** veri sayfasında hücre ya da satır seçin. Yalnız seçili hücrelerin sütunları anahtar sayılır; tam satır seçilirse satırdaki bütün anahtar sütunlar birlikte aranır. Ctrl ile seçilen bütün alanlar sayılır. Gizli satırlar (süzgeçle ya da elle gizlenmiş) gönderilmez. Tam sütun seçimi gönderilmez. Modelin geri kalanı saydamlaşır, kamera seçime gider.
- **Modelden Excel'e:** bölmede bir bileşene tıklayın; veri sayfasında eşleşen satırlar seçilir. Ters yönde değer, bileşenin hangi özniteliğinde olursa olsun aranır; üç karakterden kısa değerler aranmaz.
- **Büyük yüklemeler önce sorulur** (20'den fazla dosya ya da 50 MB üstü) ve yükleme **İptal** ile durdurulabilir.

### Model verisi grubu

Hepsi **veri sayfası** üzerinde çalışır: `Ayarlar` sayfasının `Sayfa` satırında adı geçen sayfa, yoksa etkin sayfa.

| Düğme | İş |
|---|---|
| **Seçilenleri renklendir** | Seçili satırların bileşenlerini, her satırın `Color` (ya da `Renk`) hücresinin ekranda görünen dolgu rengine boyar. Ölçüt seçili anahtar sütun(lar)dır. Eşleşmeyen bileşenler saydamlaşır; görüntüleyicide renk, açıklama ve sayıları gösteren bir **Renkler** kutusu çıkar. |
| **Tümünü renklendir** | Aynısını sayfanın bütün görünen satırları için yapar; seçili sütun yalnız ölçütü belirler. |
| **Renkleri kaldır** | Modelin kendi renklerine döner. |
| **Modelden getir** | Seçili satırlara eşleşen bileşenlerdeki öznitelikleri listeler; seçilenleri **Toplam** (sayıları toplar, birimleri atar) ya da **Liste** (farklı değerleri `; ` ile birleştirir) olarak aynı adlı sütuna yazar, sütun yoksa ekler. Yazmadan önce kaç hücrenin üzerine yazılacağını sorar. **Ctrl+Z ile geri alınamaz**; formüllü hücrelere yazmaz. |
| **Eşleşmeyenleri bul** | Model yüklemeden, bütün satırları sunucunun öznitelik dizininde arar; bulunamayanları **Eşleşmeyenler** sayfasına satır bağlantılarıyla yazar. |
| **Seçimi temizle** | Görüntüleyicideki seçimi kaldırır. |
| **Anahtar sütunlar** | Anahtar listesini ve veri sayfasında hangi sütunların bir anahtar adı taşıdığını gösterir. Eşleşme olmuyorsa ilk bakılacak yer. |

Renklendirme ve Modelden getir **tam eşleşme** kullanır: bir satır, gönderilen anahtar değerlerinin hepsini taşıyan bileşenlerle eşleşir. Gizli satırlar (süzgeçle ya da elle gizlenmiş) seçim gönderme, renklendirme ve Modelden getir işlerinde kullanılmaz; Eşleşmeyenleri bul ise sayfanın bütün satırlarına bakar.

### Eşleştirme kuralları ve sınırlar

- **Başlık satırı**, sayfanın dolu alanının ilk satırıdır.
- **Başlıklar ve değerler** büyük/küçük harf, boşluk ve noktalama gözetilmeden karşılaştırılır: `Pipeline Reference`, `PIPELINE-REFERENCE` ve `pipelinereference` aynıdır.
- `Ayarlar` sayfasındaki seçimler hiçbir zaman gönderilmez.

| Sınır | Değer |
|---|---|
| Excel'den modele bir seçimde gönderilen satır | 500 (fazlasında `İlk 500 satır gösteriliyor.`) |
| Modelden Excel'e seçimin çalıştığı sayfa boyu | 50.000 satır |
| Renklendirme / Modelden getir bir seferde gönderilen satır | 50.000 (sayfa daha büyük olabilir; yalnız seçili satırlar ve gereken sütunlar okunur) |
| Eşleşmeyenleri bul'un çalıştığı sayfa boyu | 50.000 satır |
| Onay istenmeden yüklenen dosya | 20 dosya ve toplam 50 MB |

### Güncelleme ve kaldırma

**Güncelleme (1.2.0 ve sonrası):** sunucudaki paket daha yeniyse görüntüleyicinin üstünde `Eklentinin yeni sürümü var: …` şeridi çıkar.

1. **Güncelle**'ye basın. Paket yalnız bölmenin bağlı olduğu sunucudan indirilir, denetlenir ve `%LOCALAPPDATA%\K-Tech_addons-update\<sürüm>\` klasörüne açılır.
2. Excel'i bütün pencereleriyle kapatın. Arka planda bekleyen `guncelle.ps1` `K-Tech_addons <sürüm> kurulsun mu?` diye sorar; **Evet** derseniz paketteki `kur.bat` çalışır.
3. Excel'i açın; **Model → Sürüm** yeni sürümü gösterir.

Kurulum yalnız Excel kapandıktan sonra ve yalnız **Evet** yanıtıyla yapılır. Günlük: `%LOCALAPPDATA%\K-Tech_addons-update\guncelle.log`. 1.1.0 ve öncesinden 1.2.0'a geçiş bir kez elle (`kur.bat`) yapılır. HTTP Basic korumalı sunucuda **Güncelle** çalışmaz (`401`); paketi **İndir** ile alıp elle kurun.

**Kaldırma:** Excel'i kapatın ve `%LOCALAPPDATA%\K-Tech_addons\kaldir.bat` çalıştırın. Eklenti listesindeki kaydı siler (sonraki kayıtları kaydırır) ve kurulum klasörünü siler. Sunucu adresi (`HKCU\Software\K-Tech_addons`) ve güncelleme klasörü kalır.

### Office Add-in (manifest) yolu

- **HTTPS zorunludur** (tek istisna geliştirmede `localhost`). Sunucunun önünde TLS sonlandıran bir ters vekil sunucu olmalı ve görüntüleyici alan adının köküne kurulmalıdır ([Yayına alma](#yayına-alma)).
- **Manifest adresi:** `https://<sunucu>/addin/manifest.xml`. Manifest her istekte, isteğin geldiği sunucu adıyla üretilir; elle düzenleme gerekmez.
- **Dağıtım:**
  - **Merkezi** (önerilen): Microsoft 365 yönetim merkezi → **Ayarlar → Tümleşik uygulamalar → Özel uygulama yükle** → Office Add-in → manifest bağlantısı. Microsoft 365 Business / Enterprise ve Exchange Online gerekir.
  - **Ağ paylaşımı kataloğu:** manifesti bir paylaşıma kopyalayın, her kullanıcının Excel'inde **Güven Merkezi → Güvenilen Eklenti Katalogları**'na ekleyin, sunucuda `addin.store` ayarına aynı UNC yolunu yazın.
  - **Yan yükleme:** tek bilgisayarda geliştirme için yerel klasör kataloğu.
- `--user` / `--password` (HTTP Basic) koruması `/addin/` dosyalarını da kapattığı için bu yolda kullanılmaz; veritabanlı giriş kullanın.

### Şablonlar ve `Ayarlar` sayfası

Görüntüleyiciden üç şablon indirilir (**Excel'den öznitelik ekle** diyaloğu): **Şablon (katalog)**, **Şablon (merkezi)** ve **Şablon (yan yükleme)**. Hepsinde **Veri** sayfasının ilk satırı sunucudaki anahtar listesidir. Sağ tık → **Excel'e aktar (.xlsx)...** diyaloğunda **Eklenti:** seçimiyle dışa aktarılan dosyalar da `Ayarlar` sayfası taşır. XLL eklentisi için **yan yükleme** yeterlidir.

| Hücre | Değer |
|---|---|
| A1 / B1 | `Sunucu` / sunucu adresi, ör. `https://model.firma.com` |
| A2 / B2 | `Sayfa` / veri sayfasının adı, ör. `Veri`; boşsa açık olan sayfa |

`Sayfa` yazılıysa bölme iki yönde de yalnız o sayfayla çalışır. Doğrudan adresler: `/api/template.xlsx?mode=catalog`, `…?mode=central`, `…?mode=sideload`.

### Eklenti sorun giderme

<details>
<summary>Sık karşılaşılan durumlar</summary>

| Belirti | Çözüm |
|---|---|
| `kur.bat`: `Dosyalar internetten indirilmiş olarak işaretli` | `%LOCALAPPDATA%\K-Tech_addons` içindeki iki XLL için **Özellikler → Engellemeyi kaldır**; ya da ZIP'in engelini kaldırıp yeniden kurun. |
| Açılışta "Kullanılabilir dijital imza yok" bildirimi | Paket imzasız. **Bu eklentiyi yalnızca bu oturum için etkinleştir** deyin; kalıcı çözüm için kurulum klasörünü Güvenilen Konum yapın ya da paketi imzalayın ([Eklentiyi derlemek](#eklentiyi-derlemek)). |
| **Model** sekmesi yok | **Dosya → Seçenekler → Eklentiler → Excel Eklentileri**'nde **XKT Model Görüntüleyici** işaretli mi? **Devre Dışı Öğeler**'de mi? `%LOCALAPPDATA%\K-Tech_addons\log.txt` içinde `AutoOpen` satırı var mı? |
| `WebView2 başlatılamadı` | WebView2 Runtime'ı kurun ya da onarın. |
| `Sayfa yüklenemedi` | Sunucu adresini denetleyin; adresi tarayıcıda açıp uyarısız geldiğini görün. Sunucu geri gelince **Yeniden bağlan**. |
| `Başlıklar anahtar listesiyle eşleşmiyor: …` | Hiçbir başlık bir anahtar adı taşımıyor. Başlığı düzeltin ya da adı `keyAttributes` listesine ekleyin. |
| `Eşleşen bileşen yok.` | Değer modelde yok, öznitelik anahtar listesinde değil ya da dizin eski. Yönetici dizini yeniden kursun. |
| `Satırlar aranamadı: sunucuya ulaşılamadı.` | Oturum süresi doldu ya da sunucu kapalı. Bölmede yeniden giriş yapın. |
| 64 bit Excel'de yanlış dosya kayıtlı (MSI Office) | `kaldir.bat`, sonra `set XKT_PLATFORM=x64` ve `kur.bat <adres>`. |
| Office Add-in yüklenmiyor | Sertifika geçerli mi? Manifestteki adresler kullanıcıların açtığı `https://` adresi mi (`x-forwarded-host`)? `Ayarlar` sayfasındaki `Sunucu` adresi manifestin adresiyle aynı mı? |

</details>

### Eklentiyi derlemek

- **Araçlar:** Visual Studio Build Tools (MSBuild) ve nuget.org erişimi; .NET SDK gerekmez. Proje .NET Framework 4.8 hedefler; Excel-DNA, WebView2 ve Excel Interop paketleri derlemede geri yüklenir.
- **Derleme:** `addin-xll\build.bat` (her klasörden çağrılabilir). Derlemeden sonra `BridgeTests` çalışır; test başarısızsa paket yazılmaz.
- **Çıktı:** `addin-xll\dist\` ve bunun ZIP'i `viewer\addin\dist\K-Tech_addons.zip`, yanında `viewer\addin\dist\version.txt`. ZIP depoya girer ve sunucu onu `/addin/K-Tech_addons.zip` adresinden verir. **C# kodu, `kur.bat`, `kaldir.bat`, `guncelle.ps1` ya da `OKUBENI.txt` her değiştiğinde `build.bat` çalıştırılmalıdır**; yoksa kullanıcılar eski paketi indirir.
- **İmzalama (isteğe bağlı):** `KTECH_SIGN_PFX` (ve gerekirse `KTECH_SIGN_PFX_PASSWORD`) ya da `KTECH_SIGN_SHA1` verilirse `build.bat` iki XLL'i `signtool` ile SHA-256 ve zaman damgasıyla imzalar (`KTECH_SIGN_TIMESTAMP`, varsayılan `http://timestamp.digicert.com`).
- **Betik testleri** (kayıt defterine ve dosyalara yazmadan):

  ```bat
  powershell -NoProfile -ExecutionPolicy Bypass -File addin-xll\tests\scripts.test.ps1
  ```

- **Kayıt defteri:** `HKCU\Software\K-Tech_addons` → `ServerUrl`, `AutoShow` (`1` ise bölme Excel açılınca açılır). **Günlük:** `%LOCALAPPDATA%\K-Tech_addons\log.txt`.

---

## Testler

```bash
npm test                 # node --test: sunucu, paylaşım, dizin, eklenti mantığı, xlsx yazımı
```

- `test/server.test.mjs` sunucuyu alt süreç olarak, geçici bir klasörde, kendi `.env` dosyası ve rastgele bir portla başlatır; geliştiricinin `.env` dosyasına ve `models/` klasörüne dokunmaz.
- Veritabanı testleri `XKT_TEST_PGHOST`, `XKT_TEST_PGPORT`, `XKT_TEST_PGUSER`, `XKT_TEST_PGPASSWORD` ile ayarlanır. Varsayılanlar `127.0.0.1`, `5433`, `httpdjcp1_xkt`; parola verilmezse `.env` içindeki `POSTGRES_PASSWORD` okunur. Veritabanına bağlanılamazsa bu testler atlanır, bu yüzden tam bir çalıştırma için önce `docker compose up -d`.
- Eklentinin C# testleri `build.bat` içinde, betik testleri `addin-xll\tests\scripts.test.ps1` ile çalışır ([Eklentiyi derlemek](#eklentiyi-derlemek)).
- Gerçek Excel'de elle denetim listesi: [`docs/superpowers/plans/2026-11-15-excel-elle-denetim.md`](docs/superpowers/plans/2026-11-15-excel-elle-denetim.md).

## Sürüm çıkarma

Sunucu ve eklenti aynı sürüm numarasını taşır.

1. `addin-xll\Properties\AssemblyInfo.cs` içinde `AssemblyVersion` ve `AssemblyFileVersion` değerlerini artırın (eklentinin sürümünün tek kaynağı).
2. `package.json` içinde `version` değerini aynı yapın ve `npm install` ile `package-lock.json` dosyasını güncelleyin.
3. `addin-xll\build.bat` çalıştırın. Testler geçerse `viewer\addin\dist\K-Tech_addons.zip` ve `viewer\addin\dist\version.txt` yeniden yazılır.
4. `npm test` çalıştırın, değişen dosyaları birlikte commit'leyin.
5. Sunucuyu güncelleyin. Kullanıcıların görüntüleyicisinde güncelleme şeridi çıkar.

## Ayrıntılı belgeler

- [`docs/sunucu.md`](docs/sunucu.md): önbellek ve aralık istekleri, öznitelik dizini, kayıtlı ve paylaşılan görünümler, oturum yönetimi, giriş sınırı, görüntüleyici kısayolları ve öznitelik paneli.
- [`docs/excel-eklentisi.md`](docs/excel-eklentisi.md): Excel eklentisinin bütün kuralları, iletileri, güncelleme ayrıntıları ve sorun giderme.
- [`addin-xll/OKUBENI.txt`](addin-xll/OKUBENI.txt): eklenti paketiyle kullanıcıya giden kısa kurulum notu.
- `docs/superpowers/`: özelliklerin tasarım belgeleri ve uygulama planları.

## Lisans

Bu uygulama (sunucu, görüntüleyici ve Excel eklentisi) **GNU Affero General Public License v3.0** (AGPL-3.0) ile lisanslanmıştır; metni [LICENSE](LICENSE) dosyasındadır.

- Görüntüleyici, AGPL-3.0 lisanslı [xeokit SDK](https://github.com/xeokit/xeokit-sdk)'yı (© Creoox AG) kullanır ve `viewer/lib/xeokit/` altında taşır. Kapalı kaynak kullanım için xeokit'in [ticari lisansı](https://xeokit.io/#pricing) gerekir.
- AGPL-3.0'a göre bu uygulamayı değiştirip bir ağ hizmeti olarak sunan kişi, kullanıcılarına değiştirilmiş kaynak kodu da sunmalıdır. Bu sürümün kaynak kodu: https://github.com/kabayel/xeokit-sdk/tree/k-tech-viewer
- npm paketleri (`pg`, `nodemailer`), Excel-DNA ve Microsoft WebView2 kendi lisanslarıyla gelir.
