# SamityX Pro — ডেভেলপার সেটআপ গাইড

GeckoX Technology · সংস্করণ ০.১.০

লাইসেন্স সার্ভার (`https://license.geckox.net`) আগে থেকেই চালু আছে এবং SAMITIPRO প্রোডাক্ট সেখানে নিবন্ধিত। তাই এখানে শুধু নিজের কম্পিউটারে প্রজেক্ট চালু করা, বিল্ড করা ও রিলিজ দেওয়ার ধাপ আছে।

## ১. যা লাগবে

| জিনিস | বিস্তারিত |
|---|---|
| Windows | 10 বা 11 |
| Excel | 2016 বা নতুন (64-bit Microsoft 365-এ পরীক্ষিত) |
| PowerShell | Windows-এর সাথেই থাকে |
| Python 3 | python.org থেকে ইনস্টল করুন, **"Add python.exe to PATH"** টিক দিন। না থাকলেও বিল্ড হবে, তবে lint/test বাদ যাবে |
| VBA অনুমতি | Excel › File › Options › Trust Center › Trust Center Settings › Macro Settings › **Trust access to the VBA project object model** টিক দিন (বিল্ড স্ক্রিপ্ট নিজেও সাময়িক চালু করে, শেষে আগের অবস্থায় ফেরায়) |

## ২. প্রজেক্ট রাখা

1. `GeckoX-ExcelKit.zip` আনজিপ করুন, যেমন `Documents\GeckoX\GeckoX-ExcelKit`।
2. ফোল্ডারের গঠন:

```
GeckoX-ExcelKit/
  core/                 সব প্রোডাক্টের সাধারণ অংশ (লাইসেন্স, লগইন, রিপোর্ট, ব্যাকআপ…)
  products/SamityXPro/   শুধু সমিতির নিজস্ব অংশ
    product.json        নাম, কোড SAMITIPRO, কী-প্রিফিক্স SMT, ভার্সন, সার্ভার ঠিকানা
    defs.py  lang.py  ribbon.xml  vba/  forms/  tests/  docs/
    _gen/               স্বয়ংক্রিয় তৈরি — হাতে বদলাবেন না
  build/                Build-Workbook.ps1, Build_*.bat, trusted_keys.txt
  tools/kit.py          gen / lint / test / all / new
  dist/                 তৈরি হওয়া .xlsm ফাইল এখানে আসে
```

3. `core/` বদলালে পরের বিল্ডে সব প্রোডাক্টে সেই বদল যায়। প্রোডাক্টের কাজ শুধু `products/SamityXPro/`-এ করুন।

## ৩. সার্ভার ও কী — শুধু মিলিয়ে নিন

- `products/SamityXPro/product.json`-এ `serverUrl` = `https://license.geckox.net`, `code` = `SAMITIPRO`, `keyPrefix` = `SMT` আছে কি না দেখুন। ড্যাশবোর্ডের প্রোডাক্টের সাথে এগুলো হুবহু মিলতে হবে।
- `build/trusted_keys.txt`-এ সার্ভারের **পাবলিক** সাইনিং কী থাকে (`kid:key` আকারে)। এখানে কোনো গোপন কী নেই। সার্ভার নতুন সাইনিং কী চালু করলে নতুন লাইনটি যোগ করুন; পুরনো লাইন সব টোকেন নতুন না হওয়া পর্যন্ত রেখে দিন।
- সার্ভারই একমাত্র লাইসেন্স কর্তৃপক্ষ। ওয়ার্কবুকে কোনো মাস্টার পাসওয়ার্ড, হার্ড-কোডেড কী বা অফলাইন অ্যাক্টিভেশন ফাইল নেই — যোগ করবেন না।

## ৪. প্রতিদিনের কাজ

```
python tools\kit.py all SamityXPro
```
শেষে `LINT PASSED` ও সব টেস্ট passed দেখাতে হবে। তারপর কিট ফোল্ডারের ফাইলগুলোতে ডাবল-ক্লিক করুন:

| ফাইল | যা তৈরি হয় |
|---|---|
| `Dev_Build_SamityXPro.bat` | `SamityXPro\Dev\SamityX Pro_v<ver>_dev.xlsm` — VBA টেস্টসহ। শেষে `TESTS … passed, 0 failed` দেখাবে; ফলাফল `SamityXPro\Dev\SamityX Pro_test-results.txt`-এ |
| `Demo_Build_SamityXPro.bat` | নমুনা ডেটাসহ ডেমো কপি |
| `Release_Build_SamityXPro.bat` | গ্রাহকের ফাইল + ডেমো কপি (সার্ভার ঠিকানা ও কী জিজ্ঞেস করবে; Enter চাপলে `product.json` ও `trusted_keys.txt` ব্যবহার হয়) |

বিল্ডের সময় Excel নিজে খুলবে ও বন্ধ হবে — মাঝে Excel-এ হাত দেবেন না। বিল্ড শেষে কালো উইন্ডোটি বন্ধ করুন।

## ৫. ডেভ ফাইল পরীক্ষা করা

1. `SamityXPro\Dev\SamityX Pro_v<ver>_dev.xlsm` খুলুন। প্রথমবার **অ্যাকাউন্ট তৈরি করুন** বক্স আসবে (কোনো ডিফল্ট admin/admin নেই) — নিজের ব্যবহারকারীর নাম ও পাসওয়ার্ড দিয়ে অ্যাকাউন্ট তৈরি করুন। এই কম্পিউটারে লগইন মনে থাকে; নতুন বিল্ড ফাইলে আবার সাইন-আপ লাগবে।
2. ড্যাশবোর্ড (Admin › Licenses) থেকে নিজের জন্য একটি SAMITIPRO **ট্রায়াল** লাইসেন্স ইস্যু করুন, তারপর ফাইলের **লাইসেন্স** পর্দায় কী দিয়ে **সক্রিয় করুন**। ট্রায়ালে কয়েক ঘণ্টা পরপর ইন্টারনেটে যাচাই লাগে, না হলে ফাইল শুধু-দেখা মোডে যায়।
3. বড় ডেটায় গতি দেখতে VBA এডিটরের (Alt+F11) Immediate উইন্ডোতে `?Perf_Run` চালান; ফলাফল ফাইলের পাশে `perf_run.txt`-এ লেখা হয়। এটি পরীক্ষার ডেটা যোগ করে — ফাইলটি **সংরক্ষণ না করে** বন্ধ করুন।
4. লাইসেন্সের সময়-সংক্রান্ত আচরণ দেখতে Immediate-এ `GxTestClockAhead 2` (ঘড়ি ২ দিন সামনে ধরা হয়; শুধু সামনে যায়, লাইসেন্সকে কেবল কড়া করে)। ফাইল বন্ধ করলে আবার স্বাভাবিক।
5. ম্যানুয়াল চেকলিস্ট: `products/SamityXPro/docs/Test_Checklist.md`।

## ৬. রিলিজ দেওয়া

1. `product.json`-এ `version` বাড়ান (ডেটার গঠন বদলালে `schemaVersion`-ও), `CHANGELOG.md` লিখুন।
2. `python tools\kit.py all SamityXPro` → `Dev_Build_SamityXPro.bat` (সব টেস্ট পাস) → `Release_Build_SamityXPro.bat`।
3. **প্রতিটি রিলিজ ফাইলের VBA প্রজেক্ট লক করুন:** ফাইল খুলুন › Alt+F11 › Tools › VBAProject Properties › Protection › **Lock project for viewing** টিক + পাসওয়ার্ড › সংরক্ষণ করে বন্ধ করুন। (Excel এটি স্বয়ংক্রিয়ভাবে করার সুযোগ দেয় না।)
4. ড্যাশবোর্ডে প্রোডাক্টের **Current version** নতুন সংখ্যায় দিন।
5. গ্রাহককে দিন: রিলিজ `.xlsm` + `User_Guide_bn.md` (বা তার PDF)। পুরনো গ্রাহক নতুন ফাইল খুলে **সিস্টেম › রিস্টোর/আপগ্রেড** দিয়ে পুরনো ফাইলের ডেটা আনবেন।

## ৭. নতুন প্রোডাক্ট শুরু করা (একই কিট দিয়ে)

```
python tools\kit.py new FactoryOT FACTORYOT FOT "Factory Overtime Manager"
```
1. ড্যাশবোর্ডে (Admin › Products › Register product) একই কোড ও কী-প্রিফিক্স দিয়ে প্রোডাক্ট নিবন্ধন করুন, Kind = Device (API v1)। ফর্মের ঘরগুলোর জন্য `products/SamityXPro/docs/GeckoX_Register_Product.md` দেখুন।
2. `defs.py` (টেবিল), `lang.py` (লেখা), `ribbon.xml` (বোতাম), `vba/modApp.bas` (হুক) বদলান।
3. `python tools\kit.py all FactoryOT`, তারপর `build\Build_Dev.bat FactoryOT`।

## ৮. কোড লেখার নিয়ম (lint যা পরীক্ষা করে)

- VBA ফাইল শুধু ASCII, `Option Explicit` বাধ্যতামূলক। ব্যবহারকারী যা দেখেন সব লেখা `lang.py` থেকে `T()` / `TF()` দিয়ে — বাংলা ও ইংরেজি দুটোই দিতে হবে।
- কোনো রেকর্ড মোছা হয় না: `IsVoid` চিহ্ন ও উল্টো ভাউচার।
- লাইসেন্সের কোনো অবস্থায় গ্রাহকের ডেটা মুছবেন বা লুকাবেন না।
- সদস্য নন এমন কারও কাছ থেকে জমা নেওয়ার বা জনসাধারণের ব্যাংকিংয়ের মতো কোনো ফিচার যোগ করবেন না।
- API-র কোনো ঘরের নাম অনুমান করবেন না; সন্দেহ হলে `GET /api/v1/health` বা সার্ভারের সোর্স দেখুন।
- হুক ও কোর API-র তালিকা: `docs/CONTRACT.md`।

## ৯. সমস্যা হলে

| দেখা যাচ্ছে | করণীয় |
|---|---|
| `Programmatic access to Visual Basic Project is not trusted` | ১ নম্বর অংশের VBA অনুমতি টিক দিন |
| `Fix the lint/test errors above first` | বার্তায় দেখানো ফাইল ও লাইন ঠিক করে আবার চালান |
| বিল্ডের মাঝে VBA এডিটর খুলে গেল | কম্পাইল ত্রুটি — হলুদ লাইনটি ঠিক করুন, এডিটর বন্ধ করে আবার বিল্ড দিন |
| `Python 3 is needed` | Python ইনস্টল করে PATH-এ যোগ করুন |
| সক্রিয় করতে গেলে `PRODUCT_INVALID` | ড্যাশবোর্ডে প্রোডাক্ট কোড ও `product.json` মিলছে না |
| `SIGNATURE_INVALID` / `badtoken` | `trusted_keys.txt`-এর কী সার্ভারের বর্তমান সাইনিং কীর সাথে মিলিয়ে দেখুন |
