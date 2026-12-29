<div dir="rtl">

# فحص جهاز Mr Network — MrNetwork-DeviceCheck

**أداة ويندوز عربية بتفحص عتاد الجهاز وتطلّع تقرير جاهز للعميل، بحكم واحد واضح: «الجهاز ده ينفع نركّب عليه أدوات الاستوديو؟»**

سكربت PowerShell واحد. مفيش تثبيت، مفيش إنترنت، مفيش صلاحيات أدمن، ومفيش أي تعديل بيتعمل في الجهاز — قراءة بس.

![أعلى تقرير الفحص](screenshots/report-top.png)

---

## ليه الأداة دي موجودة

قبل ما تركّب أدوات على جهاز عميل، أول سؤال هو: الجهاز ده يستحمل؟ رام كفاية؟ القرص SSD ولا HDD؟ صحة القرص سليمة؟ الدرايفرات متسطبة؟

الأداة بتقرا كل ده من ويندوز نفسه في فحص واحد، وبتطلع تقرير عربي مرتّب تقدر تسلّمه للعميل زي ما هو: حكم واحد، درجة من 100، وقائمة إصلاح مرتّبة بالأهم — مش أرقام خام لازم حد يفسّرها.

---

## بيقرا إيه

| القسم | اللي بيتقرا | ليه مهم |
| --- | --- | --- |
| النظام | نسخة ويندوز وبنائها، المعمارية (64/32)، مدة التشغيل، الشركة والموديل، البايو | أدوات الاستوديو محتاجة ويندوز 10 (بناء 19041+) أو 11 بنسخة 64-بت |
| المعالج | الاسم، الأنوية، المسارات، التردد | أقل من 4 أنوية بيخلي الأدوات بطيئة |
| الرام | الإجمالي، عدد الشرائح، السلوتس الفاضية، الجيل (DDR3/4/5)، السرعة الشغالة مقابل المسجّلة، أقصى دعم للوحة | أهم بند في الحكم، والسلوت الفاضي بيحدد سهولة الترقية |
| التخزين | نوع كل قرص (SSD / NVMe / HDD)، السعة، صحة SMART، ساعات التشغيل، الحرارة، نسبة التآكل | أدوات الموديلات على HDD بتعلّ. وصحة القرص بتحدد خطر فقدان بيانات |
| الأقراص المنطقية | كل درايف، إجماليه، الفاضي، ونسبة الفاضي بشريط | المساحة الفاضية على C: هي أول حاجة بتقف في التركيب |
| الشاشة | كارت الشاشة، الدقة، التحديث الشغال مقابل أقصى تحديث، إصدار الدرايفر | تحديث أقل من 60 هرتز بيقفّل الكارت على أداء أقل |
| الشبكة | كروت الشبكة، النوع (سلكي/واي فاي)، الحالة، سرعة الوصلة، الماك | الأدوات بتشتغل أوفلاين، بس التحديثات محتاجة وصلة معقولة |
| الدرايفرات | كل جهاز ويندوز مش قادر يشغّله، مع كود المشكلة ومعناها بالعربي | درايفر مكسور معناه الجهاز محتاج تسطيب قبل التركيب |
| المنافذ | إصدارات USB المتاحة، عدد الأجهزة الموصولة وأسماءها، منافذ COM | بيوريك الجهاز ده بيوصّل إيه فعلًا |

---

## المتطلبات

- **ويندوز 10 أو 11** بنسخة 64-بت.
- **PowerShell 5.1 أو أحدث** — بييجي مع ويندوز 10/11، مش محتاج تثبيت.
- **مفيش إنترنت، مفيش صلاحيات أدمن، مفيش تثبيت.** الأداة قراءة فقط.

---

## التشغيل في خطوتين

1. نزّل الفولدر (أو الـzip من صفحة الإصدارات) وفك ضغطه في أي مكان.
2. دوس **دبل كليك** على `RUN-DeviceCheck.cmd`.

التقرير بيفتح لوحده في المتصفح، ونسخة منه بتتحفظ على سطح المكتب باسم `MrNetwork-DeviceCheck-التاريخ.html`.

### تشغيل من PowerShell

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\MrNetwork-DeviceCheck.ps1
```

| الخيار | بيعمل إيه |
| --- | --- |
| `-Sample` | تقرير ببيانات **نموذج** معلَّمة بوضوح — للشكل بس، مش قراءة حقيقية |
| `-OutDir "D:\تقارير"` | يحفظ التقرير في مكان تاني |
| `-NoOpen` | ميفتحش المتصفح بعد ما يخلص |

---

## شكل التقرير

![تقرير الفحص كامل](screenshots/report-full.png)

التقرير ملف HTML **واحد** مستقل: الخط والألوان جواه، فيتفتح بنفس الشكل على أي جهاز ومن غير إنترنت، وينفع يتبعت للعميل كملف أو يتحول PDF من المتصفح (Ctrl+P).

---

## الحكم بيتحسب إزاي

11 بند، كل بند له وزن، والمجموع 100:

| البند | الوزن |
| --- | --- |
| نظام التشغيل | 12 |
| المعالج | 10 |
| الرام | 20 |
| جيل الرام | 8 |
| سرعة الرام (الشغالة مقابل المسجّلة) | 7 |
| قرص النظام SSD | 15 |
| مساحة قرص النظام | 10 |
| صحة القرص (SMART) | 8 |
| تحديث الشاشة | 4 |
| الشبكة | 3 |
| الدرايفرات | 3 |

- **أي بند «مانع»** ← الحكم **«مش جاهز»**، مهما كانت الدرجة.
- **مفيش مانع والدرجة 85 أو أكتر** ← **«جاهز للتركيب»**.
- **مفيش مانع والدرجة من 60 لـ84** ← **«ينفع، بس بعد إصلاح كذا حاجة»**.

### تغيير الشروط

كل الأرقام في بلوك `$Baseline` في أول السكربت:

```powershell
$Baseline = @{
    OsMinBuild   = 19041   # ويندوز 10 نسخة 2004 أو أحدث
    CoresOk      = 4       # عدد الأنوية المطلوب
    RamOkGB      = 16      # الرام المطلوبة
    RamWarnGB    = 8
    FreeOkGB     = 50      # مساحة فاضية على قرص النظام
    FreeWarnGB   = 20
    RefreshOkHz  = 60
    LinkOkMbps   = 100
    MinScoreYes  = 85
    MinScoreCond = 60
}
```

غيّر الرقم واحفظ. مفيش أي مكان تاني محتاج تعديل.

---

## لو قراءة فشلت

الأداة بتتعامل مع أي فشل كده:

1. **كل قراءة معزولة لوحدها.** أي استدعاء بيتقفل بيتكتب **«مش متاح»** بدل رقم مخترع، والفحص بيكمل لباقي البنود.
2. **البند اللي مش متاح بيتشال من الحساب** — مش بيتحسب صح ولا غلط، ومكتوب في التقرير إنه مش متاح.
3. **قسم «ملاحظات فنية»** في آخر التقرير بيسمّي كل قراءة اتقفلت وليه.
4. **حماية من الحكم الأعمى:** لو اتقرا أقل من 60% من أوزان الفحص، الحكم مستحيل يطلع «جاهز» — بيطلع **«مش قادر أفحص الجهاز»** مهما كانت الدرجة.

بعض التفاصيل (زي حرارة القرص وساعات التشغيل والتآكل) بتحتاج تشغيل كمسؤول. لو مشيت الأداة كأدمن هتطلع تفاصيل أكتر، ولو من غير أدمن هتكتب «مش متاح» وتكمل عادي.

---

## الخصوصية

- **مفيش أي اتصال بالإنترنت.** السكربت مفيهوش `Invoke-WebRequest` ولا `Invoke-RestMethod` ولا `WebClient` ولا أي `System.Net`.
- **مفيش أي موديول خارجي.** كل الأوامر من موديولات ويندوز نفسها: CimCmdlets، Storage، NetAdapter، PnpDevice.
- **مفيش أي بيانات بتطلع من الجهاز.** التقرير بيتكتب محليًا كملف HTML واحد.
- **مفيش أي تعديل** في إعدادات الجهاز، ولا تثبيت، ولا حذف.
- التقرير فيه اسم الجهاز والموديل والماك أدرس — خد بالك من ده لو هتبعته لجهة تانية.

---

## الحالة

- **الفحص الساكن نضيف:** PSScriptAnalyzer على `PSUseCompatibleSyntax` و`PSUseCompatibleCommands` و`PSUseCompatibleParameters` ببروفايل ويندوز 10 / PowerShell 5.1 ← **صفر مخالفة**، وصفر ملاحظات من نوع Error.
- **منطق التقييم وتوليد التقرير متجربين** بالكامل، بما فيهم سيناريو فشل كل القراءات (بيطلع تقرير سليم كله «مش متاح» وحكم «مش قادر أفحص الجهاز» من غير أي كراش).
- **التشغيل الفعلي على جهاز ويندوز حقيقي لسه متأكدش.** قراءات العتاد (CIM/Storage/PnP/NetAdapter) مكتوبة على توثيق ويندوز ومحصّنة بـ try/catch، لكنها متجربتش على جهاز فعلي. أول تشغيل على جهاز ويندوز هو الاختبار الحقيقي، ولو ظهر أي «مش متاح» غير متوقع، قسم «ملاحظات فنية» هيقول السبب.

---

## الملفات

| الملف | إيه ده |
| --- | --- |
| `MrNetwork-DeviceCheck.ps1` | الأداة كلها في ملف واحد |
| `RUN-DeviceCheck.cmd` | اللي بيتداس عليه |
| `README-AR.md` | نفس الورقة دي كملف مستقل يتوزّع مع الأداة |
| `LICENSE-AR.md` | الترخيص بالعربي |
| `LICENSE-EN.md` | الترخيص بالإنجليزي |
| `NOTICE.md` | إشعار الملكية وحقوق المكونات الخارجية |
| `screenshots/` | لقطات التقرير |

---

## حدود معروفة

- ويندوز بس. مش بيشتغل على ماك ولا لينكس.
- بيقرا اللي ويندوز بيعرضه. أي معلومة بيخفيها درايفر مخصوص هتظهر «مش متاح».
- حرارة القرص وساعات التشغيل بيعتمدوا على دعم القرص لـ SMART؛ بعض الأقراص القديمة وأقراص USB الخارجية مش بترجّعهم.
- الحكم مبني على الأرقام اللي في `$Baseline`، مش على قياس أداء فعلي.

---

## الحقوق والترخيص

**© 2026 المهندس أحمد حمدي — كل الحقوق محفوظة.**

برنامج **ملكية خاصة**. الكود منشور هنا للعرض والاستخدام الشخصي بموجب الشروط المكتوبة في [LICENSE-AR.md](LICENSE-AR.md) و[LICENSE-EN.md](LICENSE-EN.md): ممنوع إعادة التوزيع أو البيع أو الدمج في منتج آخر بدون إذن كتابي.

المكون الخارجي الوحيد: خط **Tajawal** برخصة SIL OFL 1.1 — التفاصيل ونص الرخصة في [NOTICE.md](NOTICE.md).

**تصميم وتنفيذ:** المهندس أحمد حمدي (Ahmed8013) · GitHub [@Prince8013](https://github.com/Prince8013) · Mr Network
واتساب [01008013940](https://wa.me/201008013940) · [01274011228](tel:+201274011228) · [Ahmed.Hamdi01008013@gmail.com](mailto:Ahmed.Hamdi01008013@gmail.com)

</div>

---

<div dir="ltr">

## English

**Mr Network Device Check** is a single-file PowerShell tool that reads a Windows PC's hardware and writes a client-ready Arabic RTL HTML report with one clear verdict: *can this machine run the studio tools?*

It reads the OS and BIOS, CPU, RAM (modules, free slots, generation, running vs rated speed), storage (SSD/NVMe/HDD, SMART health, power-on hours, temperature, wear, free space), display (current vs max refresh rate), network link speed, every device with a driver problem, and connected USB devices.

**Requirements:** Windows 10/11 (64-bit), PowerShell 5.1+ (built in). No installation, no internet, no admin rights, no system changes — read-only.

**Run:** double-click `RUN-DeviceCheck.cmd`, or `powershell -NoProfile -ExecutionPolicy Bypass -File .\MrNetwork-DeviceCheck.ps1`. Use `-Sample` to generate a clearly-labelled sample report.

**How the verdict works:** 11 weighted checks totalling 100 points. Any blocking check means *not ready*; 85+ is *ready*; 60–84 is *ready after fixes*. Thresholds live in the `$Baseline` block at the top of the script.

**When a read fails:** every collector is isolated, the value shows as "not available" and is excluded from the score, a technical-notes section lists what failed, and if less than 60% of the check weight could be read the verdict becomes *couldn't read this machine* — it never reports "ready" on partial data.

**Status:** clean static analysis against PowerShell 5.1 (PSScriptAnalyzer: zero compatibility findings), assessment and report generation exercised end to end, including a total-read-failure run. **It has not yet been run on a real Windows machine** — that is the remaining verification step.

**License:** proprietary, all rights reserved. See [LICENSE-EN.md](LICENSE-EN.md). The only third-party component is the Tajawal font (SIL OFL 1.1) — see [NOTICE.md](NOTICE.md).

</div>
