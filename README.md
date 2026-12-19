# Vincenty Geodetic Calculator (Macro-Free Excel | 1975a + 1975b | $O(f^6)$)
# حاسبة فينسنتي الجيوديسية الموحدة (إكسيل بدون ماكرو | 1975أ + 1975ب | توسعة من الرتبة السادسة)

## English Overview

An enhanced, **100% macro-free** Microsoft Excel implementation of Thaddeus Vincenty's **Direct** and **Inverse** geodetic formulae (`1975a` standard solver + `1975b` antipodal, back-side, and multi-revolution solver). Designed for geodesists, surveyors, and researchers who need **sub-micrometre accuracy** across **all global coordinate pairs**—including extreme near-antipodal and multi-revolution geodesics—without VBA security restrictions.

### Available Workbooks
- **`Vincenty-Geodetic-Calculator-Macro-Free-1975a-1975b-EN.xlsx`** — English Interface Version (6 worksheets)
- **`Vincenty-Geodetic-Calculator-Macro-Free-1975a-1975b-AR.xlsx`** — Arabic Interface Version (الواجهة العربية — 6 أوراق عمل)

### Key Technical Improvements Over Classical Implementations

| Feature | Standard Vincenty (`1975a` Only) | This Implementation (`1975a` + `1975b` — $O(f^6)$) |
| :--- | :--- | :--- |
| **Nearly Antipodal Points** | **Fails to converge or oscillates** when $\|\lambda\| \approx \pi$ or $\|\lambda\| > \pi$ | **Succeeds and converges** via Vincenty's `1975b` solver + $\phi_2 = -\phi_1$ closed form |
| **Back-Side & Multi-Rev Paths** | Not supported ($\sigma \le \pi$ only) | Dedicated **`BackSide_MultiRev`** sheet supporting $\pi < \sigma < 2\pi$, multi-revolution ($k$ full revs), and near-return ($m$ half-revs) paths (Vincenty 1975b, Table 2) |
| **Macros / VBA** | Often relies on VBA macros (blocked by security policies) | **100% Macro-Free** (Pure standard Excel formulae, zero VBA) |
| **Series Expansion Order** | Classical 3rd-order truncation $O(f^3)$ | **Full 6th-order $O(f^6)$** Helmert/Karney-verified series with corrected $A_3$ distribution across the full longitude-difference bracket |
| **Iteration Depth** | Limited (often only tens of iterations) | **1,000 unrolled rows** for Direct & `1975a` + **5,000 unrolled rows** for `1975b` (both standard antipodal & generalized Mode 3) |
| **Domain & Numerical Safety** | Vulnerable to `#NUM!` near $\pm 1$ | **Zero `ACOS` calls** (uses Chebyshev polynomials $T_1\dots T_6$ in $\cos 2\sigma_m$ directly) + all `ASIN` calls clamped via `MAX(-1, MIN(1, ...))` |
| **Ellipsoid Flexibility** | Hardcoded to a single datum | Configurable $a$ and $f$ (WGS84 default, sphere $f = 0$, International 1924, or custom flattening) + carry-safe DMS formatting |
| **Reference Verification** | Basic short-line tests | Includes all **4 antipodal benchmarks** from Vincenty (1975b, Table 1) + **7 back-side / multi-revolution benchmarks** |

### Worksheets Included (6 Sheets)
1. **`Inverse_Calculator`** — Unified automatic inverse interface (`1975a` / `1975b` / $\phi_2 = -\phi_1$ / coincident points) with DMS & decimal outputs.
2. **`Direct_Problem`** — Unrolled 1,000-cycle $O(f^6)$ direct geodetic solver.
3. **`Loops_1975a`** — 1,000 unrolled $O(f^6)$ iterations for standard inverse solutions.
4. **`Loops_1975b`** — 5,000 unrolled $O(f^6)$ iterations + $\phi_2 = -\phi_1$ special case for near-antipodal solutions.
5. **`Table1_Examples`** — The 4 official antipodal verification benchmarks from Vincenty (1975b, Table 1).
6. **`BackSide_MultiRev`** — Specialist inverse tool for reflex/back-side arcs ($\pi < \sigma < 2\pi$), forward + $k$ revolutions (`1975a`, 1,000 cycles), and near-return / $m$ half-revolutions (`1975b` Mode 3, 5,000 cycles), complete with reference benchmarks.

> **First-Open Tip:** Press **`Ctrl + Alt + F9`** in Microsoft Excel on first open to trigger a clean full recalculation of all unrolled iteration chains.

### Reference Documentation (Wikipedia)
The complete mathematical derivations and step-by-step iterative procedures implemented in these workbooks are documented on Wikipedia:
- **English Wikipedia:** [Vincenty's formulae — Nearly antipodal points (1975b)](https://wikipedia.org)
- **Arabic Wikipedia:** [معادلة فنسنتي — تفصيل الحل العكسي الجيوديسي بين النقاط المتقابلة (فينسنتي 1975ب)](https://wikipedia.org)

---

## نظرة عامة باللغة العربية

تطبيق متكامل **خالٍ تماماً من وحدات الماكرو (`Macro-Free`)** في برنامج مايكروسوفت إكسيل لحل المسألتين الجيوديسيتين **المباشرة والعكسية** وفق صيغ ثاديوس فينسنتي (`1975أ` للحالات القياسية + `1975ب` للنقاط المتقابلة وشبه المتقابلة، إضافةً إلى الجانب الخلفي للإهليلج واللفات المتعددة). صُمم المصنّف ليوفر للمتخصصين والباحثين دقة عالية **دون الميكرومتر** لجميع إحداثيات الكرة الأرضية دون قيود الحماية الأمنية المرتبطة بأكواد `VBA`.

### الملفات المتاحة للتحميل
- **`Vincenty-Geodetic-Calculator-Macro-Free-1975a-1975b-AR.xlsx`** — النسخة ذات الواجهة العربية (6 أوراق عمل)
- **`Vincenty-Geodetic-Calculator-Macro-Free-1975a-1975b-EN.xlsx`** — النسخة ذات الواجهة الإنجليزية (6 worksheets)

### أبرز التحسينات التقنية والرياضية
- **بدون ماكرو بالكامل:** يعتمد على معادلات إكسيل القياسية الصريحة فقط عبر فك الحلقات التكرارية في صفوف منظمة ومستقلة دون أي دوال `VBA`.
- **حل موحد للنقاط المتقابلة (`1975ب`):** ينتقل تلقائياً بين الخوارزمية القياسية وخوارزمية النقاط المتقابلة، مع معالجة الحالة الخاصة لتساوي خطي العرض بإشارة معاكسة ($\phi_2 = -\phi_1$) وتطابق النقطتين.
- **توسعة المتسلسلات حتى الرتبة السادسة $O(f^6)$:** توسيع معاملات المتسلسلات ($A_1$ و $\Delta\sigma$ و $A_3$ وفرق الطول) من الرتبة الثالثة التقليدية إلى **الرتبة السادسة الكاملة** وفق أسلوب هيلمرت، مع **توزيع معامل $A_3$ على كامل قوس فرق الطول** لمطابقة معايير الدقة الجيوديسية الحديثة.
- **عمق تكراري مُضاعَف (`1,000` و `5,000` دورة):**
  - **1,000 دورة مفكوكة** للمسألة المباشرة، وحلقات `1975أ` القياسية، والنمطين `1` و`2` في الجانب الخلفي واللفات.
  - **5,000 دورة مفكوكة** لحلقات `1975ب` للنقاط شبه المتقابلة الصعبة، وكذلك لجدول **النمط `3` (`1975ب` المعمّمة)** للعودة القريبة وأنصاف اللفات.
- **ورقة متخصصة للجانب الخلفي واللفات المتعددة (`الجانب_الخلفي_واللفات`):** تدعم القوس الخلفي ($\pi < \sigma < 2\pi$)، واللفات الكاملة المتعددة ($k$)، والعودة القريبة وأنصاف اللفات ($m$) وفق امتداد ورقة فينسنتي `1975ب` (الجدول 2).
- **أمان عددي وحماية كاملة للنطاق:** خلوّ المصنّفين تماماً من دالة `ACOS` بالاعتماد المباشر على كثيرات حدود تشيبيشيف $T_1 \dots T_6$ بدلالة $\cos 2\sigma_m$، وإحاطة جميع استدعاءات `ASIN` بقيد الأمان `MAX(-1, MIN(1, ...))` لمنع تجاوز النطاق `[-1, 1]` وتفادي خطأ `#NUM!`.
- **مرونة الإهليلج وأمثلة التحقق المدمجة:** يدعم `WGS84` افتراضياً والكرة المثالية ($f = 0$) وإهليلج `International 1924` وأي تفلطح مخصّص، مع عرض ستيني آمن التقريب (`DMS`) وتضمين الأمثلة الأربعة المرجعية من الجدول (1) لورقة فينسنتي `1975ب` إضافةً إلى **7 حالات مرجعية** للجانب الخلفي واللفات المتعددة.

### محتويات المصنّف (6 أوراق عمل)
1. **`الحاسبة_الموحدة المسألة العكسية`** — الواجهة الرئيسية التلقائية (`1975أ` / `1975ب` / $\phi_2 = -\phi_1$ / التطابق) مع العرض العشري والستيني.
2. **`المسألة_المباشرة`** — حل المسألة المباشرة عبر 1,000 دورة مفكوكة بالرتبة $O(f^6)$.
3. **`حلقات_1975a`** — جدول 1,000 دورة مفكوكة للحل العكسي القياسي.
4. **`حلقات_1975b`** — جدول 5,000 دورة مفكوكة للحل العكسي المتقابل + الحالة الخاصة $\phi_2 = -\phi_1$.
5. **`أمثلة_الجدول_1`** — الأمثلة الأربعة المرجعية من الجدول (1) في ورقة فينسنتي `1975ب`.
6. **`الجانب_الخلفي_واللفات`** — حاسبة متخصصة للقوس الخلفي واللفات المتعددة (`1,000` دورة للنمطين `1–2` و`5,000` دورة للنمط `3`) مع جدول الأمثلة المرجعية.

> **تنبيه عند الفتح الأول:** اضغط **`Ctrl + Alt + F9`** في إكسيل عند الفتح الأول لإعادة بناء سلسلة الحسابات وتحديث جميع الدورات التكرارية فوراً.
