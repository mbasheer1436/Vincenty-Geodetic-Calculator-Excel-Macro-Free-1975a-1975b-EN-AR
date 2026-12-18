# Vincenty Geodetic Calculator (Macro-Free Excel | 1975a + 1975b | $O(f^6)$)
# حاسبة فينسنتي الجيوديسية الموحدة (إكسيل بدون ماكرو | 1975أ + 1975ب | توسعة من الرتبة السادسة)

## English Overview

An enhanced, **100% macro-free** Microsoft Excel implementation of Thaddeus Vincenty's **Direct** and **Inverse** geodetic formulae (`1975a` standard solver + `1975b` antipodal solver). Designed for geodesists, surveyors, and researchers who need sub-millimetre accuracy across **all global coordinate pairs**—including nearly antipodal points—without VBA security restrictions.

### Available Workbooks
* **`Vincenty-Geodetic-Calculator-Macro-Free-1975a-1975b-EN.xlsx`** — English Interface Version
* **`Vincenty-Geodetic-Calculator-Macro-Free-1975a-1975b-AR.xlsx`** — Arabic Interface Version (الواجهة العربية)

### Key Technical Improvements Over Classical Implementations



| Feature | Standard Vincenty (`1975a` Only) | This Implementation (`1975a` + `1975b`) |
| :--- | :--- | :--- |
| **Nearly Antipodal Points** | **Fails to converge or oscillates** when auxiliary longitude $\|\lambda\| \approx \pi$ or $\|\lambda\| > \pi$ | **Succeeds and converges** via Vincenty's `1975b` solver + $\phi_2 = -\phi_1$ closed form |
| **Macros / VBA** | Often relies on VBA macros (blocked by security policies) | **100% Macro-Free** (Pure standard Excel formulae) |
| **Series Expansion Order** | Classical 3rd-order truncation $O(f^3)$ | **Extended to 6th-order $O(f^6)$** (Helmert's expansion) |
| **Iteration Depth** | Limited (often only tens of iterations) | **1,000 unrolled iteration rows** guaranteeing full convergence |
| **Reference Verification** | Basic short-line tests | Includes all **4 antipodal benchmarks** from Vincenty (1975b, Table 1) |



### Reference Documentation (Wikipedia)
The complete mathematical derivations and step-by-step iterative procedures implemented in these workbooks are documented on Wikipedia:
* **English Wikipedia:** [Vincenty's formulae — Nearly antipodal points (1975b)](https://wikipedia.org)
* **Arabic Wikipedia:** [معادلة فنسنتي — تفصيل الحل العكسي الجيوديسي بين النقاط المتقابلة (فينسنتي 1975ب)](https://wikipedia.org)

---

## نظرة عامة باللغة العربية

تطبيق متكامل **خالٍ تماماً من وحدات الماكرو (`Macro-Free`)** في برنامج مايكروسوفت إكسيل لحل المسألتين الجيوديسيتين **المباشرة والعكسية** وفق صيغ ثاديوس فينسنتي (`1975أ` للحالات القياسية + `1975ب` للنقاط المتقابلة وشبه المتقابلة). صُمم هذا الملف ليوفر للمتخصصين والباحثين دقة عالية تقل عن المليمتر لجميع إحداثيات الكرة الأرضية دون قيود الحماية الأمنية المرتبطة بأكواد `VBA`.

### الملفات المتاحة للتحميل
* **`Vincenty-Geodetic-Calculator-Macro-Free-1975a-1975b-AR.xlsx`** — النسخة ذات الواجهة العربية
* **`Vincenty-Geodetic-Calculator-Macro-Free-1975a-1975b-EN.xlsx`** — النسخة ذات الواجهة الإنجليزية

### أبرز التحسينات التقنية والرياضية
* **بدون ماكرو بالكامل:** يعتمد على معادلات إكسيل القياسية فقط عبر فك الحلقات التكرارية في صفوف منظمة.
* **حل موحد للنقاط المتقابلة (`1975ب`):** ينتقل تلقائياً بين الخوارزمية القياسية وخوارزمية النقاط المتقابلة، مع معالجة الحالة الخاصة لتساوي خطي العرض بإشارة معاكسة ($\phi_2 = -\phi_1$).
* **توسعة المتسلسلات حتى الرتبة السادسة $O(f^6)$:** توسيع معاملات المتسلسلات ($A$ و $B$ و $C$ و $\Delta\sigma$) من الرتبة الثالثة التقليدية إلى **الرتبة السادسة** باستخدام اسلوب هيلمرت لمطابقة معايير الدقة الجيوديسية الحديثة.
* **1,000 صف تكراري:** يتيح 1,000 دورة تكرارية مفكوكة لضمان التقارب العددي الكامل حتى في أصعب الحالات الحدية قرب التقابل القطبي.
* **أمثلة تحقق مدمجة:** يتضمن الأمثلة الأربعة المرجعية الواردة في الجدول (1) من ورقة فينسنتي البحثية لعام `1975ب` للتحقق الفوري من الدقة.
