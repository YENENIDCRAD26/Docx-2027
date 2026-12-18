import { CellData, ExcelSheet, ExcelState, WordDocumentState, InitialDocumentState } from '../types';

// بدلاً من جلب الإصدار المحفوظ الذي قد يعيد 2021 تلقائياً
// const savedVersion = localStorage.getItem('office_version') || '2021';

// تثبيت إصدار 2026 PRO 772492559 بشكل دائم:
export const currentOfficeVersion = '2026 pro 772492559';
try {
  if (typeof window !== 'undefined' && window.localStorage) {
    localStorage.setItem('office_version', '2026 pro 772492559');
  }
} catch (e) {
  // Safe storage fallback
}

export const initialDocumentState: InitialDocumentState = {
  version: '2026 pro 772492559', // تثبيت الإصدار الافتراضي
  theme: 'office-2026-pro',
  allowAutoUpgrade: false, // منع أي ترقية تلقائية للإصدارات الحديثة
};

export const PAGE_BREAK_HTML = `<div class="word-page-break page-break select-none" contenteditable="false" data-page-break="auto" role="separator" aria-label="فاصل صفحات متصل" style="display: block; break-after: page; page-break-after: always; clear: both; height: 0; min-height: 0; max-height: 0; margin: 0; padding: 0; user-select: none; pointer-events: none; overflow: hidden; border: none;"></div>`;

export const generateBlank2PagesDocumentHtml = (title?: string): string => {
  return [
    `<div style="font-family: 'Amiri', serif; line-height: 1.6; color: #000000; direction: rtl; text-align: right;"><h2 style="text-align: center; color: #1e3a8a; font-size: 18pt; font-weight: bold;">الصفحة 1 - ${title || 'مستند خالي جديد'}</h2><p><br></p><p>اكتب نص الصفحة الأولى هنا...</p></div>`,
    `<div style="font-family: 'Amiri', serif; line-height: 1.6; color: #000000; direction: rtl; text-align: right;"><h3 style="color: #1e3a8a; font-size: 14pt; font-weight: bold;">الصفحة 2 - المحتوى والتفاصيل</h3><p><br></p><p>اكتب بيانات المحتوى والفقرات الرئيسية هنا...</p></div>`
  ].join(PAGE_BREAK_HTML);
};

export const generateBlank5PagesDocumentHtml = generateBlank2PagesDocumentHtml;

export const COURT_APPEAL_MEMO_HTML = `<div class="court-memo-document" dir="rtl" style="font-family: 'Amiri', serif; color: #000000; direction: rtl; text-align: right;">` +
  `<p style="text-align: center; font-weight: bold; font-size: 16pt; text-indent: 0;">بسم الله الرحمن الرحيم</p>` +
  `<p style="text-align: right; font-weight: bold; text-indent: 0;">فضيلة القاضي / صدام علي علي الحنظلي رئيس محكمة القفر الابتدائية........................حفظكم الله ورعاكم</p>` +
  `<p style="text-align: right; font-weight: bold; text-indent: 0;">الموضوع: عريضة رد ومرافعة ختامية شاملة على محصل القضية ومزاعم المدعى عليه في القضية المدنية رقم (42) لسنة 1442هـ المرفوعة من: نبات عبد الله فارع الرصاص وبقية الورثة (المدعيين) ضد: أنس مسعد محمد غلاب (المدعى عليه)</p>` +
  `<p>فضيلة القاضي الموقر، بعد التحية والتقدير لعدالتكم؛ وإشارة إلى قرار المحكمة الموقرة في جلستها المنعقدة بتاريخ 14 / 5 / 1448هـ الموافق 2026/10/25م بتحصيل ملف القضية وقفل باب المرافعة تمهيداً للفصل فيها وفقاً لأحكام المادة (172) من قانون المرافعات والتنفيذ المدني، فإننا نتقدم إلى عدالتكم بعريضة الرد والمرافعة الختامية الشاملة هذه، مستعرضين فيها خلاصة ما استقر في محصل القضية من حقائق وبراهين شرعية وقانونية قاطعة تدحض كافة مزاعم المدعى عليه ومغالطاته، وذلك على النحو الآتي:</p>` +
  `<h3 style="font-size: 14.5pt; font-weight: bold; color: #000000;">أولاً: في التكييف القانوني للنزاع وثبوت اليد الغاصبة وسقوط مزاعم المدعى عليه بالبينة واليمين الحاسمة</h3>` +
  `<p><strong>1. سقوط زعم المدعى عليه بوضع اليد لمدة عام واحد بالبينة الشرعية القاطعة:</strong></p>` +
  `<p>زعم المدعى عليه في عرائضه السابقة أنه لم يحُز أعيان التركة سوى سنة واحدة فقط؛ وقد تكفلت البينة الشرعية بإسقاط هذا الادعاء وإظهار كذبه؛ حيث شهد شاهدا الإثبات العدلان بعد أدائهما اليمين الشرعية أمام المحكمة في جلسة 2024/2/25م (الأستاذ/ محمد علي أحمد قاسم غلاب، والأخ/ يحيى محمد أحمد الجلال) بأن المدعى عليه هو من استلم الرعوية وكافة عقارات التركة بعد وفاة والده، وظلت تحت يده وسيطرته المنفردة لسنوات طويلة حتى عام 2020م. وتُعد هذه الشهادة حجة قاطعة ملزمة عملاً بأحكام المواد (26 و27 و46) من قانون الإثبات اليمني، وتُرتب في ذمة المدعى عليه ضمان الريع والغلول طوال فترة وضع يده.</p>` +
  `<p><strong>2. استمرار التعدي المادي الصارخ على ثمار القات والبن (جني الغلول ليلاً ونهاراً):</strong></p>` +
  `<p>الثابت بمحاضر الشرطة وبلاغات الجهات المختصة وبما أُثبت في محاضر جلسات المحكمة الموقرة بهيئتها السابقة والحالية، أن المدعى عليه -بعد تسليمه الشكلي للأراضي الزراعية لوالدته- يعمد في كل موسم إلى التربص بمواسم جني ثمار (القات والبن) والسطو عليها وجنيها ليلاً ونهاراً دون وجه حق، غير عابئ بحرمة والدته ولا بحق أخته العازبة وأخيه القاصر، فلم يترك لهم سوى فتات الغلول. إن هذا المسلك يُشكل غصباً وتعدياً مادياً مستمراً يوجب إعمال ولاية القضاء المستعجل المنصوص عليها في المادتين (238 و240/فقرة 5 و7) من قانون المرافعات والتنفيذ المدني، بإصدار أمر مستعجل واجب النفاذ فوراً بمنع تعرض المدعى عليه للثمار والغلول وحماية حيازة الوالدة والقاصر.</p>` +
  `<p><strong>3. انحسام النزاع حول المنقولات والأسلحة والجنبية نهائياً باليمين الحاسمة:</strong></p>` +
  `<p>لما عجز المدعى عليه عن إثبات دعواه الكيدية بوجود (ثلاث جنابي صيفاني وآلي ألماني وأثاث) لدى المدعين، احتكم إلى ذمم والدته وإخوانه وطلب توجيه اليمين الحاسمة إليهم؛ وقد امتثل جميع المدعين (الوالدة نبات، ومناف، وتيسير، ونورية، وأمة الوهاب، ومحمد) وأدوا اليمين الحاسمة أمام عدالتكم في جلسات (2026/9/20م، و2026/10/4م، و2026/10/25م) مؤكدين عدم وجود أي منقولات أو أسلحة لديهم، وأن المورث لم يترك سوى جنبية صيفاني واحدة بيعت لسداد ما تبقى من ديون تكاليف زواج المدعى عليه نفسه (والبالغة قيمة 28 جرام ذهب عيار 21 تم اقتراضها عند زواج المدعى عليه)، وأن المدعى عليه هو من تصرف وباع أسلحة المورث الثلاثة:</p>` +
  `<ul><li>سلاح آلي كلاشنكوف روسي عطفة رقم (11) وتقدر قيمته بمبلغ (650,000 ريال يمني).</li><li>سلاح آلي ألماني (رجل) وتقدر قيمته بمبلغ (500,000 ريال يمني).</li><li>بندق جرمل قصير وتقدر قيمته بمبلغ (250,000 ريال يمني).</li></ul>` +
  `<p>واشترى بأثمانها أراضي في مدينة يريم. وعملاً بصريح نص المادة (142) من قانون الإثبات اليمني، فإن حلف المدعين لليمين الحاسمة التي وجهها المدعى عليه يُنهي النزاع في هذه الواقعة نهائياً، ويمتنع على المدعى عليه شرعاً وقانوناً إثبات عكسها أو التراجع عن أثرها الملزم، وتثبت مسؤوليته الضمانية الكاملة عن رد قيم تلك الأسلحة.</p>` +
  `<h3 style="font-size: 14.5pt; font-weight: bold; color: #000000;">ثانياً: عدم جواز تجزئة القسمة ووجوب ضم (المكتسبات) باعتبارها ركناً أصيلاً من التركة (وكشف انقلاب المدعى عليه على اتفاق القسمة الشاملة)</h3>` +
  `<p>فضيلة القاضي، إن موافقة المدعين المبدئية على فصول قسمة الأعيان الموروثة لا تعني بأي حال من الأحوال التنازل عن (المكتسبات) أو إرجاء الفصل فيها؛ فالمكتسبات هي جوهر النزاع وجزء لا يتجزأ من التركة، ولا تستقيم القسمة الشرعية العادلة إلا بضمها وتصفيتها مع أصل التركة للأسانيد القانونية والوقائع الثابتة في محصل الملف الآتية:</p>` +
  `<p><strong>1. حقيقة اتفاق القسمة الشاملة وانقلاب المدعى عليه وتمنعه وإساءته لوالدته (ثابت بمحاضر الجلسات وعريضة القسّامين):</strong></p>` +
  `<ul><li>في جلسة 2022/12/18م تم الاتفاق واختيار القسّام والعدول على أساس إجراء قسمة شاملة لكافة أعيان الإرث والمكتسبات مع إخراج الحقوق المشروعة والديون والنفقات من رأس التركة أولاً.</li><li>غير أن المدعى عليه انقلب على ما التزم به؛ فتغيب في جلسة 2023/1/29م متهرباً، مما حدا بالمحكمة إلى إصدار قرار بإحضاره قهراً وإيداعه الحجز حتى تنفيذ القرار السابق، ولم يحضر إلا في جلسة 2023/2/19م مدعياً حضوره من تلقاء نفسه.</li><li>وعند نزول القسّامين والمساحين والعدول لتنفيذ القسمة الشاملة، رفض المدعى عليه ومنع القسّامين والمساحين من مسح وحصر المكتسبات المقيدة باسمه وأوقفهم عن العمل، وفرض اشتراطات مجحفة بحق المدعين ووالدتهم، بل وتطاول وأساء إلى والدته، ورفض إخراج حقوقها وحقوق المدعين والديون والنفقات المشروعة من رأس التركة.</li><li>وقد رفع القسّامون والمساحون والعدول عريضة رسمية إلى هيئة المحكمة السابقة (برئاسة القاضي/ أحمد الوشلي) أثبتوا فيها تمنع المدعى عليه وعرقلته لأعمالهم واشتراطاته التعسفية، كما تقدمت والدة المدعين أثناء الجلسة بعريضة مدعمة ومؤكدة لرفض المدعين القاطع لتجزئة القسمة أو الرضوخ لأهواء المدعى عليه.</li><li>ورغم عدالة طلب المدعين ووالدتهم، فقد غضت هيئة المحكمة السابقة الطرف عن البت في هذا الدفع الجوهري وأمرت القسّامين بحصر ومسح الأعيان بشكل مفصول تحت مسمى (حصر متفق عليه وحصر مختلف عليه)، وتجاهلت عرائض المدعين المتكررة المطالبة بالفصل في المكتسبات وإخراج الديون والحقوق الثابتة من رأس التركة قبل تحرير أي فصول قسمة جزئية مخالفة لشرع الله وسنة رسوله صلى الله عليه وسلم.</li></ul>` +
  `<p><strong>2. ثبوت الوكالة والائتمان والاتفاق الأسري بإقرار الجميع والوالدة نبات عبد الله فارع الرصاص (والدة المدعين والمدعى عليه) وبطلان الاستئثار الفردي بالعقارات المشتراة بأموال التركة والورثة الذين سلموا أثمان الشراء عداً ونقداً للمدعى عليه:</strong></p>` +
  `<p>الثابت بإقرار الوالدة الطاهرة (نبات الرصاص) وإجماع كافة الورثة أن المدعى عليه كان قاصراً عند وفاة والده ولم يكن يملك أي مصدر دخل خاص أو تجارة مستقلة تؤهله لشراء العقارات والأراضي؛ ولما بلغ، ائتمنه إخوانه الأرشد منه (محمد ونورية) ووالدته وسلموه إدارة التركة وثمارها، كما سلموه مبالغ مالية نقدية وعينية تفوق في مجموعها خمسة أضعاف قيمة العقارات المكتسبة والأراضي، وذلك بصفته وكيلاً وأميناً للشراء والاستثمار لصالح الجميع. غير أن المدعى عليه استغل غياب إخوانه في أعمالهم، وخان الأمانة، وحرر بصائر الشراء في مدينة يريم (أرضية حارة مراهق أقطاع رمادة في يريم، وأرضية شعب الحية في وادي قرية يريم) والمنزل المجاور في قرية قبال (المشترى من محمد حزام السعيدي وأخته) باسمه الشخصي وباسم أولاده دون أن يساهم من ماله الخاص بريال واحد. وعملاً بأحكام الوكالة والفضالة والغصب في القانون المدني اليمني، فإن ما يشتريه الوكيل أو الأمين بمال موكليه يقع ملكاً للموكلين (التركة)، ويكون قيده باسم الوكيل باطلاً ومستوجب الفسخ والتصحيح.</p>` +
  `<p><strong>3. التناقض الفاضح واستحالة ادعاء المدعى عليه الإنفاق من ماله الخاص:</strong></p>` +
  `<p>زعم المدعى عليه في رده المتأخر (جلسة 2026/1/4م) أنه أنفق مبلغ (3,750,000 ريال) في علاج والده وبناء المنزل! وهو زعم ترده البديهة والعقل ويسقط عملاً بالقاعدة الشرعية والقانونية: "من سعى في نقض ما تم من جهته فسعيه مردود عليه"؛ وذلك لسببين قاطعين:</p>` +
  `<ul><li><strong>أولهما:</strong> أن المدعى عليه كان طفلاً في التاسعة من عمره وقت مرض والده ووفاته عام 2004م، ويستحيل عقلاً وواقعاً أن يمتلك طفل في التاسعة الملايين لينفقها على العلاج أو البناء!</li><li><strong>ثانيهما:</strong> أن المدعى عليه ظل طوال ست سنوات من التقاضي يتذرع بالعجز المادي والفقر المدقع ليتهرب من سداد غرامات المحكمة البسيطة (5,000 ريال و6,000 ريال)، فكيف لمن يعجز عن سداد خمسة آلاف ريال أن يدعي امتلاك الملايين لشراء الأراضي والعقارات؟!</li></ul>` +
  `<h3 style="font-size: 14.5pt; font-weight: bold; color: #000000;">ثالثاً: وجوب تصفية التركة وإخراج الديون والنفقات والحقوق الخاصة قبل القسمة</h3>` +
  `<p>عملاً بقوله تعالى: ﴿مِن بَعْدِ وَصِيَّةٍ يُوصِي بِهَا أَوْ دَيْنٍ﴾، وتطبيقاً لصريح نص المادة (302) من قانون الأحوال الشخصية اليمني التي تُلزم المحكمة قانوناً بإخراج مؤن التجهيز والديون من رأس التركة قبل القسمة وتُقدمها على حق الورثة في الإرث، فإنه يتعين شرعاً وقانوناً إخراج الحقوق الثابتة الآتية من أصل التركة قبل توزيع الأنصبة:</p>` +
  `<p><strong>1. حقوق الوالدة (نبات عبد الله فارع الرصاص):</strong></p>` +
  `<p>إخراج الدين العيني الثابت بذمة المورث وقدره (45.5 جرام ذهب عيار 21 - ثلاث قلادات) بشهادة وإقرار الورثة، فضلاً عن صداقها المؤخر وإرثها الشرعي، وحمايتها من اعتداءات المدعى عليه المستمرة على ثمار الأراضي الزراعية.</p>` +
  `<p><strong>2. ديون المورث ونفقات العلاج والدفن والعمارة والاستصلاح:</strong></p>` +
  `<ul><li>مبلغ (1,500,000 ريال يمني) تكاليف علاج المورث.</li><li>مبلغ (300,000 ريال يمني) تكاليف تجهيز ودفن المورث.</li><li>قيمة (7 جنيهات ذهب عيار 21 بوزن 56 جرام) دين الأخت/ دولة علي راجح غلاب.</li><li>مبلغ (3,500,000 ريال يمني) تكاليف بناء وترميم المنازل.</li><li>مبلغ (2,000,000 ريال يمني) تكاليف استصلاح الأراضي الزراعية وإخراجها من الرهن.</li><li>(وجميع هذه المبالغ والديون سددها الأخ الأرشد/ محمد، والأخت/ نورية من حر مالهما الخاص بإقرار الوالدة والورثة، مما يوجب رجوعهما بها في رأس التركة قبل القسمة عملاً بأحكام قضاء دين الغير بأمر أو إذن أو لصيانة المال المشترك في القانون المدني اليمني).</li></ul>` +
  `<p><strong>3. حق العدل والمساواة للأخ القاصر (مناف مسعد غلاب):</strong></p>` +
  `<p>إخراج مبلغ (3,000,000 ريال يمني) لتزويج الابن القاصر (مناف)، أسوة بالمدعى عليه الذي استأثر بريع التركة وبيع الجنبية الصيفاني لسداد تكاليف زواجه، تحقيقاً للعدل الواجب شرعاً وقانوناً بين الأولاد.</p>` +
  `<p><strong>4. رد المنهوبات والأبقار والمنقولات والمبالغ النقدية والعينية المسلمة للمدعى عليه:</strong></p>` +
  `<ul><li><strong>الأبقار الموروثة والمنهوبة:</strong> إلزام المدعى عليه بتسليم قيمة الخمسة الرؤوس البقر المملوكة للتركة والمقدرة بمبلغ (2,270,000 ريال يمني)، علماً بأن البقرة الخامسة التي نهبها المدعى عليه ليلاً كانت حاملاً وتمت سرقتها مع جنينها، فتُحسب البقرة رأساً وجنينها رأساً مستقلاً (ليكتمل بذلك عدد الخمسة رؤوس).</li><li><strong>الأسلحة وأسطوانات الغاز:</strong> إلزامه بتسليم قيمة الأسلحة الموروثة التي باعها: آلي كلاشنكوف روسي عطفة رقم (11) بقيمة (650,000 ريال يمني)، وآلي ألماني (رجل) بقيمة (500,000 ريال يمني)، وبندق جرمل قصير بقيمة (250,000 ريال يمني)، بالإضافة إلى أسطوانات الغاز المنزلية (4 أسطوانات) وكافة المنقولات والمقتنيات المبينة في جداول الحصر.</li><li><strong>رأس الغنم والبن:</strong> إلزامه برد قيمة رأس الغنم وقدرها (27,000 ريال يمني)، وقيمة (50 كجم بن) بسعر الزمان والمكان.</li><li><strong>المبالغ المالية المسلمة للمدعى عليه عبر الوسطاء:</strong> إلزامه برد المبالغ النقدية والعينية المسلمة إليه من إخوانه الأرشد منه (نورية ومحمد) والوالدة، والتي سُلمت عبر وسطاء لكون المدعى عليه كان قاصراً حينها ولا يحمل بطاقة شخصية، وهي كالتالي:</li><li><strong>من الأخت نورية:</strong> مبلغ (150,000 ريال يمني) قيمة جمعية، ومبلغ نقدي قدره (80,000 ريال يمني)، بإجمالي (230,000 ريال يمني).</li><li><strong>من الأخ محمد:</strong> مبلغ (65,000 ريال يمني) سُلمت للمدعى عليه عبر الأخ/ محمد علي أحمد قاسم غلاب، ومبلغ (88,000 ريال يمني) سُلمت عبر الأخ الأستاذ/ محمد محمد العمري، ومبلغ نقدي قدره (90,000 ريال يمني) سُلمت عبر الأخ/ عبده محمد صالح غلاب ومبلغ نقدي من الأخ محمد علي محمد غالب غلاب وقدره (200,000 ريال يمني) (بإجمالي معلوم قدره 443,000 ريال يمني)، بالإضافة إلى مبالغ مالية أخرى سُلمت له عبر الأخ/ ياسر عبده محمد غلاب وآخرين والتي ستظهرها المحاسبة الختامية.</li></ul>` +
  `<h3 style="font-size: 14.5pt; font-weight: bold; color: #000000;">رابعاً: عدم جواز مناصفة أجور وأتعاب القسّام والعدول وإلزام المدعى عليه بتحملها كاملة</h3>` +
  `<p>فضيلة القاضي، فيما يتعلق بما قررته المحكمة الموقرة بشأن تقسيم أجور وأتعاب القسّام والعدول مناصفةً بالتساوي بين طرفي النزاع (المدعى عليه طرفاً أولاً، والمدعين طرفاً ثانياً)؛ فإن المدعين يتمسكون برفض هذا التقسيم لعدم عدالته ومخالفته لصريح القانون للوجهين الآتيين:</p>` +
  `<p><strong>1. عدم جواز المساواة بين المحسن المتضرر وبين المعتدي المتسبب في النزاع:</strong></p>` +
  `<p>إن الطرف الثاني (المدعيين) هم الوالدة الطاهرة، والأخوات الثلاث، والأخ القاصر، والأخ الأرشد الذي مدّ يد العون وأحسن إلى المدعى عليه وأنفق من ماله الخاص على التركة وأفراد الأسرة؛ في حين أن المدعى عليه هو من تنكر للإحسان، وجحد الحقوق، وخان الأمانة، وعقّ والدته، وهو صاحب السبق والإصرار في الاستيلاء على التركة وتعطيل القسمة الرضائية طوال ست سنوات؛ فلا يستقيم شرعاً ولا عقلاً ولا عدلاً مساواة البريء المحسن بالجاني المتسبب في الخصومة وإلزامهما بالمناصفة.</p>` +
  `<p><strong>2. إلزام الطرف الخاسر والمماطل بكافة مصاريف الدعوى والخبرة (القسّام والعدول):</strong></p>` +
  `<p>عملاً بأحكام المادة (275) من قانون المرافعات والتنفيذ المدني والمادة (165) من قانون الإثبات، فإن مصاريف الدعوى وأتعاب الخبراء والمحكمين والقسّامين تقع على عاتق الطرف الخاسر والمتسبب في إطالة أمد النزاع وإحواج خصمه إلى التقاضي؛ وحيث ثبت تعنت المدعى عليه ورفضه القسمة العادلة واضطرار المدعين للجوء إلى القضاء لانتزاع حقوقهم، فإن المدعى عليه هو الملزم شرعاً وقانوناً بتحمل كامل أجور وأتعاب القسّام والعدول ومخاسير التقاضي دون تحميل الوالدة والأيتام والقاصر أي عبء مالي جراء عدوانه ومماطلته.</p>` +
  `<h3 style="font-size: 14.5pt; font-weight: bold; color: #000000;">خامساً: الطلبات الختامية</h3>` +
  `<p>بناءً على ما تقدم، وإزاء ثبوت كافة الحقوق بالأدلة الشرعية والقرائن القاطعة وشهادة الشهود واليمين الحاسمة، واستمرار المدعى عليه في جني ثمار وغلول التركة ليلاً ونهاراً وتهربه المتكرر طوال ست سنوات وإرهاقه للورثة بمخاسير التقاضي، نلتمس من عدالة المحكمة الموقرة الحكم بالآتي:</p>` +
  `<p><strong>1. ضم قضية المكتسبات والفصل فيها كجزء لا يتجزأ من التركة:</strong></p>` +
  `<p>الحكم ببطلان وفسخ قيد الملكية الفردية للمدعى عليه في بصائر الشراء الخاصة بـ (أرضيتي مدينة يريم في حارة مراهق أقطاع في يريم وفي وادي قرية يريم في أقسام شعب الحية، والمنزل المجاور في قرية قبال المشترى من محمد حزام السعيدي وأخته)، وإلزامه بتسليم أصول البصائر وتصحيح قيدها وإعادتها إلى حظيرة التركة باسم كافة الورثة، وإلزامه بدفع نصيب مساهمته في أثمان الشراء أسوة ببقية الورثة.</p>` +
  `<p><strong>2. إخراج الديون والنفقات من رأس التركة قبل القسمة (عملاً بالمادة 302 أحوال شخصية):</strong></p>` +
  `<p>إلزام التركة والمدعى عليه بإخراج:</p>` +
  `<ul><li>الدين العيني للوالدة (نبات الرصاص) ومقداره (45.5 جرام ذهب عيار 21) مع صداقها المؤخر وإرثها الشرعي.</li><li>مبالغ علاج المورث ودفنه (1,800,000 ريال)، ودين السبعة الجنيهات الذهب (56 جرام عيار 21)، وتكاليف البناء والترميم والاستصلاح (5,500,000 ريال) لصالح الأخ محمد والأخت نورية.</li><li>مبلغ (3,000,000 ريال) لتكاليف زواج الأخ القاصر (مناف مسعد غلاب) تحقيقاً للعدل والمساواة.</li></ul>` +
  `<p><strong>3. إلزام المدعى عليه بالرد والتسليم الفوري للمنقولات والأبقار والمبالغ المستولى عليها:</strong></p>` +
  `<ul><li>إلزامه بتسليم قيمة الخمسة الرؤوس البقر المقدرة بمبلغ (2,270,000 ريال - باعتبار البقرة الخامسة المنهوبة ليلاً رأساً وجنينها الذي في بطنها رأساً).</li><li>إلزامه بتسليم قيمة الأسلحة الموروثة: آلي كلاشنكوف روسي عطفة رقم (11) بقيمة (650,000 ريال يمني)، وآلي ألماني (رجل) بقيمة (500,000 ريال يمني)، وبندق جرمل قصير بقيمة (250,000 ريال يمني)، وأسطوانات الغاز المنزلية (4 أسطوانات) بقيمة (80,000 ريال يمني)، وكافة المنقولات والمقتنيات المبينة في جداول الحصر.</li><li>إلزامه بتسليم قيمة رأس الغنم وقدرها (27,000 ريال يمني)، وقيمة (50 كجم بن) أو بتسليم قيمته بسعر الزمان والمكان.</li><li>إلزامه برد المبالغ المالية المسلمة إليه من الأخت نورية ومجموعها (230,000 ريال يمني) ومن الأخ محمد ومجموعها المعلوم (443,000 ريال يمني) المسلمة عبر الوسطاء (محمد علي أحمد قاسم غلاب، ومحمد محمد العمري، وعبده محمد صالح غلاب)، وما يثبت تسليمه عبر الأخ ياسر عبده محمد غلاب وآخرين.</li><li>ندب خبير محاسبي وفني لحصر وتصفية ريع وغلول التركة (بما في ذلك ما يجنيه المدعى عليه ليلاً ونهاراً من ثمار القات والبن) طوال فترة وضع يده وتعديه لاحقاً على جني الثمار، وإصدار أمر مستعجل واجب النفاذ بالكف الفوري عن التعرض للثمار والغلول وحمايتها للوالدة وابنتها العازبة وأخيها القاصر.</li></ul>` +
  `<p><strong>4. إلزام المدعى عليه بكامل أجور القسّام والعدول ومنع التعدي وتحميل مخاسير التقاضي (عملاً بالمادة 165 إثبات والمادتين 240 و275 مرافعات):</strong></p>` +
  `<ul><li><strong>تحميل كامل أجور القسّام والعدول:</strong> العدول عن مناصفة أجور القسّام والعدول، وإلزام المدعى عليه وحده بتحمل كامل أجور وأتعاب القسّام والعدول بصفته المتسبب في النزاع والممتنع عن تمكين إجراءات القسمة بصورة سليمة ومباشرة.</li><li><strong>إلزامه بأتعاب المحاماة ومخاسير التقاضي:</strong> إلزام المدعى عليه بدفع أتعاب المحاماة ومخاسير التقاضي المقدرة بمبلغ (3,000,000 ريال) تعويضاً عما تكبده المدعيين ووالدتهم من أعباء ومصاريف ومتابعة جراء مماطلته وتهربه وتكرار تغيّبه عن الحضور في عدة جلسات (منها جلسات: 2021/6/13م، 2021/7/4م، 2021/10/31م، 2022/10/16م، 2023/1/29م، 2023/8/20م، 2023/11/5م، 2024/2/4م، 2024/8/18م، 2024/12/29م، 2025/10/12م، 2026/11/16م، 2026/11/9م، 2026/9/20م)، وما ترتب على ذلك من تنصيب محامين عنه في عدة جلسات، وإصدار قرارات بإحضاره قهراً، وتغريمه في جلسات (2023/6/4م و2026/6/28م)، وإلزامه بدفع أجور تنصيب للمحامي (صالح الجرياني) في جلسة (2022/5/15م).</li></ul>` +
  `<p style="text-align: center; font-weight: bold; text-indent: 0;">والله ولي التوفيق،،،</p>` +
  `<p style="font-weight: bold; text-indent: 0;">مقدمو العريضة والمرافعة الختامية (المدعيين):</p>` +
  `<p style="font-weight: bold; text-indent: 0;">نبات عبد الله فارع الرصاص (وأولادها: نورية، أمة الوهاب، محمد، تيسير، مناف) — عنهم وكيلهم المفوض / مناف مسعد غلاب</p>` +
  `</div>`;

// Helper HTML snippets for inserting individual legal components from Ribbon
export const SNIPPETS_LEGAL = {
  page2ContinuationHeader: `
    <div style="text-align: right; margin-bottom: 20px; padding-top: 10px;">
      <span style="background-color: #065f46; color: #ffffff; padding: 6px 24px; border-radius: 20px; font-weight: bold; font-size: 13pt; display: inline-flex; align-items: center; gap: 8px; box-shadow: 0 2px 6px rgba(6, 95, 70, 0.2);">
        <span>🌿</span>
        <span>تابع موضوع الدعوى</span>
        <span>🌿</span>
      </span>
    </div>
    <p><br></p>
  `,
  section5Green: `
    <div style="margin: 14px 0;">
      <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 6px;">
        <span style="background-color: #15803d; color: #ffffff; width: 26px; height: 26px; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center; font-weight: bold; font-size: 12pt;">5</span>
        <span style="background-color: #dcfce7; color: #166534; padding: 4px 14px; border-radius: 6px; font-weight: bold; font-size: 12pt;">خامساً: في شأن المرافعات والإجراءات:</span>
      </div>
      <ul style="margin: 4px 0 8px 0; padding-right: 24px; list-style-type: disc; color: #1e293b; font-size: 12.5pt; line-height: 1.85;">
        <li>الالتزام بمواعيد الجلسات المحددة من المحكمة...</li>
      </ul>
    </div>
    <p><br></p>
  `,
  section6Purple: `
    <div style="margin: 14px 0;">
      <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 6px;">
        <span style="background-color: #7e22ce; color: #ffffff; width: 26px; height: 26px; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center; font-weight: bold; font-size: 12pt;">6</span>
        <span style="background-color: #f3e8ff; color: #6b21a8; padding: 4px 14px; border-radius: 6px; font-weight: bold; font-size: 12pt;">سادساً: في شأن التعويضات والطلبات المستقبلية:</span>
      </div>
      <ul style="margin: 4px 0 8px 0; padding-right: 24px; list-style-type: disc; color: #1e293b; font-size: 12.5pt; line-height: 1.85;">
        <li>الطالب بإحالة الدعوى إلى اللجنة المختصة لتقدير التعويضات...</li>
      </ul>
    </div>
    <p><br></p>
  `,
  section7Cyan: `
    <div style="margin: 14px 0;">
      <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 6px;">
        <span style="background-color: #0284c7; color: #ffffff; width: 26px; height: 26px; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center; font-weight: bold; font-size: 12pt;">7</span>
        <span style="background-color: #e0f2fe; color: #0369a1; padding: 4px 14px; border-radius: 6px; font-weight: bold; font-size: 12pt;">سابعاً: ما يستجد من طلبات:</span>
      </div>
      <ul style="margin: 4px 0 8px 0; padding-right: 24px; list-style-type: disc; color: #1e293b; font-size: 12.5pt; line-height: 1.85;">
        <li>إضافة أي طلبات أخرى تراها المحكمة محققة للعدالة...</li>
      </ul>
    </div>
    <p><br></p>
  `,
  pageBreak: `
    <div class="word-page-break" data-manual="true" data-page-break="manual"></div>
    <p><br></p>
  `,
  subjectCard: `
    <div style="background-color: #f0f7ff; border: 1.5px solid #bfdbfe; border-radius: 12px; padding: 12px 18px; margin: 16px 0; box-shadow: 0 2px 6px -1px rgba(30, 58, 138, 0.06);">
      <div style="margin-bottom: 6px;">
        <span style="background-color: #1d4ed8; color: #ffffff; padding: 3px 14px; border-radius: 6px; font-weight: bold; font-size: 11.5pt; display: inline-block;">الموضوع:</span>
      </div>
      <p style="margin: 0; font-size: 12.5pt; color: #1e3a8a; line-height: 1.85; text-align: right; font-weight: 500;">
        (الطلبات الموجهة بخصوص الفصل في الدعوى والمسائل القانونية ذات الصلة:...
      </p>
    </div>
    <p><br></p>
  `,
  section1Blue: `
    <div style="margin: 14px 0;">
      <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 6px;">
        <span style="background-color: #1d4ed8; color: #ffffff; width: 26px; height: 26px; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center; font-weight: bold; font-size: 12pt;">1</span>
        <span style="background-color: #dbeafe; color: #1e40af; padding: 3px 14px; border-radius: 6px; font-weight: bold; font-size: 12pt;">أولاً: في شأن الوقائع والطلبات:</span>
      </div>
      <ul style="margin: 4px 0 8px 0; padding-right: 24px; list-style-type: disc; color: #1e293b; font-size: 12.5pt; line-height: 1.85;">
        <li>بيان الوقائع والطلبات القانونية هنا...</li>
      </ul>
    </div>
    <p><br></p>
  `,
  section2Green: `
    <div style="margin: 14px 0;">
      <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 6px;">
        <span style="background-color: #15803d; color: #ffffff; width: 26px; height: 26px; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center; font-weight: bold; font-size: 12pt;">2</span>
        <span style="background-color: #dcfce7; color: #166534; padding: 3px 14px; border-radius: 6px; font-weight: bold; font-size: 12pt;">ثانياً: في شأن الفحص والتحري:</span>
      </div>
      <ul style="margin: 4px 0 8px 0; padding-right: 24px; list-style-type: disc; color: #1e293b; font-size: 12.5pt; line-height: 1.85;">
        <li>تكليف ذوي الخبرة المقررة وإعداد التقارير الفنية...</li>
      </ul>
    </div>
    <p><br></p>
  `,
  section3Purple: `
    <div style="margin: 14px 0;">
      <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 6px;">
        <span style="background-color: #7e22ce; color: #ffffff; width: 26px; height: 26px; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center; font-weight: bold; font-size: 12pt;">3</span>
        <span style="background-color: #f3e8ff; color: #6b21a8; padding: 3px 14px; border-radius: 6px; font-weight: bold; font-size: 12pt;">ثالثاً: فيما يتعلق بالمستندات والطلبات الإضافية:</span>
      </div>
      <ul style="margin: 4px 0 8px 0; padding-right: 24px; list-style-type: disc; color: #1e293b; font-size: 12.5pt; line-height: 1.85;">
        <li>إلزام المدعى عليه بتسليم الأصول والمستندات...</li>
      </ul>
    </div>
    <p><br></p>
  `,
  section4Orange: `
    <div style="margin: 14px 0;">
      <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 6px;">
        <span style="background-color: #ea580c; color: #ffffff; width: 26px; height: 26px; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center; font-weight: bold; font-size: 12pt;">4</span>
        <span style="background-color: #ffedd5; color: #9a3412; padding: 3px 14px; border-radius: 6px; font-weight: bold; font-size: 12pt;">رابعاً: في شأن الحكم والرسوم:</span>
      </div>
      <ul style="margin: 4px 0 8px 0; padding-right: 24px; list-style-type: disc; color: #1e293b; font-size: 12.5pt; line-height: 1.85;">
        <li>المطالبة بالحكم النهائي والرسوم وأتعاب المحاماة...</li>
      </ul>
    </div>
    <p><br></p>
  `,
  partiesCards: `
    <div style="display: flex; gap: 16px; margin: 18px 0;">
      <div style="flex: 1; background-color: #f8fafc; border: 1px solid #e2e8f0; border-radius: 10px; padding: 12px; box-shadow: 0 1px 3px rgba(0,0,0,0.04);">
        <div style="background-color: #dbeafe; color: #1e40af; padding: 4px 12px; border-radius: 6px; font-weight: bold; text-align: center; margin-bottom: 10px; font-size: 11.5pt;">
          مقدم الطلب / المدعي:
        </div>
        <div style="line-height: 1.9; font-size: 12pt; color: #1e293b; text-align: center;">
          <p style="margin: 2px 0;">[اسم المدعي الأول]</p>
          <p style="margin: 2px 0;">[اسم المدعي الثاني]</p>
        </div>
      </div>
      <div style="flex: 1; background-color: #f8fafc; border: 1px solid #e2e8f0; border-radius: 10px; padding: 12px; box-shadow: 0 1px 3px rgba(0,0,0,0.04);">
        <div style="background-color: #dbeafe; color: #1e40af; padding: 4px 12px; border-radius: 6px; font-weight: bold; text-align: center; margin-bottom: 10px; font-size: 11.5pt;">
          المحامي / وكيلاً ومفوضا
        </div>
        <div style="line-height: 1.85; font-size: 12pt; color: #1e293b; text-align: center;">
          <p style="margin: 2px 0;">المحامي الوكيل / ................................</p>
          <p style="margin: 2px 0;">التوقيع: .......................................</p>
        </div>
      </div>
    </div>
    <p><br></p>
  `,
  dottedLine: `
    <div style="border-top: 2px dotted #93c5fd; margin: 20px 0 16px 0;"></div>
    <p><br></p>
  `,
  courtHilya: `
    <div style="text-align: center; color: #b45309; font-size: 14pt; margin: 12px 0;">
      <span>◈</span>
      <span style="font-size: 16pt; color: #1e3a8a; margin: 0 4px;">❖</span>
      <span>◈</span>
    </div>
    <p><br></p>
  `,
  courtHeader: `
    <div style="text-align: center; margin-bottom: 22px;">
      <p style="font-size: 20pt; font-weight: bold; font-family: 'Amiri', serif; color: #0f172a; margin: 0 0 6px 0;">بسم الله الرحمن الرحيم</p>
      <h1 style="font-size: 22pt; font-weight: 700; font-family: 'Amiri', serif; color: #1e3a8a; margin: 0 0 10px 0;">أمام محكمة التمييز الإبتدائية</h1>
      <div style="display: flex; align-items: center; justify-content: center; gap: 8px; color: #b45309; font-size: 14pt; margin-bottom: 8px;">
        <span>◈</span>
        <span style="font-size: 16pt; color: #1e3a8a;">❖</span>
        <span>◈</span>
      </div>
    </div>
    <p><br></p>
  `,
  closingSignatures: `
    <div style="margin-top: 24px; border-top: 1.5px dotted #93c5fd; padding-top: 16px; text-align: center;">
      <p style="font-weight: bold; font-size: 13pt; color: #1e3a8a; margin: 6px 0 16px 0;">والله الموفق والمستعان وهو نعم المولى ونعم النصير ،،</p>
      <div style="display: flex; justify-content: space-between; gap: 20px; text-align: center; margin-top: 16px;">
        <div style="flex: 1; border: 1px dashed #cbd5e1; border-radius: 8px; padding: 12px; background: #f8fafc;">
          <div style="font-weight: bold; font-size: 12pt; color: #1e293b;">مقدمو الطلب / المدعون</div>
          <div style="height: 45px; display: flex; align-items: center; justify-content: center; color: #94a3b8; font-size: 11pt;">(البصمات والتوقيعات)</div>
          <div style="font-size: 11pt; color: #64748b;">تحريراً في: ___ / ___ / 1446هـ</div>
        </div>
        <div style="flex: 1; border: 1px dashed #cbd5e1; border-radius: 8px; padding: 12px; background: #f8fafc;">
          <div style="font-weight: bold; font-size: 12pt; color: #1e293b;">المحامي الوكيل والمفوض</div>
          <div style="height: 45px; display: flex; align-items: center; justify-content: center; color: #94a3b8; font-size: 11pt;">(التوقيع والختم المعتمد)</div>
          <div style="font-size: 11pt; color: #64748b;">رقم القيد النقابي: ____________</div>
        </div>
      </div>
    </div>
    <p><br></p>
  `,
  page2FullContinuation: `
    <div class="word-page-break" contenteditable="false" data-manual="true" data-page-break="manual" style="page-break-after: always; break-after: page; height: 0px; margin: 0px; padding: 0px; border: none; overflow: hidden; display: block;"></div>
    <div style="text-align: right; margin-bottom: 20px; padding-top: 10px;">
      <span style="background-color: #065f46; color: #ffffff; padding: 6px 24px; border-radius: 20px; font-weight: bold; font-size: 13pt; display: inline-flex; align-items: center; gap: 8px; box-shadow: 0 2px 6px rgba(6, 95, 70, 0.2);">
        <span>🌿</span>
        <span>تابع موضوع الدعوى</span>
        <span>🌿</span>
      </span>
    </div>
    <div style="margin-bottom: 18px;">
      <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 8px;">
        <span style="background-color: #15803d; color: #ffffff; width: 26px; height: 26px; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center; font-weight: bold; font-size: 12pt; flex-shrink: 0;">5</span>
        <span style="background-color: #dcfce7; color: #166534; padding: 4px 14px; border-radius: 6px; font-weight: bold; font-size: 12.5pt;">خامساً: في شأن المرافعات والإجراءات:</span>
      </div>
      <ul style="margin: 4px 0 8px 0; padding-right: 24px; list-style-type: disc; color: #1e293b; font-size: 12.5pt; line-height: 1.9;">
        <li style="margin-bottom: 5px;">الالتزام بمواعيد الجلسات المحددة من المحكمة الموقرة.</li>
        <li style="margin-bottom: 5px;">تقديم كافة المستندات والمذكرات قبل موعد الجلسة بوقت كافٍ.</li>
        <li style="margin-bottom: 5px;">تمكين الخصوم من الاطلاع على ملف الدعوى وفقاً للنظم المقررة.</li>
      </ul>
    </div>
    <div style="margin-bottom: 18px;">
      <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 8px;">
        <span style="background-color: #7e22ce; color: #ffffff; width: 26px; height: 26px; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center; font-weight: bold; font-size: 12pt; flex-shrink: 0;">6</span>
        <span style="background-color: #f3e8ff; color: #6b21a8; padding: 4px 14px; border-radius: 6px; font-weight: bold; font-size: 12.5pt;">سادساً: في شأن التعويضات والطلبات المستقبلية:</span>
      </div>
      <ul style="margin: 4px 0 8px 0; padding-right: 24px; list-style-type: disc; color: #1e293b; font-size: 12.5pt; line-height: 1.9;">
        <li style="margin-bottom: 5px;">المطالبة بإحالة الدعوى إلى الجهة المختصة لتقدير التعويضات الجابرة للضرر.</li>
        <li style="margin-bottom: 5px;">احتساب الفوائد القانونية ومصروفات التقاضي من تاريخ المطالبة.</li>
      </ul>
    </div>
    <div style="margin-bottom: 24px;">
      <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 8px;">
        <span style="background-color: #0284c7; color: #ffffff; width: 26px; height: 26px; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center; font-weight: bold; font-size: 12pt; flex-shrink: 0;">7</span>
        <span style="background-color: #e0f2fe; color: #0369a1; padding: 4px 14px; border-radius: 6px; font-weight: bold; font-size: 12.5pt;">سابعاً: ما يستجد من طلبات:</span>
      </div>
      <ul style="margin: 4px 0 8px 0; padding-right: 24px; list-style-type: disc; color: #1e293b; font-size: 12.5pt; line-height: 1.9;">
        <li style="margin-bottom: 5px;">إضافة أي طلبات موضوعية أو إجرائية أخرى تراها المحكمة محققة للعدالة.</li>
      </ul>
    </div>
    <div style="margin-top: 24px; border-top: 1.5px dotted #93c5fd; padding-top: 16px; text-align: center;">
      <p style="font-weight: bold; font-size: 13pt; color: #1e3a8a; margin: 6px 0 16px 0;">والله الموفق والمستعان وهو نعم المولى ونعم النصير ،،</p>
      <div style="display: flex; justify-content: space-between; gap: 20px; text-align: center; margin-top: 16px;">
        <div style="flex: 1; border: 1px dashed #cbd5e1; border-radius: 8px; padding: 12px; background: #f8fafc;">
          <div style="font-weight: bold; font-size: 12pt; color: #1e293b;">مقدمو الطلب / المدعون</div>
          <div style="height: 45px; display: flex; align-items: center; justify-content: center; color: #94a3b8; font-size: 11pt;">(البصمات والتوقيعات)</div>
          <div style="font-size: 11pt; color: #64748b;">تحريراً في: ___ / ___ / 1446هـ</div>
        </div>
        <div style="flex: 1; border: 1px dashed #cbd5e1; border-radius: 8px; padding: 12px; background: #f8fafc;">
          <div style="font-weight: bold; font-size: 12pt; color: #1e293b;">المحامي الوكيل والمفوض</div>
          <div style="height: 45px; display: flex; align-items: center; justify-content: center; color: #94a3b8; font-size: 11pt;">(التوقيع والختم المعتمد)</div>
          <div style="font-size: 11pt; color: #64748b;">رقم القيد النقابي: ____________</div>
        </div>
      </div>
    </div>
    <p><br></p>
  `
};

export const generateCustomLegalSectionHtml = (num: string, title: string, colorHex: string = '#1d4ed8'): string => {
  return `
    <div style="margin: 14px 0;">
      <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 6px;">
        <span style="background-color: ${colorHex}; color: #ffffff; width: 26px; height: 26px; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center; font-weight: bold; font-size: 12pt; flex-shrink: 0;">${num}</span>
        <span style="background-color: ${colorHex}18; color: ${colorHex}; border: 1px solid ${colorHex}33; padding: 3px 14px; border-radius: 6px; font-weight: bold; font-size: 12pt;">${title}</span>
      </div>
      <ul style="margin: 4px 0 8px 0; padding-right: 24px; list-style-type: disc; color: #1e293b; font-size: 12.5pt; line-height: 1.85;">
        <li style="margin-bottom: 4px;">أدخل تفاصيل هذا البند هنا...</li>
      </ul>
    </div>
    <p><br></p>
  `;
};

export const INITIAL_WORD_DOCUMENT: WordDocumentState = {
  ...initialDocumentState,
  title: 'عريضة_الرد_والمرافعة_الختامية_القضية_42.docx',
  fontFamily: "'Amiri', serif",
  fontSize: 14,
  fontWeight: '400',
  isBold: false,
  isItalic: false,
  isUnderline: false,
  isStrike: false,
  isSubscript: false,
  isSuperscript: false,
  textColor: '#000000',
  highlightColor: 'transparent',
  textAlign: 'right',
  lineSpacing: 1.15,
  linesPerPage: 44,
  paragraphSpacingBefore: 0,
  paragraphSpacingAfter: 2,
  firstLineIndent: 0,
  wordSpacing: 0,
  wordSpacingUnit: 'px',
  letterSpacing: 0,
  letterSpacingUnit: 'px',
  spellCheckEnabled: true,
  direction: 'rtl',
  margins: 'minimum',
  orientation: 'portrait',
  paperSize: 'A4',
  viewLayoutMode: 'paginated',
  showPageBreaks: true,
  columns: 1,
  zoom: 100,
  showRuler: true,
  showBorders: false,
  borderStyle: 'none',
  pageBorderStyle: 'none',
  borderColor: '#000000',
  borderWidth: 2.5,
  pageLineStyle: 'none',
  pageLineColor: '#93c5fd',
  pageLineSpacing: 28,
  pageLineMarginRule: false,
  pageLineOpacity: 0.78,
  isReadingMode: false,
  showHeader: false,
  showFooter: false,
  headerText: 'عريضة رد ومرافعة ختامية شاملة - القضية المدنية رقم (42) لسنة 1442هـ',
  footerText: '',
  pageNumbering: {
    enabled: false,
    position: 'bottom-center',
    format: 'page_x_of_y',
  },
  contentHtml: COURT_APPEAL_MEMO_HTML,
};

export const INITIAL_EXCEL_SHEETS: ExcelSheet[] = [
  {
    id: 'sheet-1',
    name: 'حصر التركات والمطالبات',
    rowCount: 45,
    colCount: 16,
    freezeRow: 1,
    freezeCol: 2,
    colWidths: {
      A: 54,
      B: 415,
      C: 195,
      D: 175,
      E: 180,
      F: 195,
    },
    data: {
      // Row 1 - Header
      'A1': { value: 'م', bold: true, align: 'center', bg: '#dcfce7', color: '#14532d' },
      'B1': { value: 'بيان المطالبة / الدين الشرعي', bold: true, align: 'center', bg: '#dcfce7', color: '#14532d' },
      'C1': { value: 'المستحق له', bold: true, align: 'center', bg: '#dcfce7', color: '#14532d' },
      'D1': { value: 'المبلغ المقدر (ريال)', bold: true, align: 'center', bg: '#dcfce7', color: '#14532d' },
      'E1': { value: 'الذهب (جرام عيار 21)', bold: true, align: 'center', bg: '#dcfce7', color: '#14532d' },
      'F1': { value: 'حالة التوثيق', bold: true, align: 'center', bg: '#dcfce7', color: '#14532d' },

      // Row 2
      'A2': { value: '1', align: 'center' },
      'B2': { value: 'قرضة ذهب بذمة المورث لزوجته', align: 'right' },
      'C2': { value: 'والدتنا نبات عبد الله', align: 'center' },
      'D2': { value: '2775500', format: 'currency_yer', align: 'center' },
      'E2': { value: '45.50', format: 'number', align: 'center' },
      'F2': { value: 'مثبت بإقرار الورثة', align: 'center' },

      // Row 3
      'A3': { value: '2', align: 'center' },
      'B3': { value: 'المهر المؤخر بذمة المورث', align: 'right' },
      'C3': { value: 'الزوجة نبات عبد الله', align: 'center' },
      'D3': { value: '500000', format: 'currency_yer', align: 'center' },
      'E3': { value: '0.00', format: 'number', align: 'center' },
      'F3': { value: 'حجة نكاح شرعي', align: 'center' },

      // Row 4
      'A4': { value: '3', align: 'center' },
      'B4': { value: 'تكاليف علاج المورث والدفن', align: 'right' },
      'C4': { value: 'مناف وإخوانه المدعيين', align: 'center' },
      'D4': { value: '1800000', format: 'currency_yer', align: 'center' },
      'E4': { value: '0.00', format: 'number', align: 'center' },
      'F4': { value: 'سندات ومصروفات', align: 'center' },

      // Row 5
      'A5': { value: '4', align: 'center' },
      'B5': { value: 'تكاليف زواج القاصر أسوة بالمدعى عليه', align: 'right' },
      'C5': { value: 'الابن القاصر', align: 'center' },
      'D5': { value: '3000000', format: 'currency_yer', align: 'center' },
      'E5': { value: '0.00', format: 'number', align: 'center' },
      'F5': { value: 'تقدير عرفي وقضائي', align: 'center' },

      // Row 6
      'A6': { value: '5', align: 'center' },
      'B6': { value: 'مبالغ مالية نقدية وعينية وذهب واسلحة مسلمة بيد المدعى عليه من المدعيين', align: 'right' },
      'C6': { value: 'جميع الورثة المدعيين', align: 'center' },
      'D6': { value: '2850000', format: 'currency_yer', align: 'center' },
      'E6': { value: '0.00', format: 'number', align: 'center' },
      'F6': { value: 'بصائر ومحررات معتمدة', align: 'center' },

      // Row 7
      'A7': { value: '6', align: 'center' },
      'B7': { value: 'مخاسير وأتعاب المحاماة والتقاضي', align: 'right' },
      'C7': { value: 'جميع الورثة المدعيين', align: 'center' },
      'D7': { value: '3000000', format: 'currency_yer', align: 'center' },
      'E7': { value: '0.00', format: 'number', align: 'center' },
      'F7': { value: 'تقدير عرفي وقضائي', align: 'center' },

      // Row 8 - Totals
      'A8': { value: '∑', bold: true, align: 'center', bg: '#fef08a', color: '#0f172a' },
      'B8': { value: 'إجمالي المبالغ والذهب الواجب إخراجها', bold: true, align: 'center', bg: '#fef08a', color: '#0f172a' },
      'C8': { value: '-', bold: true, align: 'center', bg: '#fef08a', color: '#0f172a' },
      'D8': { value: '', formula: '=SUM(D2:D7)', bold: true, format: 'currency_yer', align: 'center', bg: '#fef08a', color: '#0f172a' },
      'E8': { value: '', formula: '=SUM(E2:E7)', bold: true, format: 'number', align: 'center', bg: '#fef08a', color: '#0f172a' },
      'F8': { value: 'معتمد للحسم قبل القسمة', bold: true, align: 'center', bg: '#fef08a', color: '#0f172a' },
    }
  },
  {
    id: 'sheet-2',
    name: 'بيان المصاريف والتوثيق',
    rowCount: 30,
    colCount: 12,
    colWidths: {
      A: 64,
      B: 280,
      C: 175,
      D: 210,
    },
    data: {
      'A1': { value: 'م', bold: true, align: 'center', bg: '#0284c7', color: '#ffffff' },
      'B1': { value: 'البند', bold: true, align: 'center', bg: '#0369a1', color: '#ffffff' },
      'C1': { value: 'القيمة التقديرية', bold: true, align: 'center', bg: '#0369a1', color: '#ffffff' },
      'D1': { value: 'الملاحظات', bold: true, align: 'center', bg: '#0369a1', color: '#ffffff' },

      'A2': { value: '1', align: 'center' },
      'B2': { value: 'رسوم المحكمة والتوثيق', align: 'right' },
      'C2': { value: '150000', format: 'currency_yer', align: 'center' },
      'D2': { value: 'سند رسمي', align: 'right' },

      'A3': { value: '2', align: 'center' },
      'B3': { value: 'أتعاب الخبير العدلي الهندسي', align: 'right' },
      'C3': { value: '200000', format: 'currency_yer', align: 'center' },
      'D3': { value: 'مخططات مساحية', align: 'right' },

      'A4': { value: 'المجموع', bold: true, align: 'center', bg: '#bae6fd' },
      'B4': { value: 'إجمالي الرسوم التقديرية', bold: true, align: 'right', bg: '#bae6fd' },
      'C4': { value: '', formula: '=SUM(C2:C3)', bold: true, format: 'currency_yer', align: 'center', bg: '#bae6fd' },
      'D4': { value: '', bg: '#bae6fd' },
    }
  }
];

export const INITIAL_EXCEL_STATE: ExcelState = {
  title: 'حصر_التركات_والمطالبات.xlsx',
  sheets: INITIAL_EXCEL_SHEETS,
  activeSheetId: 'sheet-1',
  selectedCell: 'B2',
  isEditing: false,
  formulaInput: '',
  zoom: 100,
};

// Aliases for convenience
export const initialWordDocument = INITIAL_WORD_DOCUMENT;
export const initialExcelData = INITIAL_EXCEL_STATE;
