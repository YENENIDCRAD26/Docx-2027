export interface EditorPage {
  id: string;
  pageNumber: number;
  content: string;
}

const ARABIC_INDIC_DIGITS = ['٠', '١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩'];

export const toArabicDigits = (num: number): string => {
  return String(num)
    .split('')
    .map((ch) => {
      const code = ch.charCodeAt(0) - 48;
      return code >= 0 && code <= 9 ? ARABIC_INDIC_DIGITS[code] : ch;
    })
    .join('');
};

export const DEFAULT_PAGE_BREAK_HTML =
  '<div class="word-page-break page-break w-full select-none" contenteditable="false" data-page-break="auto" role="separator" aria-label="فاصل صفحات متصل" style="display: block; break-after: page; page-break-after: always; clear: both; height: 0px; min-height: 0px; max-height: 0px; margin: 0px; padding: 0px; border: none; user-select: none; pointer-events: none; overflow: hidden;"></div>';

export const DEFAULT_INITIAL_PAGES: EditorPage[] = [
  {
    id: 'page-1',
    pageNumber: 1,
    content: `
      <div dir="rtl" style="text-align: center; font-weight: bold; font-size: 16pt; margin-bottom: 4px; line-height: 1.4;">بِسْمِ اللَّهِ الرَّحْمَنِ الرَّحِيمِ</div>
      <div dir="rtl" style="text-align: center; font-weight: bold; font-size: 13.5pt; margin-bottom: 12px; line-height: 1.4;">أمام محكمة القفر الابتدائية</div>

      <div dir="rtl" style="text-align: right; font-weight: bold; margin-bottom: 3px;">المدعون:</div>
      <div dir="rtl" style="text-align: right; margin-bottom: 6px;">نبات عبدالله فارع الرصاص (الأم) وبقية الورثة المذكورين سلفاً. عنهم وعن نفسه وكيلهم : المحامي/ مناف مسعد غلاب.</div>

      <div dir="rtl" style="text-align: right; font-weight: bold; margin-bottom: 6px;">المدعى عليه: <span style="font-weight: normal;">أنس مسعد محمد راجح غلاب.</span></div>

      <div dir="rtl" style="text-align: right; font-weight: bold; margin: 8px 0 4px 0;">فضيلة القاضي العلامة/ رئيس محكمة القفر الابتدائية ................................................. الأكرم</div>
      <div dir="rtl" style="text-align: center; font-weight: bold; margin-bottom: 8px;">تحية طيبة وبعد،،،</div>

      <div dir="rtl" style="text-align: right; margin-bottom: 8px;">
        <span style="font-weight: bold;">الموضوع:</span> لائحة حصر المطالبات وإثبات خيانة الأمانة والعقوق، مع طلب مستعجل بالحجز التحفظي والمنع من التصرف قبل القسمة.
      </div>

      <div dir="rtl" style="text-align: right; margin-bottom: 8px;">
        بإيجاز واختصار، نتقدم لعدالتكم بهذه اللائحة المقترنة بالطلب المستعجل لحماية التركة وفصل الحقوق الثابتة شرعاً وقانوناً قبل الشروع في فصول القسمة، وذلك وفقاً للآتي:
      </div>

      <div dir="rtl" style="text-align: right; font-weight: bold; margin: 10px 0 5px 0;">أولاً: المبررات القانونية للطلب المستعجل (معادلة الخطر الداهم):</div>
      <div dir="rtl" style="text-align: right; margin-bottom: 6px; padding-right: 12px;">
        1. <span style="font-weight: bold;">نزع الحماية عن المكتسبات المقيدة غشاً:</span> إن كافة العقارات والأراضي (وفي مقدمتها نصيب العم يحيى في المنزل القديم، وما شمله جدول الحصر) هي "مكتسبات مقيدة باسم المدعى عليه الشخصي غشاً وتدليساً". وتواجد اسمه في البصائر ليس دليلاً على الملكية، بل هو "أداة جريمة مدنية" استغل فيها ثقة والدته وإخوانه بعد أن تسلم أثمان الشراء منهم عداً ونقداً دون أن يساهم بفلس واحد، وبإقرار الأم وجميع الورثة، مما يوجب تجميدها فوراً.
      </div>
      <div dir="rtl" style="text-align: right; margin-bottom: 8px; padding-right: 12px;">
        2. <span style="font-weight: bold;">تفكيك ثغرة "التصرف بظاهر المستندات":</span> يملك المدعى عليه حالياً "قدرة ظاهرية" خطيرة تمكنه من خداع الأمناء الشرعيين ومكتب السجل العقاري للبيع أو الرهن بناءً على ظاهر الأوراق المكتوبة باسمه. ولأن منعه وحده قد لا يكفي إذا قرر البيع خفية، فإن الضرورة تقتضي إصدار أوامر موازية ومباشرة للجهات الرسمية والأمناء لكبح هذا الخطر.
      </div>

      <div dir="rtl" style="text-align: right; font-weight: bold; margin: 10px 0 5px 0;">ثانياً: الديون العينية الممتازة بحق الوالدة والتركة:</div>
      <div dir="rtl" style="text-align: right; margin-bottom: 5px; padding-right: 12px;">
        إلزام المدعى عليه والتركة فوراً بتسليم الدين العيني للأم (نبات عبدالله الرصاص) ومقداره (45.5 جرام) ذهب عيار (21)، المقترض من المورث لشراء نصيب العم يحيى في المنزل القديم.
      </div>
      <div dir="rtl" style="text-align: right; margin-bottom: 8px; padding-right: 12px;">
        إخراج مبلغ (1,500,000 ريال) مقابل تكاليف علاج المورث، ومبلغ (300,000 ريال) مقابل مخاسير الدفن.
      </div>

      <div dir="rtl" style="text-align: right; font-weight: bold; margin: 10px 0 5px 0;">ثالثاً: حماية حقوق القاصر والمساواة الشرعية:</div>
      <div dir="rtl" style="text-align: right; margin-bottom: 4px; padding-right: 12px;">
        إلزام المدعى عليه والتركة بتوفير مبلغ (3,000,000 ريال) لتكاليف زواج الأخ القاصر، أسوة بالمدعى عليه الذي استأثر بذات المبلغ لزواجه دون المساهمة فيه وتغطية الورثة لـ 40% منه و60% من بيع الجنبية.
      </div>
    `.trim(),
  },
  {
    id: 'page-2',
    pageNumber: 2,
    content: `
      <div dir="rtl" style="text-align: right; font-weight: bold; margin: 0 0 6px 0;">رابعاً: تسليم البصائر والمنقولات المغتصبة بحوزة المدعى عليه:</div>
      <div dir="rtl" style="text-align: right; margin-bottom: 5px; padding-right: 12px;">
        إلزام المدعى عليه إلزاماً صارماً بتسليم أصول البصائر والمحررات الخاصة بالعقارات والمكتسبات لإعادتها باسم التركة.
      </div>
      <div dir="rtl" style="text-align: right; margin-bottom: 5px; padding-right: 12px;">
        إلزام المدعى عليه بالرد والتسليم الفوري للمقتنيات التالية:
      </div>
      <div dir="rtl" style="text-align: right; margin-bottom: 4px; padding-right: 22px;">- 3 بنادق كلاشنكوف: (عطفة روسي رقم 11 - كرسي روسي - رجل ألماني).</div>
      <div dir="rtl" style="text-align: right; margin-bottom: 4px; padding-right: 22px;">- 5 رؤوس أبقار مخيرة (شاملة البقرة المنهوبة ليلاً).</div>
      <div dir="rtl" style="text-align: right; margin-bottom: 4px; padding-right: 22px;">- 4 اسطوانات غاز منزلي.</div>
      <div dir="rtl" style="text-align: right; margin-bottom: 10px; padding-right: 22px;">- كافة الأصول والمنقولات والمبالغ النقدية والعينية الواردة في جدول الحصر المرفق.</div>

      <div dir="rtl" style="text-align: right; font-weight: bold; margin: 10px 0 6px 0;">خامساً: الطلبات الختامية القطعية:</div>
      <div dir="rtl" style="text-align: right; margin-bottom: 5px; padding-right: 12px;">
        وبصفة مستعجلة وولائية: إيقاع الحجز التحفظي الفوري على كافة الأراضي والمكتسبات والعقارات المقيدة باسم المدعى عليه حيلة وتدليساً (بما فيها نصيب العم يحيى في المنزل القديم وما ورد بجدول الحصر)، وإصدار أمر قضائي موازٍ ومباشر موجه لمكتب السجل العقاري والأمناء الشرعيين بحظر توثيق أو تسجيل أي تصرف ناقل للملكية صادراً عنه.
      </div>
      <div dir="rtl" style="text-align: right; margin-bottom: 5px; padding-right: 12px;">
        إلزام المدعى عليه برد وتسليم كافة المبالغ، الذهب، البصائر، والمنقولات الموضحة أعلاه إلى الوالدة والورثة قبل فتح إجراءات القسمة.
      </div>
      <div dir="rtl" style="text-align: right; margin-bottom: 5px; padding-right: 12px;">
        ندب لجنة خبرة محاسبية وفنية لحصر التركة والتحري عن ذمة المدعى عليه وتقديم تقريرها خلال 30 يوماً.
      </div>
      <div dir="rtl" style="text-align: right; margin-bottom: 5px; padding-right: 12px;">
        إلزام المدعى عليه بدفع (3,000,000 ريال) تعويضاً عن الأضرار ومخاسير التقاضي وأتعاب المحاماة منذ 2019م.
      </div>
      <div dir="rtl" style="text-align: right; margin-bottom: 10px; padding-right: 12px;">
        الحكم بفسخ أي تصرفات قانونية قام بها المدعى عليه على أموال التركة، وتطبيق العقوبات التعزيرية عليه جزاء عقوقه وخيانته للأمانة.
      </div>

      <div dir="rtl" style="text-align: center; font-weight: bold; margin: 12px 0 6px 0;">نتمسك بكافة حقوقنا المشروعة السابقة واللاحقة.</div>
      <div dir="rtl" style="text-align: right; font-weight: bold; margin-bottom: 14px;">ودمتم سنداً وعوناً للحق،،،</div>

      <div dir="rtl" style="text-align: right; font-weight: bold; margin-bottom: 4px;">عن المدعين/ وكيلهم المفوض:</div>
      <div dir="rtl" style="text-align: right; font-weight: bold; margin-bottom: 8px;">المحامي / مناف مسعد غلاب.</div>
      <div dir="rtl" style="text-align: right; margin-bottom: 4px;">التوقيع: .........................</div>
      <div dir="rtl" style="text-align: right;">التاريخ: ..... / ..... / 2026م.</div>
    `.trim(),
  },
];

export const buildDefaultDocumentHtml = (pageBreakHtml: string = DEFAULT_PAGE_BREAK_HTML): string => {
  return DEFAULT_INITIAL_PAGES.map((page) => page.content).join(pageBreakHtml);
};
