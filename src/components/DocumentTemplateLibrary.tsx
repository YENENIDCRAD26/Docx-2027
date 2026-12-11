import React, { useState } from 'react';
import { 
  X, 
  FileText, 
  Briefcase, 
  Award, 
  TrendingUp, 
  CheckSquare, 
  Scale, 
  FileCheck2, 
  Palette, 
  Check, 
  Sparkles, 
  ArrowLeft,
  DollarSign
} from 'lucide-react';
import { WordDocumentState } from '../types';
import {
  LEGAL_CLOSING_DESCRIPTION,
  LEGAL_CLOSING_DOC_FILENAME,
  LEGAL_CLOSING_PLEADINGS_HTML,
  LEGAL_CLOSING_TEMPLATE_ID,
  LEGAL_CLOSING_TEMPLATE_TITLE,
} from '../data/legalClosingPleadingsTemplate';

export interface DocumentTemplateItem {
  id: string;
  title: string;
  category: 'سيرة ذاتية' | 'خطابات ومراسلات' | 'تقارير مالية وأعمال' | 'قانوني وإداري';
  description: string;
  badge: string;
  icon: React.ComponentType<{ className?: string }>;
  accentColor: string;
  fontFamily: string;
  fontSize: number;
  textColor: string;
  lineSpacing: number;
  firstLineIndent?: number;
  paragraphSpacingBefore?: number;
  paragraphSpacingAfter?: number;
  margins?: 'normal' | 'narrow' | 'wide' | 'moderate' | 'minimum' | 'fine_02' | 'custom';
  contentHtml: string;
  headerText?: string;
  footerText?: string;
}

export const DOCUMENT_TEMPLATES: DocumentTemplateItem[] = [
  {
    id: LEGAL_CLOSING_TEMPLATE_ID,
    title: LEGAL_CLOSING_TEMPLATE_TITLE,
    category: 'قانوني وإداري',
    description: LEGAL_CLOSING_DESCRIPTION,
    badge: 'قالب مخصص • 7 صفحات A4',
    icon: Scale,
    accentColor: '#b45309',
    fontFamily: "'Amiri', 'Traditional Arabic', serif",
    fontSize: 13.5,
    textColor: '#0f172a',
    lineSpacing: 1.65,
    firstLineIndent: 0,
    paragraphSpacingBefore: 2,
    paragraphSpacingAfter: 4,
    margins: 'narrow',
    headerText: '',
    footerText: '',
    contentHtml: LEGAL_CLOSING_PLEADINGS_HTML,
  },
  // 1. السيرة الذاتية المهنية (CV)
  {
    id: 'professional_cv',
    title: 'سيرة ذاتية مهنية حديثة (Modern Resume)',
    category: 'سيرة ذاتية',
    description: 'قالب سيرة ذاتية متناسق ومتقن للمحترفين والمهندسين والمدراء، مع أقسام واضحة للمهارات والخبرات.',
    badge: 'سيرة ذاتية',
    icon: Briefcase,
    accentColor: '#1e3a8a',
    fontFamily: 'Cairo, sans-serif',
    fontSize: 13,
    textColor: '#1e293b',
    lineSpacing: 1.6,
    firstLineIndent: 0,
    paragraphSpacingBefore: 2,
    paragraphSpacingAfter: 6,
    margins: 'normal',
    headerText: 'السيرة الذاتية المهنية | 2026',
    footerText: 'الصفحة رقم {PAGE}',
    contentHtml: `
      <div style="text-align: center; border-bottom: 2px solid #2563eb; padding-bottom: 12px; margin-bottom: 20px;">
        <h1 style="color: #1e3a8a; margin: 0; font-size: 20pt; font-weight: bold;">أحمد عبد الله المنصوري</h1>
        <p style="color: #475569; margin: 6px 0 0 0; font-size: 11pt;">
          مهندس برمجيات ونظم معلومات أول | هاتف: +967 771 234 567 | البريد: ahmed.mansoori@example.com
        </p>
      </div>

      <h3 style="color: #1e3a8a; border-right: 4px solid #2563eb; padding-right: 8px; margin: 14px 0 8px 0; font-size: 13pt;">الملخص المهني</h3>
      <p style="text-align: justify; margin: 0 0 14px 0;">
        خبير تقني متمرس في بناء الحلول البرمجية المتكاملة والأنظمة المؤسسية مع أكثر من 7 سنوات من الخبرة في قيادة الفرق وتطوير المنصات السحابية وقواعد البيانات الضخمة.
      </p>

      <h3 style="color: #1e3a8a; border-right: 4px solid #2563eb; padding-right: 8px; margin: 14px 0 8px 0; font-size: 13pt;">الخبرات العملية</h3>
      <div style="margin-bottom: 12px;">
        <div style="display: flex; justify-content: space-between; font-weight: bold; color: #0f172a;">
          <span>قائد فريق التطوير البرمجي — شركة الحلول التقنية المتقدمة</span>
          <span style="color: #64748b; font-size: 10pt;">2021 — حتى الآن</span>
        </div>
        <ul style="margin: 6px 0 0 20px; padding: 0;">
          <li>إدارة بنية المشاريع السحابية وتحسين الأداء بنسبة 40%.</li>
          <li>الإشراف المباشر على فريق مكون من 8 مطورين وتطبيق منهجيات Agile/Scrum.</li>
        </ul>
      </div>

      <div style="margin-bottom: 12px;">
        <div style="display: flex; justify-content: space-between; font-weight: bold; color: #0f172a;">
          <span>مهندس نظم وبرمجيات — مؤسسة الريادة الرقمية</span>
          <span style="color: #64748b; font-size: 10pt;">2018 — 2021</span>
        </div>
        <ul style="margin: 6px 0 0 20px; padding: 0;">
          <li>تطوير بوابات الدفع الإلكتروني وتكامل الأنظمة المصرفية.</li>
        </ul>
      </div>

      <h3 style="color: #1e3a8a; border-right: 4px solid #2563eb; padding-right: 8px; margin: 14px 0 8px 0; font-size: 13pt;">المؤهلات العلمية</h3>
      <p style="margin: 0;">
        <strong>بكالوريوس هندسة البرمجيات ونظم المعلومات</strong> — جامعة الملك فهد / جامعة صنعاء (مرتبة الشرف الأولى، 2014 — 2018)
      </p>

      <h3 style="color: #1e3a8a; border-right: 4px solid #2563eb; padding-right: 8px; margin: 14px 0 8px 0; font-size: 13pt;">المهارات التقنية واللغات</h3>
      <p style="margin: 0;">
        • اللغات البرمجية: TypeScript, React, Node.js, Python, PostgreSQL, Flutter.<br>
        • اللغات: العربية (اللغة الأم)، الإنجليزية (إتقان مهني كامل).
      </p>
    `
  },

  // 2. خطاب طلب رسمي (Formal Request Letter)
  {
    id: 'request_letter',
    title: 'خطاب طلب ومراسلة رسمية (Official Request Letter)',
    category: 'خطابات ومراسلات',
    description: 'خطاب طلب رسمي متكامل مع ترويسة جهة، موضوع، تحية، متن الطلب، وتوقيعات معتمدة.',
    badge: 'خطاب طلب',
    icon: FileText,
    accentColor: '#047857',
    fontFamily: "'Amiri', serif",
    fontSize: 15,
    textColor: '#0f172a',
    lineSpacing: 1.8,
    firstLineIndent: 1.2,
    paragraphSpacingBefore: 4,
    paragraphSpacingAfter: 8,
    margins: 'normal',
    headerText: 'خطاب رسمي صادر — معاملة إدارية',
    footerText: 'سري وخاص بالجهة المعنية',
    contentHtml: `
      <div style="display: flex; justify-content: space-between; align-items: flex-start; margin-bottom: 24px; font-weight: bold; font-family: 'Amiri', serif;">
        <div style="text-align: right;">
          <p style="margin: 0; font-size: 13pt;">بسم الله الرحمن الرحيم</p>
          <p style="margin: 4px 0 0 0;">المملكة العربية السعودية / الجمهورية اليمنية</p>
          <p style="margin: 2px 0 0 0; color: #475569;">المرجع: ط-ل-ب / 2026 / 884</p>
        </div>
        <div style="text-align: left;">
          <p style="margin: 0;">التاريخ: ${new Date().toLocaleDateString('ar-SA')}</p>
          <p style="margin: 2px 0 0 0;">الموافق: ${new Date().toLocaleDateString('en-GB')}</p>
        </div>
      </div>

      <div style="text-align: center; margin: 26px 0;">
        <h2 style="margin: 0; color: #065f46; font-size: 16pt;">سعادة الأستاذ الفاضل / مدير عام الشؤون المالية والإدارية &nbsp;&nbsp;&nbsp;&nbsp; سلمه الله</h2>
        <p style="margin: 8px 0; font-size: 14pt; font-weight: bold;">السلام عليكم ورحمة الله وبركاته، وبعد،،،</p>
      </div>

      <div style="background-color: #f0fdf4; border-right: 4px solid #16a34a; padding: 10px 14px; margin-bottom: 20px; font-weight: bold; color: #166534;">
        الموضوع: طلب الموافقة على اعتماد وتفعيل الميزانية التشغيلية للفصل القادم
      </div>

      <p style="text-align: justify; text-indent: 1.2cm; line-height: 2;">
        يطيب لنا في البداية أن نرفع لسعادتكم أسمى آيات التقدير والامتنان على جهودكم الملموسة في دعم مسيرة العمل ورفع كفاءة الأداء المؤسسي.
      </p>

      <p style="text-align: justify; text-indent: 1.2cm; line-height: 2;">
        وبالإشارة إلى الموضوع أعلاه، ونظراً لتوسيع نطاق الخدمات وتحديث البنية التقنية المطلوبة للمشروع الجديد، نرفع لسعادتكم هذا الطلب للنظر والتكرم بالتوجيه بالموافقة على اعتماد بنود المصروفات المرفقة وتسهيل الإجراءات التنفيذية اللازمة وفقاً للائحة المعتمدة.
      </p>

      <p style="text-align: justify; text-indent: 1.2cm; line-height: 2;">
        شاكرين ومقدرين لسعادتكم حسن التعاون والاهتمام الدائم.
      </p>

      <div style="margin-top: 50px; text-align: left; padding-left: 40px; font-family: 'Amiri', serif;">
        <p style="margin: 0; font-weight: bold; font-size: 14pt;">وتفضلوا بقبول فائق الاحترام والتقدير،،،</p>
        <br><br>
        <p style="margin: 0; font-weight: bold; font-size: 13pt;">مقدم الطلب / المهندس المسؤول</p>
        <p style="margin: 2px 0 0 0; color: #64748b;">(التوقيع والختم المعتمد)</p>
      </div>
    `
  },

  // 3. تقرير مالي وميزانية أعمال (Financial & Business Report)
  {
    id: 'financial_report',
    title: 'تقرير مالي ومؤشرات أداء الأعمال (Financial Report)',
    category: 'تقارير مالية وأعمال',
    description: 'تقرير مالي سنوي وربع سنوي منظم يحتوي على ملخص الإيرادات، التكاليف، وصافي الأرباح مع جداول مالية مدققة.',
    badge: 'تقرير مالي',
    icon: TrendingUp,
    accentColor: '#b45309',
    fontFamily: 'Cairo, sans-serif',
    fontSize: 13,
    textColor: '#0f172a',
    lineSpacing: 1.5,
    firstLineIndent: 0,
    paragraphSpacingBefore: 3,
    paragraphSpacingAfter: 8,
    margins: 'normal',
    headerText: 'التقرير المالي الفصلي الموحد | الربع الأول 2026',
    footerText: 'الإدارة المالية — وثيقة مدققة ومعتمدة',
    contentHtml: `
      <div style="text-align: center; border-bottom: 2px solid #b45309; padding-bottom: 12px; margin-bottom: 20px;">
        <h1 style="color: #92400e; margin: 0; font-size: 18pt; font-weight: bold;">تقرير الأداء المالي والموازنة التشغيلية</h1>
        <p style="color: #78350f; margin: 4px 0 0 0; font-size: 11pt;">
          الفترة المالية: الربع الأول المنتهي في 31 مارس 2026م | العملة: دولار أمريكي ($)
        </p>
      </div>

      <h3 style="color: #92400e; font-size: 13pt; margin-bottom: 6px;">1. الملخص المالي التنفيذي</h3>
      <p style="text-align: justify; margin: 0 0 14px 0;">
        شهدت الفترة المالية الحالية نمواً إيجابياً في صافي الإيرادات بنسبة 18.4% مقارنة بنفس الفترة من العام السابق، مدفوعة بزيادة كفاءة قنوات التوزيع وتقليل التكاليف التشغيلية بنسبة 7.2%.
      </p>

      <h3 style="color: #92400e; font-size: 13pt; margin-bottom: 6px;">2. جدول نتائج الإيرادات والمصروفات المدققة</h3>
      <table style="width: 100%; border-collapse: collapse; margin-bottom: 16px; font-size: 11pt;" border="1">
        <thead>
          <tr style="background-color: #fef3c7; color: #78350f; font-weight: bold; text-align: center;">
            <th style="padding: 8px; border: 1px solid #d97706;">البيان المالي</th>
            <th style="padding: 8px; border: 1px solid #d97706;">الموازنة التقديرية ($)</th>
            <th style="padding: 8px; border: 1px solid #d97706;">الفعلي المحقق ($)</th>
            <th style="padding: 8px; border: 1px solid #d97706;">نسبة الانحراف / الإنجاز</th>
          </tr>
        </thead>
        <tbody>
          <tr style="text-align: right;">
            <td style="padding: 8px; border: 1px solid #cbd5e1; font-weight: bold;">إجمالي إيرادات المبيعات</td>
            <td style="padding: 8px; border: 1px solid #cbd5e1; text-align: center;">450,000</td>
            <td style="padding: 8px; border: 1px solid #cbd5e1; text-align: center; color: #15803d; font-weight: bold;">492,300</td>
            <td style="padding: 8px; border: 1px solid #cbd5e1; text-align: center; color: #15803d;">+ 9.4% ✓</td>
          </tr>
          <tr style="text-align: right;">
            <td style="padding: 8px; border: 1px solid #cbd5e1; font-weight: bold;">تكلفة المبيعات المباشرة (COGS)</td>
            <td style="padding: 8px; border: 1px solid #cbd5e1; text-align: center;">(180,000)</td>
            <td style="padding: 8px; border: 1px solid #cbd5e1; text-align: center; color: #b91c1c;">(168,500)</td>
            <td style="padding: 8px; border: 1px solid #cbd5e1; text-align: center; color: #15803d;">وفر 6.4% ✓</td>
          </tr>
          <tr style="text-align: right; background-color: #f8fafc;">
            <td style="padding: 8px; border: 1px solid #cbd5e1; font-weight: bold; color: #1e3a8a;">إجمالي الربح التشغيلي (Gross Profit)</td>
            <td style="padding: 8px; border: 1px solid #cbd5e1; text-align: center;">270,000</td>
            <td style="padding: 8px; border: 1px solid #cbd5e1; text-align: center; font-weight: bold; color: #1e3a8a;">323,800</td>
            <td style="padding: 8px; border: 1px solid #cbd5e1; text-align: center; font-weight: bold; color: #15803d;">+ 19.9% ✓</td>
          </tr>
          <tr style="text-align: right;">
            <td style="padding: 8px; border: 1px solid #cbd5e1;">المصروفات العمومية والتسويقية</td>
            <td style="padding: 8px; border: 1px solid #cbd5e1; text-align: center;">(95,000)</td>
            <td style="padding: 8px; border: 1px solid #cbd5e1; text-align: center; color: #b91c1c;">(92,100)</td>
            <td style="padding: 8px; border: 1px solid #cbd5e1; text-align: center; color: #15803d;">ضمن الخطة ✓</td>
          </tr>
          <tr style="text-align: right; background-color: #ecfdf5; font-weight: bold;">
            <td style="padding: 9px; border: 2px solid #059669; color: #065f46;">صافي الدخل الصافي بعد الضريبة (Net Profit)</td>
            <td style="padding: 9px; border: 2px solid #059669; text-align: center; color: #065f46;">175,000</td>
            <td style="padding: 9px; border: 2px solid #059669; text-align: center; color: #047857; font-size: 12pt;">231,700</td>
            <td style="padding: 9px; border: 2px solid #059669; text-align: center; color: #047857;">+ 32.4% ⭐</td>
          </tr>
        </tbody>
      </table>

      <h3 style="color: #92400e; font-size: 13pt; margin-bottom: 6px;">3. التوصيات المالية للفصل القادم</h3>
      <p style="margin: 0; line-height: 1.7;">
        1. تخصيص 20% من فائض الأرباح لتمويل صندوق التوسعات والتحول السحابي.<br>
        2. الإبقاء على سقف الإنفاق التشغيلي الحالي لضمان الحفاظ على هامش ربح أعلى من 28%.
      </p>

      <div style="margin-top: 35px; display: flex; justify-content: space-between; font-weight: bold;">
        <div>
          <p style="margin: 0;">إعداد / المدقق المالي الداخلي</p>
          <p style="margin: 2px 0 0 0; color: #64748b;">سالم عبد الرحمن باوزير</p>
        </div>
        <div style="text-align: left;">
          <p style="margin: 0;">اعتماد / المدير المالي العام (CFO)</p>
          <p style="margin: 2px 0 0 0; color: #64748b;">(ختم وتوقيع الإدارة المالية 💼)</p>
        </div>
      </div>
    `
  },

  // 4. مذكرة قانونية وقضائية (Legal Memo)
  {
    id: 'legal_memo',
    title: 'مذكرة دفاع ودعوى قضائية (Legal Defence Memo)',
    category: 'قانوني وإداري',
    description: 'صياغة قانونية متوافقة مع أصول المذكرات القضائية في المحاكم الابتدائية والاستئنافية.',
    badge: 'قانوني',
    icon: Scale,
    accentColor: '#1e293b',
    fontFamily: "'Amiri', serif",
    fontSize: 15,
    textColor: '#0f172a',
    lineSpacing: 1.8,
    firstLineIndent: 1.2,
    paragraphSpacingBefore: 4,
    paragraphSpacingAfter: 8,
    margins: 'normal',
    headerText: 'مذكرة دفاع قانونية — محكمة الاستئناف',
    footerText: 'قضية رقم: 442 / لسنة 1447هـ',
    contentHtml: `
      <div style="text-align: center; margin-bottom: 20px; font-family: 'Amiri', serif;">
        <h2 style="margin: 0; font-size: 16pt;">بسم الله الرحمن الرحيم</h2>
        <h3 style="margin: 6px 0; font-size: 14pt; color: #1e3a8a;">لدى محكمة الاستئناف الموقرة — الدائرة المدنية</h3>
        <p style="margin: 0; color: #64748b;">في القضية رقم: ( ....... / لسنة 1447هـ )</p>
      </div>

      <div style="border-top: 2px solid #0f172a; border-bottom: 2px solid #0f172a; padding: 10px 0; margin-bottom: 18px; font-weight: bold;">
        <p style="margin: 4px 0;"><strong>المستأنف (المدعى عليه):</strong> ........................................ وكيله المحامي / ........................................</p>
        <p style="margin: 4px 0;"><strong>المستأنف ضده (المدعي):</strong> ........................................</p>
        <p style="margin: 4px 0;"><strong>الموضوع:</strong> مذكرة رد ودفوع موضوعية وشكلية على عريضة الاستئناف</p>
      </div>

      <h3 style="color: #1e3a8a; border-bottom: 1.5px solid #cbd5e1; padding-bottom: 4px;">أولاً: الدفوع الشكلية</h3>
      <p style="text-align: justify; text-indent: 1.2cm;">
        تأسيساً على أحكام قانون المرافعات والتنفيذ المدني، ندفع بعدم قبول الاستئناف شكلاً لرفعه بعد انقضاء الميعاد القانوني المقرر نظاماً...
      </p>

      <h3 style="color: #1e3a8a; border-bottom: 1.5px solid #cbd5e1; padding-bottom: 4px; margin-top: 16px;">ثانياً: أوجه الدفاع الموضوعي</h3>
      <p style="text-align: justify; text-indent: 1.2cm;">
        وحيث إن الحكم الابتدائي المطعون فيه قد جاء موافقاً لصحيح الشرع والقانون ومستنداً إلى البينات الخطية الثابتة في ملف القضية...
      </p>

      <h3 style="color: #1e3a8a; border-bottom: 1.5px solid #cbd5e1; padding-bottom: 4px; margin-top: 16px;">الطلبات الختامية</h3>
      <p style="text-align: justify; text-indent: 1.2cm;">
        بناءً على ما تقدم نلتمس بكل احترام من عدالة المحكمة الموقرة التفضل بالحكم بـ:<br>
        1. قبول الدفع الشكلي وسقوط الحق في الاستئناف.<br>
        2. تأييد الحكم الابتدائي الصادر لصالح موكلنا بكافة فقراته وإلزام المستأنف بالأتعاب والمخاسير.
      </p>

      <div style="margin-top: 40px; text-align: left; padding-left: 30px; font-weight: bold;">
        <p style="margin: 0;">وكيل المستأنف / المحامي المعتمد</p>
        <p style="margin: 4px 0 0 0; color: #64748b;">(التوقيع والختم)</p>
      </div>
    `
  }
];

interface DocumentTemplateLibraryProps {
  isOpen: boolean;
  onClose: () => void;
  onApplyTemplate: (templateState: Partial<WordDocumentState>) => void;
}

export const DocumentTemplateLibrary: React.FC<DocumentTemplateLibraryProps> = ({
  isOpen,
  onClose,
  onApplyTemplate,
}) => {
  const [selectedCategory, setSelectedCategory] = useState<string>('all');
  const [activeTemplateId, setActiveTemplateId] = useState<string>(DOCUMENT_TEMPLATES[0].id);

  if (!isOpen) return null;

  const categories = [
    { id: 'all', label: 'كافة القوالب (الكل)' },
    { id: 'سيرة ذاتية', label: '💼 سيرة ذاتية (CV)' },
    { id: 'خطابات ومراسلات', label: '✉️ خطابات وطلبات' },
    { id: 'تقارير مالية وأعمال', label: '📊 تقارير مالية' },
    { id: 'قانوني وإداري', label: '⚖️ مذكرات وقرارات' },
  ];

  const filteredTemplates = selectedCategory === 'all' 
    ? DOCUMENT_TEMPLATES 
    : DOCUMENT_TEMPLATES.filter(t => t.category === selectedCategory);

  const activeTemplate = DOCUMENT_TEMPLATES.find(t => t.id === activeTemplateId) || DOCUMENT_TEMPLATES[0];

  const handleSelectAndApply = (template: DocumentTemplateItem) => {
    const isLegalClosing = template.id === LEGAL_CLOSING_TEMPLATE_ID;
    onApplyTemplate({
      title: isLegalClosing
        ? LEGAL_CLOSING_DOC_FILENAME
        : `${template.title.split(' ')[0]}_${new Date().toLocaleDateString('en-GB').replace(/\//g, '-')}.docx`,
      paperSize: 'A4',
      orientation: 'portrait',
      fontFamily: template.fontFamily,
      fontSize: template.fontSize,
      textColor: template.textColor,
      lineSpacing: template.lineSpacing,
      firstLineIndent: template.firstLineIndent ?? 0,
      paragraphSpacingBefore: template.paragraphSpacingBefore ?? 0,
      paragraphSpacingAfter: template.paragraphSpacingAfter ?? 6,
      margins: template.margins || 'normal',
      customMargins: template.margins === 'narrow' ? { top: 1.27, bottom: 1.27, left: 1.27, right: 1.27 } : undefined,
      contentHtml: template.contentHtml,
      headerText: template.headerText || '',
      footerText: template.footerText || '',
      textAlign: 'right',
      direction: 'rtl',
      isBold: false,
      isItalic: false,
      isUnderline: false,
      pageBgColor: '#ffffff',
      isReadingMode: false,
      viewLayoutMode: 'paginated',
      showPageBreaks: true,
    });
    onClose();
  };

  return (
    <div className="fixed inset-0 z-[120] bg-slate-900/70 backdrop-blur-sm flex items-center justify-center p-3 sm:p-5 animate-in fade-in" dir="rtl">
      <div className="bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 w-full max-w-4xl max-h-[90vh] rounded-2xl shadow-2xl flex flex-col overflow-hidden">
        
        {/* Header */}
        <div className="px-5 py-3.5 bg-gradient-to-r from-blue-700 via-indigo-700 to-blue-800 text-white flex items-center justify-between shrink-0">
          <div className="flex items-center gap-2.5">
            <div className="p-2 bg-white/15 rounded-xl">
              <Sparkles className="w-5 h-5 text-amber-300" />
            </div>
            <div>
              <h2 className="text-base font-bold flex items-center gap-2">
                <span>مكتبة القوالب الاحترافية</span>
                <span className="text-[10px] bg-amber-400 text-slate-950 font-bold px-2 py-0.5 rounded-full font-sans">
                  PRO Templates
                </span>
              </h2>
              <p className="text-xs text-blue-100 opacity-90 mt-0.5">
                اختر قالباً جاهزاً مع تطبيق تلقائي للخطوط، الألوان، التباعد، والمسافة البادئة المعتمدة
              </p>
            </div>
          </div>
          <button
            onClick={onClose}
            className="p-1.5 hover:bg-white/20 rounded-lg text-white/80 hover:text-white transition cursor-pointer"
            title="إغلاق"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Categories Bar */}
        <div className="px-5 py-2.5 bg-slate-100/80 dark:bg-slate-800/80 border-b border-slate-200 dark:border-slate-700 flex items-center gap-2 overflow-x-auto scrollbar-none shrink-0">
          {categories.map((cat) => (
            <button
              key={cat.id}
              onClick={() => setSelectedCategory(cat.id)}
              className={`px-3 py-1 rounded-lg text-xs font-bold transition whitespace-nowrap cursor-pointer ${
                selectedCategory === cat.id
                  ? 'bg-blue-600 text-white shadow-xs'
                  : 'bg-white dark:bg-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-200'
              }`}
            >
              {cat.label}
            </button>
          ))}
        </div>

        {/* Content Body: Split View (Templates List + Live Preview Card) */}
        <div className="flex-1 overflow-y-auto p-4 sm:p-5 grid grid-cols-1 md:grid-cols-12 gap-4">
          
          {/* Templates Cards Grid (7 Cols on desktop) */}
          <div className="md:col-span-7 space-y-2.5 overflow-y-auto max-h-[55vh] pr-1">
            {filteredTemplates.map((template) => {
              const IconComponent = template.icon;
              const isSelected = activeTemplateId === template.id;

              return (
                <div
                  key={template.id}
                  onClick={() => setActiveTemplateId(template.id)}
                  className={`p-3.5 rounded-xl border-2 transition cursor-pointer flex items-start gap-3 text-right ${
                    isSelected
                      ? 'border-blue-600 bg-blue-50/70 dark:bg-blue-950/40 shadow-xs'
                      : 'border-slate-200 dark:border-slate-800 hover:border-blue-300 bg-white dark:bg-slate-800'
                  }`}
                >
                  <div 
                    className="w-10 h-10 rounded-xl flex items-center justify-center shrink-0 text-white shadow-2xs"
                    style={{ backgroundColor: template.accentColor }}
                  >
                    <IconComponent className="w-5 h-5" />
                  </div>

                  <div className="flex-1 min-w-0">
                    <div className="flex items-center justify-between gap-2">
                      <h3 className="text-sm font-bold text-slate-800 dark:text-slate-100 truncate">
                        {template.title}
                      </h3>
                      <span className="text-[10px] px-2 py-0.5 rounded-full font-bold bg-slate-200 dark:bg-slate-700 text-slate-700 dark:text-slate-300 shrink-0">
                        {template.badge}
                      </span>
                    </div>

                    <p className="text-xs text-slate-500 dark:text-slate-400 mt-1 line-clamp-2 leading-relaxed">
                      {template.description}
                    </p>

                    <div className="flex items-center gap-3 mt-2 text-[10.5px] text-slate-600 dark:text-slate-300 font-medium">
                      <span>الخط: <strong className="text-blue-700 dark:text-blue-400">{template.fontFamily.split(',')[0]}</strong></span>
                      <span>الحجم: <strong>{template.fontSize}pt</strong></span>
                      {template.firstLineIndent ? (
                        <span>مسافة بادئة: <strong>{template.firstLineIndent} سم</strong></span>
                      ) : null}
                    </div>
                  </div>
                </div>
              );
            })}
          </div>

          {/* Live Preview Panel (5 Cols on desktop) */}
          <div className="md:col-span-5 bg-slate-50 dark:bg-slate-800/60 rounded-xl border border-slate-200 dark:border-slate-700 p-4 flex flex-col justify-between">
            <div>
              <div className="flex items-center justify-between border-b pb-2 mb-3">
                <span className="text-xs font-bold text-slate-700 dark:text-slate-200">
                  معاينة إعدادات وتنسيق القالب:
                </span>
                <span className="text-[11px] font-bold text-blue-600 dark:text-blue-400 font-mono">
                  {activeTemplate.fontFamily.split(',')[0]}
                </span>
              </div>

              {/* Style preview tokens */}
              <div className="grid grid-cols-2 gap-2 text-[11px] mb-3 bg-white dark:bg-slate-800 p-2.5 rounded-lg border border-slate-200 dark:border-slate-700">
                <div>
                  <span className="text-slate-400">نوع وحجم الخط:</span>
                  <div className="font-bold text-slate-800 dark:text-slate-100">{activeTemplate.fontFamily.split(',')[0]} ({activeTemplate.fontSize}pt)</div>
                </div>
                <div>
                  <span className="text-slate-400">تباعد الأسطر:</span>
                  <div className="font-bold text-slate-800 dark:text-slate-100">{activeTemplate.lineSpacing} سطر</div>
                </div>
                <div>
                  <span className="text-slate-400">المسافة البادئة:</span>
                  <div className="font-bold text-slate-800 dark:text-slate-100">{activeTemplate.firstLineIndent ? `${activeTemplate.firstLineIndent} سم` : 'بدون'}</div>
                </div>
                <div>
                  <span className="text-slate-400">الهوامش:</span>
                  <div className="font-bold text-slate-800 dark:text-slate-100">
                    {activeTemplate.margins === 'minimum' ? 'قياسية (0.5 سم)' : activeTemplate.margins === 'narrow' ? 'ضيقة (1.27 سم)' : 'كلاسيكية (2.5 سم)'}
                  </div>
                </div>
              </div>

              {/* Mini Simulated Preview Box */}
              <div className="border border-slate-300 dark:border-slate-700 rounded-lg p-3 bg-white dark:bg-slate-900 shadow-inner max-h-[220px] overflow-y-auto text-xs leading-relaxed">
                <div 
                  dangerouslySetInnerHTML={{ __html: activeTemplate.contentHtml }}
                  style={{
                    fontFamily: activeTemplate.fontFamily,
                    fontSize: `${activeTemplate.fontSize - 3}pt`,
                    color: activeTemplate.textColor,
                  }}
                />
              </div>
            </div>

            {/* Apply Button */}
            <div className="pt-3 border-t border-slate-200 dark:border-slate-700 mt-3 flex items-center justify-between gap-2">
              <button
                type="button"
                onClick={() => handleSelectAndApply(activeTemplate)}
                className="w-full py-2.5 bg-blue-600 hover:bg-blue-700 active:scale-98 text-white rounded-xl text-xs font-bold transition flex items-center justify-center gap-2 shadow-xs cursor-pointer"
              >
                <Check className="w-4 h-4" />
                <span>تطبيق القالب والبدء بالتحرير</span>
              </button>
            </div>
          </div>

        </div>

        {/* Footer info */}
        <div className="bg-slate-50 dark:bg-slate-800/80 border-t border-slate-200 dark:border-slate-700 px-5 py-2.5 flex items-center justify-between text-[11px] text-slate-500 shrink-0">
          <span>💡 سيتم تطبيق كافة إعدادات الخط والألوان والمسافات البادئة تلقائياً للمستند.</span>
          <button
            onClick={onClose}
            className="px-3 py-1 bg-slate-200 hover:bg-slate-300 text-slate-700 rounded-lg text-xs font-bold transition cursor-pointer"
          >
            إلغاء
          </button>
        </div>

      </div>
    </div>
  );
};
