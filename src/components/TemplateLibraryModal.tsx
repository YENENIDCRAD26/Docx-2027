import React, { useEffect, useState } from 'react';
import { 
  X, 
  FileText, 
  Table as TableIcon, 
  Check, 
  Sparkles,
  Scale,
  Star,
  Upload,
  ClipboardPaste,
  PlusCircle,
  Trash2,
  Copy,
  ExternalLink
} from 'lucide-react';
import { WordDocumentState } from '../types';
import {
  BUILTIN_CUSTOM_TEMPLATES,
  CustomSavedWordTemplate,
  LEGAL_CLOSING_CANVA_LINK,
  LEGAL_CLOSING_DESCRIPTION,
  LEGAL_CLOSING_TEMPLATE_ID,
  LEGAL_CLOSING_TEMPLATE_TITLE,
  LEGAL_CLOSING_WORD_STATE,
  deleteCustomWordTemplate,
  loadCustomWordTemplates,
  saveCustomWordTemplate,
} from '../data/legalClosingPleadingsTemplate';
import { plainTextToPrintHtml } from '../utils/aiHtmlSanitizer';

export interface Template {
  id: string;
  title: string;
  category: 'word' | 'excel';
  subCategory: 'cv' | 'letter' | 'budget' | 'legal' | 'custom';
  description: string;
  thumbnail?: string;
  isCustom?: boolean;
  isBuiltIn?: boolean;
  pageCountLabel?: string;
  sourceUrl?: string;
  content: {
    wordState?: Partial<WordDocumentState>;
    excelData?: {
      title: string;
      cells: Record<string, { value: string; formula?: string; style?: any }>;
    };
  };
}

export const templateList: Template[] = [
  {
    id: 'ijaza_tuhfat_al_atfal',
    title: 'إجازة خاصة في متن تحفة الأطفال',
    category: 'word',
    subCategory: 'legal',
    isCustom: true,
    isBuiltIn: true,
    pageCountLabel: 'صفحة A4 معتمدة',
    description: 'قالب إجازة شرعية وعلمية رسمية مع إطار زخرفي إسلامي مزخرف، متن تحفة الأطفال في تجويد القرآن الكريم، والتوقيعات والتصاديق.',
    content: {
      wordState: {
        title: 'إجازة_خاصة_في_متن_تحفة_الأطفال.docx',
        fontFamily: "'Amiri', serif",
        fontSize: 14,
        textColor: '#1e293b',
        lineSpacing: 1.9,
        margins: 'fine_02',
        customMargins: { top: 0.3, bottom: 0.3, left: 0.3, right: 0.3 },
        contentHtml: `
          <div style="font-family: 'Amiri', serif; font-size: 14pt; line-height: 2.0; text-align: right; color: #1e293b; padding: 24px; border: 8px double #1e3a8a; border-radius: 16px; background: #fffbeb; position: relative;">
            <div style="text-align: center; border-bottom: 3px double #b91c1c; padding-bottom: 16px; margin-bottom: 20px;">
              <h3 style="font-size: 18pt; font-weight: bold; color: #991b1b; margin: 0 0 8px 0;">بِسْمِ اللَّهِ الرَّحْمَٰنِ الرَّحِيمِ</h3>
              <h1 style="font-size: 22pt; font-weight: 900; color: #1e3a8a; margin: 0;">إِجَازَةٌ خَاصَّةٌ فِي مَتْنِ تُحْفَةِ الأَطْفَالِ</h1>
            </div>

            <p style="text-align: justify; text-indent: 1.2cm; margin-bottom: 12px; font-weight: bold;">
              الحمد لله رب العالمين والصلاة والسلام على سيدنا محمد وعلى آله وصحبه أجمعين، وبعد:
            </p>

            <p style="text-align: justify; text-indent: 1.2cm; margin-bottom: 14px; line-height: 2.1;">
              فقد قرأ علي الطالب / <span style="border-bottom: 1px dashed #2563eb; padding: 0 8px; font-weight: bold; color: #1d4ed8;">[الاسم الكامل]</span> منظومة «تحفة الأطفال والغلمان في تجويد القرآن» للإمام سليمان بن جمزور المرصفي رحمه الله، قراءة تحقيق وإتقان من أولها إلى آخرها، وقد أحسن إحكامها وضبط أحكامها، وسمعتها منه كاملة غيباً.
            </p>

            <p style="text-align: justify; text-indent: 1.2cm; margin-bottom: 14px; line-height: 2.1;">
              فأجزته أن يقراها ويقرئها ويرويها عني، فهو راويها بروايتنا عن شيخنا عن الشيخ <span style="border-bottom: 1px dashed #2563eb; padding: 0 8px; font-weight: bold; color: #1d4ed8;">[اسم الشيخ]</span>، وهكذا بسندنا المتصل إلى الناظم رحمه الله.
            </p>

            <p style="text-align: justify; text-indent: 1.2cm; margin-bottom: 18px; line-height: 2.1;">
              وأوصيه ونفسي بتقوى الله في السر والعلن، وبالإخلاص في طلب العلم والعمل بما تعلم، وتعهد القرآن الكريم تلاوةً وتدبراً، وألّا ينسانا من صالح دعائه.
            </p>

            <div style="display: flex; justify-content: space-between; align-items: flex-start; margin-top: 40px; font-size: 13pt;">
              <div style="text-align: center; width: 45%;">
                <p style="font-weight: bold; margin: 0 0 4px 0; color: #1e3a8a;">المُجِيز</p>
                <p style="font-weight: bold; color: #1e293b; margin: 30px 0 0 0;">[اسم المجيز]</p>
                <p style="margin: 4px 0; font-size: 10pt; color: #64748b;">[التوقيع والختم الرسمي]</p>
              </div>
              <div style="text-align: center; width: 45%;">
                <p style="font-weight: bold; margin: 0 0 4px 0; color: #1e3a8a;">المُكِين</p>
                <p style="font-weight: bold; color: #1e293b; margin: 30px 0 0 0;">شهد بذلك</p>
                <p style="margin: 4px 0; font-size: 10pt; color: #64748b;">[التوقيع والاعتماد]</p>
              </div>
            </div>
          </div>
        `
      }
    }
  },
  {
    id: LEGAL_CLOSING_TEMPLATE_ID,
    title: LEGAL_CLOSING_TEMPLATE_TITLE,
    category: 'word',
    subCategory: 'legal',
    isCustom: true,
    isBuiltIn: true,
    pageCountLabel: '7 صفحات A4',
    sourceUrl: LEGAL_CLOSING_CANVA_LINK,
    description: LEGAL_CLOSING_DESCRIPTION,
    content: {
      wordState: LEGAL_CLOSING_WORD_STATE,
    },
  },
  {
    id: 't6',
    title: 'مخاطبة رسمية - صندوق صيانة الطرق',
    category: 'word',
    subCategory: 'letter',
    description: 'نموذج خطاب رسمي معتمد من وزارة النقل والأشغال العامة (صندوق صيانة الطرق) بكامل الترويسة والتعزيز المالي والتوقيعات',
    content: {
      wordState: {
        title: 'مخاطبة_رسمية_صندوق_صيانة_الطرق.docx',
        fontFamily: "'Amiri', serif",
        fontSize: 14,
        textColor: '#0f172a',
        lineSpacing: 1.8,
        margins: 'fine_02',
        customMargins: { top: 0.2, bottom: 0.2, left: 0.2, right: 0.2 },
        contentHtml: `
          <div style="font-family: 'Amiri', serif; font-size: 14pt; line-height: 1.9; text-align: right; color: #0f172a; padding: 10px;">
            <div style="display: flex; justify-content: space-between; align-items: flex-start; border-bottom: 2px solid #0f172a; padding-bottom: 12px; margin-bottom: 20px;">
              <div style="text-align: right; font-weight: bold;">
                <p style="margin: 0; font-size: 13pt;">الجمهورية اليمنية</p>
                <p style="margin: 3px 0; font-size: 12pt;">وزارة النقل والأشغال العامة</p>
                <p style="margin: 0; font-size: 12pt; color: #1e3a8a;">صندوق صيانة الطرق</p>
              </div>
              <div style="text-align: center;">
                <div style="width: 60px; height: 60px; border: 1px solid #cbd5e1; border-radius: 50%; display: flex; align-items: center; justify-content: center; margin: 0 auto; background: #f8fafc; font-size: 10pt; font-weight: bold;">شعار الدولة</div>
              </div>
              <div style="text-align: left; font-size: 11pt;">
                <p style="margin: 0;">الرقم: .........................</p>
                <p style="margin: 4px 0;">التاريخ: 2026/11/16م</p>
                <p style="margin: 0;">الموافق: .........................</p>
              </div>
            </div>

            <div style="margin: 20px 0;">
              <p style="font-size: 14pt; font-weight: bold; margin: 0;">الأخ/ وزير الماليــــــــــــــــــة &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; المحترم</p>
              <p style="font-size: 13pt; font-weight: bold; margin: 6px 0 0 0;">الأستاذ/ عبدالجبار أحمد محمد</p>
              <p style="text-align: center; font-weight: bold; font-size: 13pt; margin: 8px 0;">تحية طيبة وبعد،،،</p>
            </div>

            <div style="background-color: #eff6ff; border-right: 4px solid #2563eb; padding: 10px 14px; margin-bottom: 18px; font-weight: bold; color: #1e40af; font-size: 13.5pt;">
              الموضوع: تعزيزنا بمبلغ (300 مليون ريال) دعم إضافي لمواصلة أعمال الصيانة في طريق (زراجه - قاع القبتين - الكميم) مديرية الحداء (م/ذمار).
            </div>

            <p style="text-align: justify; text-indent: 1.2cm; margin-bottom: 12px;">
              بالإشارة إلى الموضوع أعلاه.. وكما تعلمون بأننا نقوم بأعمال الصيانة للطريق المذكور حفاظاً على ما تبقى من الطريق، وقدتم تعزيزنا بمبلغ (100 مليون ريال) دعم إضافي "الدفعة الأولى". حيث تبلغ التكلفة التقديرية لأعمال الصيانة للطريق بمبلغ (400 مليون ريال)، وحيث بلغ إجمالي قيمة الأعمال المنجزة حتى تاريخه بمبلغ (300 مليون ريال) وجاري العمل حالياً بوتيرة عالية.
            </p>

            <div style="background-color: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 12px; margin-bottom: 16px;">
              <p style="font-weight: bold; color: #1e3a8a; margin: 0 0 6px 0;">وعليــــــه:</p>
              <p style="text-align: justify; margin: 0; line-height: 1.9;">
                يرجى التكرم بالاطلاع والتوجيه بتعزيزنا "الدفعة الثانية" بمبلغ (300,000,000 ريال) ثلاثمائة مليون ريال كدعم إضافي، والذي يمثل قيمة الأعمال المنجزة والمتبقية بعد خصم ما تم تعزيزنا لـ "الدفعة الأولى" بمبلغ (100 مليون ريال)، على أن يتم تعزيزنا من ح/صندوق صيانة الطرق/ الإيرادات – طرف البنك المركزي اليمني رقم (10075 - 1015) إلى ح/النفقات رقم (10075 - 1068)، وذلك حفاظاً على ما تبقى من الطريق لأهمية ذلك.
              </p>
            </div>

            <p style="text-align: left; font-weight: bold; margin: 25px 0 35px 0;">,, وتفضلوا بقبول خالص تحياتنا ،،،</p>

            <div style="display: flex; justify-content: space-between; align-items: flex-start; margin-top: 30px; font-size: 12.5pt;">
              <div style="text-align: center; width: 45%;">
                <p style="font-weight: bold; margin: 0 0 4px 0;">رئيس مجلس إدارة صندوق صيانة الطرق</p>
                <p style="font-weight: bold; color: #1e3a8a; margin: 25px 0 0 0;">ه/ نبيل عبدالله الحيفي</p>
                <p style="margin: 4px 0; font-size: 10pt; color: #64748b;">[مكان التوقيع والختم الرسمي]</p>
              </div>
              <div style="text-align: center; width: 45%;">
                <p style="font-weight: bold; margin: 0 0 4px 0;">وزير النقل والأشغال العامة</p>
                <p style="font-weight: bold; color: #1e3a8a; margin: 25px 0 0 0;">اللواء/ محمد عياش قحيم</p>
                <p style="margin: 4px 0; font-size: 10pt; color: #64748b;">[مكان التوقيع والختم الرسمي]</p>
              </div>
            </div>

            <div style="margin-top: 50px; border-top: 1px solid #cbd5e1; padding-top: 8px; text-align: center; font-size: 9.5pt; color: #475569;">
              الجمهورية اليمنية - صنعاء - شارع حدة - مجمع حدة - مبنى رقم (B5) - تلفون: 1-510476-01-967+ - فاكس: 510332-1-01-967+
              <br>Republic of Yemen - Sana'a - Haddad St. - Haddad Complex Building No.(B5) - Tel: +967-1-510476 - Fax: +967-1-510332
              <br>الموقع الإلكتروني: www.rmfyemen.org - E-mail: ybrmf@y.net.ye
            </div>
          </div>
        `
      }
    }
  },
  {
    id: 't7',
    title: 'نموذج بطاقة التحصين (الوجه الأمامي والإرشادات)',
    category: 'word',
    subCategory: 'letter',
    description: 'قالب بطاقة التحصين الرسمية لوزارة الصحة العامة والسكان مع بيانات الطفل والمرفق الصحي ورقم السجل',
    content: {
      wordState: {
        title: 'بطاقة_التحصين_الرسمية.docx',
        fontFamily: "'Cairo', sans-serif",
        fontSize: 13,
        textColor: '#0f172a',
        lineSpacing: 1.6,
        margins: 'fine_02',
        customMargins: { top: 0.2, bottom: 0.2, left: 0.2, right: 0.2 },
        contentHtml: `
          <div style="font-family: 'Cairo', sans-serif; font-size: 13pt; line-height: 1.8; text-align: right; color: #0f172a; background: #f0fdf4; padding: 16px; border-radius: 12px; border: 2px solid #16a34a;">
            <div style="display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #16a34a; padding-bottom: 12px; margin-bottom: 16px;">
              <div>
                <p style="margin: 0; font-weight: bold; font-size: 12pt; color: #166534;">الجمهورية اليمنية</p>
                <p style="margin: 2px 0 0 0; font-size: 11pt; color: #334155;">وزارة الصحة العامة والسكان</p>
              </div>
              <div style="text-align: center;">
                <h2 style="margin: 0; font-size: 18pt; color: #15803d; font-weight: 900;">بطاقة التحصين</h2>
                <p style="margin: 2px 0 0 0; font-size: 10pt; letter-spacing: 2px; color: #166534;">VACCINATION CARD</p>
              </div>
              <div style="width: 70px; height: 70px; border: 2px dashed #16a34a; border-radius: 8px; display: flex; align-items: center; justify-content: center; font-size: 9pt; color: #166534; font-weight: bold;">
                شعار الوزارة
              </div>
            </div>

            <div style="background: white; border: 1px solid #cbd5e1; border-radius: 8px; padding: 12px; margin-bottom: 14px;">
              <table style="width: 100%; border-collapse: collapse; font-size: 12.5pt;">
                <tr>
                  <td style="padding: 8px; border-bottom: 1px solid #e2e8f0; font-weight: bold; width: 18%;">الاسم:</td>
                  <td style="padding: 8px; border-bottom: 1px solid #e2e8f0; width: 82%;">عمار ياسر عبدالله غلاب</td>
                </tr>
                <tr>
                  <td style="padding: 8px; border-bottom: 1px solid #e2e8f0; font-weight: bold;">تاريخ الميلاد:</td>
                  <td style="padding: 8px; border-bottom: 1px solid #e2e8f0;">2021 / 05 / 01 م &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; <strong>محل الميلاد:</strong> ذي هلود</td>
                </tr>
                <tr>
                  <td style="padding: 8px; border-bottom: 1px solid #e2e8f0; font-weight: bold;">المرفق الصحي:</td>
                  <td style="padding: 8px; border-bottom: 1px solid #e2e8f0;">م. صحي - وحدة الرعاية الأولية</td>
                </tr>
                <tr>
                  <td style="padding: 8px; border-bottom: 1px solid #e2e8f0; font-weight: bold;">المديرية:</td>
                  <td style="padding: 8px; border-bottom: 1px solid #e2e8f0;">الحداء &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; <strong>المحافظة:</strong> ذمار</td>
                </tr>
              </table>
            </div>

            <div style="display: flex; gap: 12px; margin-bottom: 16px;">
              <div style="flex: 1; background: white; border: 1px solid #cbd5e1; border-radius: 8px; padding: 10px; text-align: center;">
                <p style="margin: 0; font-size: 10pt; color: #64748b; font-weight: bold;">تاريخ الإصدار</p>
                <p style="margin: 4px 0 0 0; font-size: 13pt; font-weight: bold; color: #0f172a;">2021 / 08 / 19</p>
              </div>
              <div style="flex: 1; background: white; border: 1px solid #cbd5e1; border-radius: 8px; padding: 10px; text-align: center;">
                <p style="margin: 0; font-size: 10pt; color: #64748b; font-weight: bold;">رقم البطاقة</p>
                <p style="margin: 4px 0 0 0; font-size: 13pt; font-weight: bold; color: #16a34a;">450 - A</p>
              </div>
              <div style="flex: 1; background: white; border: 1px solid #cbd5e1; border-radius: 8px; padding: 10px; text-align: center;">
                <p style="margin: 0; font-size: 10pt; color: #64748b; font-weight: bold;">الرقم المتسلسل</p>
                <p style="margin: 4px 0 0 0; font-size: 13pt; font-weight: bold; color: #2563eb;">1</p>
              </div>
            </div>

            <div style="background: #dcfce7; border: 1px solid #86efac; border-radius: 8px; padding: 10px; text-align: center; font-weight: bold; color: #166534; font-size: 12pt;">
              إحرص على حصول طفلك على شهادة ميلاد من فروع ( مصلحة الأحوال المدنية )
            </div>
          </div>
        `
      }
    }
  },
  {
    id: 't8',
    title: 'بلاغ فقدان رسمي - مركز شرطة العلفي',
    category: 'word',
    subCategory: 'legal',
    description: 'نموذج بلاغ فقدان وثائق رسمية معتمد من وزارة الداخلية وأمن أمانة العاصمة وجدول المفقودات والتوقيعات',
    content: {
      wordState: {
        title: 'بلاغ_فقدان_مركز_شرطة_العلفي.docx',
        fontFamily: "'Amiri', serif",
        fontSize: 14,
        textColor: '#0f172a',
        lineSpacing: 1.8,
        margins: 'fine_02',
        customMargins: { top: 0.2, bottom: 0.2, left: 0.2, right: 0.2 },
        contentHtml: `
          <div style="font-family: 'Amiri', serif; font-size: 13.5pt; line-height: 1.8; text-align: right; color: #0f172a; padding: 8px;">
            <div style="display: flex; justify-content: space-between; align-items: flex-start; border-bottom: 2px solid #0f172a; padding-bottom: 10px; margin-bottom: 16px;">
              <div style="text-align: right; font-weight: bold; font-size: 12pt;">
                <p style="margin: 0;">الجمهورية اليمنية</p>
                <p style="margin: 2px 0;">وزارة الداخلية</p>
                <p style="margin: 0;">أمن محافظة أمانة العاصمة</p>
                <p style="margin: 2px 0;">أمن المنطقة الغربية</p>
                <p style="margin: 0; color: #b91c1c;">مركز شرطة العلفي</p>
              </div>
              <div style="text-align: center;">
                <div style="font-size: 15pt; font-weight: bold;">بسم الله الرحمن الرحيم</div>
                <div style="width: 50px; height: 50px; border: 1px solid #64748b; border-radius: 50%; display: flex; align-items: center; justify-content: center; margin: 4px auto; font-size: 9pt; font-weight: bold;">شعار النسر</div>
              </div>
              <div style="text-align: left; font-size: 11pt;">
                <p style="margin: 0;">الرقم: ( ........................ )</p>
                <p style="margin: 3px 0;">التاريخ: ........ / ........ / 1447هـ</p>
                <p style="margin: 0;">الموافق: ........ / ........ / 2025م</p>
                <p style="margin: 3px 0;">المرفقات: ( .................... )</p>
              </div>
            </div>

            <div style="margin-bottom: 14px;">
              <p style="font-weight: bold; font-size: 13.5pt; margin: 0;">الأخ/ ........................................................................................ المحترم</p>
              <p style="text-align: center; font-weight: bold; font-size: 14pt; margin: 10px 0;">بعد التحية،،،</p>
            </div>

            <div style="text-align: center; margin: 16px 0;">
              <h2 style="background: #f1f5f9; border: 1px solid #cbd5e1; display: inline-block; padding: 6px 24px; border-radius: 8px; font-size: 16pt; color: #1e3a8a; margin: 0; font-weight: bold;">
                الموضوع / بلاغ فقدان
              </h2>
            </div>

            <p style="text-align: justify; text-indent: 1cm; margin-bottom: 12px; line-height: 1.9;">
              إشارة إلى الموضوع أعلاه،، نود الإحاطة بأنه تقدم إلينا الأخ/ .........................................................................................................
              <br>العمر: ................ الجنسية: ................ السكن: ................ العمل: ................................
              <br>وأبلغ عن فقدان الآتي:-
            </p>

            <table style="width: 100%; border-collapse: collapse; margin: 16px 0; font-size: 12.5pt; text-align: center;">
              <thead>
                <tr style="background: #1e3a8a; color: white;">
                  <th style="border: 1px solid #cbd5e1; padding: 6px; width: 8%;">م</th>
                  <th style="border: 1px solid #cbd5e1; padding: 6px; width: 32%;">نوع المفقودات</th>
                  <th style="border: 1px solid #cbd5e1; padding: 6px; width: 20%;">رقم الوثيقة</th>
                  <th style="border: 1px solid #cbd5e1; padding: 6px; width: 20%;">تاريخ الإصدار</th>
                  <th style="border: 1px solid #cbd5e1; padding: 6px; width: 20%;">جهة الإصدار</th>
                </tr>
              </thead>
              <tbody>
                <tr>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">1</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px; text-align: right;">بطاقة شخصية ذكية</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">................</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">..../..../....</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">الأحوال المدنية</td>
                </tr>
                <tr>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">2</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px; text-align: right;">رخصة قيادة مركبة</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">................</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">..../..../....</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">إدارة المرور</td>
                </tr>
                <tr>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">3</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px; text-align: right;">بطاقة عمل وظيفي</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">................</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">..../..../....</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">الجهة المختصة</td>
                </tr>
                <tr>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">4</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px; text-align: right;">جواز سفر رسمي</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">................</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">..../..../....</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">الجوازات</td>
                </tr>
                <tr>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">5</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px; text-align: right;">وثيقة ملكية / عقد</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">................</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">..../..../....</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">التوثيق العدلي</td>
                </tr>
              </tbody>
            </table>

            <div style="margin-top: 14px;">
              <p style="font-weight: bold; margin: 0 0 4px 0; color: #1e3a8a;">وعليــــــــــــه :-</p>
              <p style="text-align: justify; text-indent: 1cm; margin: 0; line-height: 1.9;">
                فإنه قد قيد البلاغ لدينا في سجل المفقودات رقم ( .................... ) وبتاريخ .......... / .......... / 1447 هجري الموافق .......... / .......... / 2025م وحرر هذا على طلب المبلغ لاستخراج بدل المفقودات أعلاه معروضاً على جهة الاختصاص وليس على المركز أي مسؤولية في ذلك.
              </p>
            </div>

            <div style="display: flex; justify-content: space-between; align-items: flex-start; margin-top: 35px; font-size: 12pt;">
              <div style="text-align: center; width: 30%;">
                <p style="font-weight: bold; margin: 0;">العمليات</p>
                <p style="margin: 15px 0 0 0;">رداء الأخوة</p>
                <p style="font-size: 10pt; color: #64748b; margin-top: 4px;">[توقيع وختم]</p>
              </div>
              <div style="text-align: center; width: 30%;">
                <p style="font-weight: bold; margin: 0;">مدير المكتب</p>
                <p style="margin: 15px 0 0 0;">علي ناصر الدهمشي</p>
                <p style="font-size: 10pt; color: #64748b; margin-top: 4px;">[توقيع وختم]</p>
              </div>
              <div style="text-align: center; width: 30%;">
                <p style="font-weight: bold; margin: 0;">مدير مركز شرطة العلفي</p>
                <p style="margin: 15px 0 0 0;">عادل عبدالله السفياني</p>
                <p style="font-size: 10pt; color: #64748b; margin-top: 4px;">[توقيع وختم]</p>
              </div>
            </div>
          </div>
        `
      }
    }
  },
  {
    id: 't9',
    title: 'محرر وصية بإقعاد ورثة الابن مقام أبيهم',
    category: 'word',
    subCategory: 'legal',
    description: 'قالب شرعي وقانوني متكامل لمحرر وصية إقعاد ورثة الابن المتوفى مقام أبيهم مع الشهود والإبهام والتوقيعات',
    content: {
      wordState: {
        title: 'محرر_وصية_بإقعاد_ورثة_الابن.docx',
        fontFamily: "'Amiri', serif",
        fontSize: 14,
        textColor: '#0f172a',
        lineSpacing: 1.9,
        margins: 'fine_02',
        customMargins: { top: 0.2, bottom: 0.2, left: 0.2, right: 0.2 },
        contentHtml: `
          <div style="font-family: 'Amiri', serif; font-size: 14pt; line-height: 2; text-align: right; color: #0f172a; padding: 10px;">
            <div style="text-align: center; margin-bottom: 24px;">
              <h2 style="background: #f8fafc; border: 2px solid #0f172a; display: inline-block; padding: 8px 32px; border-radius: 12px; font-size: 18pt; font-weight: bold; color: #0f172a; margin: 0;">
                محرر وصية بإقعاد ورثة الابن مقام أبيهم
              </h2>
            </div>

            <p style="text-align: justify; margin-bottom: 14px;">
              بسم الله ، والصلاة والسلام على رسول الله، إنه في يوم: ................................... الساعة: ................... بتاريخ: ........ / ........ / 1447هـ، الموافق: ........ / ........ / 2025م، بـ: ................................... مديرية: ................................... محافظة: ...................................
            </p>

            <p style="text-align: justify; margin-bottom: 14px;">
              حضر لدي الأخ/ ................................................................... وجنسيته: .................... ومهنته: .................... وعمره: .................... سنة.
            </p>

            <p style="text-align: justify; margin-bottom: 14px;">
              وتم التثبت من صفته وشخصيته بموجب ................................ (بطاقة شخصية / بطاقة عائلية / جواز سفر) صادرة من ................................ برقم ( ................................ ) وتاريخ ........ / ........ / ........م.
            </p>

            <p style="text-align: justify; margin-bottom: 14px;">
              ثم وهو بكامل الأهلية المعتبرة شرعاً وقانوناً، وبرضاه واختياره، أوصى بإقعاد وإقامة ورثة ابنه /بنة المقأم والدهم المتوفى/ ....................................................................................................، بحيث يكون لهم من تركته بعد وفاته ما كان سيؤول إلى والدهم لو كان حياً،.
            </p>

            <p style="text-align: justify; margin-bottom: 14px;">
              تم هذا بحضور الشهود: الأخ/ ...................................................................، يحمل .................................... صادرة من ................................ برقم ( ................................ ) وتاريخ ........ / ........ / ........م.
              <br>والأخ/ ...................................................................، يحمل .................................... صادرة من ................................ برقم ( ................................ ) وتاريخ ........ / ........ / ........م.
            </p>

            <p style="text-align: justify; margin-bottom: 20px;">
              وتم قراءة هذا المحرر على الأطراف والشهود المذكورين، ثم تمت المصادقة والإبهام عليه من وتوقيعاتهم وإبهامهم أدناه حجة عليهم، والله خير الشاهدين.
            </p>

            <div style="display: flex; justify-content: space-around; margin: 20px 0; font-weight: bold; font-size: 13pt;">
              <div>إبهام 1: ........................</div>
              <div>إبهام 2: ........................</div>
              <div>إبهام 3: ........................</div>
            </div>

            <div style="margin-top: 40px; text-align: left; padding-left: 40px;">
              <p style="margin: 0; font-weight: bold; font-size: 14pt;">توقيع وختم محرر الوثيقة/العقد: ........................................................</p>
            </div>
          </div>
        `
      }
    }
  },
  {
    id: 't10',
    title: 'إشعار عن واقعة الوفاة (رقم 0631)',
    category: 'word',
    subCategory: 'letter',
    description: 'قالب إشعار عن واقعة الوفاة من قبل عاقل الحارة المعتمد من مصلحة الأحوال المدنية والسجل المدني (رقم 0631)',
    content: {
      wordState: {
        title: 'إشعار_واقعة_الوفاة_عاقل_الحارة.docx',
        fontFamily: "'Amiri', serif",
        fontSize: 13.5,
        textColor: '#0f172a',
        lineSpacing: 1.8,
        margins: 'fine_02',
        customMargins: { top: 0.2, bottom: 0.2, left: 0.2, right: 0.2 },
        contentHtml: `
          <div style="font-family: 'Amiri', serif; font-size: 13pt; line-height: 1.8; text-align: right; color: #0f172a; border: 2px solid #0f172a; padding: 12px;">
            <div style="display: flex; justify-content: space-between; align-items: flex-start; border-bottom: 2px solid #0f172a; padding-bottom: 10px; margin-bottom: 14px;">
              <div style="text-align: right; font-weight: bold; font-size: 12pt;">
                <p style="margin: 0;">الجمهورية اليمنية</p>
                <p style="margin: 2px 0;">وزارة الداخلية</p>
                <p style="margin: 0;">مصلحة الأحوال المدنية والسجل المدني</p>
                <p style="margin: 2px 0; color: #1e3a8a;">أمانة العاصمة صنعاء</p>
              </div>
              <div style="text-align: center;">
                <div style="font-size: 14pt; font-weight: bold;">بسم الله الرحمن الرحيم</div>
                <div style="width: 45px; height: 45px; border: 1px solid #64748b; border-radius: 50%; display: flex; align-items: center; justify-content: center; margin: 3px auto; font-size: 8pt; font-weight: bold;">النسر</div>
              </div>
              <div style="text-align: left; font-size: 11pt; font-weight: bold;">
                <p style="margin: 0;">عام: 2026م</p>
                <div style="border: 2px solid #b91c1c; padding: 4px 12px; font-size: 16pt; color: #b91c1c; font-weight: 900; margin-top: 4px; text-align: center;">0631</div>
              </div>
            </div>

            <div style="text-align: center; margin: 12px 0;">
              <h2 style="background: #f8fafc; border: 1px solid #cbd5e1; display: inline-block; padding: 6px 20px; border-radius: 6px; font-size: 15pt; color: #0f172a; margin: 0; font-weight: bold;">
                إشعار عن واقعة الوفاة من قبل عاقل الحارة
              </h2>
            </div>

            <!-- Section 1 -->
            <div style="border: 1px solid #cbd5e1; margin-bottom: 12px; border-radius: 6px; overflow: hidden;">
              <div style="background: #e2e8f0; padding: 4px 10px; font-weight: bold; font-size: 12pt; border-bottom: 1px solid #cbd5e1;">
                أولاً: بيانات المتوفي
              </div>
              <table style="width: 100%; border-collapse: collapse; font-size: 12pt; text-align: center;">
                <tr style="background: #f8fafc;">
                  <td style="border: 1px solid #cbd5e1; padding: 6px; font-weight: bold; width: 45%;">اسم المتوفي رباعياً</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px; font-weight: bold; width: 15%;">ذكر / أنثى</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px; font-weight: bold; width: 20%;">سبب الوفاة</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px; font-weight: bold; width: 20%;">محل الوفاة</td>
                </tr>
                <tr>
                  <td style="border: 1px solid #cbd5e1; padding: 8px; text-align: right;">....................................................................</td>
                  <td style="border: 1px solid #cbd5e1; padding: 8px;">................</td>
                  <td style="border: 1px solid #cbd5e1; padding: 8px;">................</td>
                  <td style="border: 1px solid #cbd5e1; padding: 8px;">................</td>
                </tr>
              </table>
              <div style="padding: 8px 10px; display: flex; justify-content: space-between; align-items: center; border-top: 1px solid #cbd5e1; font-size: 12pt;">
                <div><strong>تاريخ الوفاة:</strong> اليوم: ......... الشهر: ......... السنة: ....................</div>
                <div><strong>الرقم الوطني للمتوفي:</strong> <span style="font-family: monospace; letter-spacing: 2px;">_ _ _ _ _ _ _ _ _ _ _</span></div>
              </div>
            </div>

            <!-- Section 2 -->
            <div style="border: 1px solid #cbd5e1; margin-bottom: 12px; border-radius: 6px; overflow: hidden;">
              <div style="background: #e2e8f0; padding: 4px 10px; font-weight: bold; font-size: 12pt; border-bottom: 1px solid #cbd5e1;">
                ثانياً: بيانات والدي المتوفي
              </div>
              <table style="width: 100%; border-collapse: collapse; font-size: 11pt; text-align: center;">
                <tr style="background: #f8fafc;">
                  <td style="border: 1px solid #cbd5e1; padding: 5px; width: 8%; font-weight: bold;" rowspan="2">الصلة</td>
                  <td style="border: 1px solid #cbd5e1; padding: 5px; font-weight: bold;" colspan="4">الاسم رباعياً</td>
                  <td style="border: 1px solid #cbd5e1; padding: 5px; width: 12%; font-weight: bold;" rowspan="2">الديانة</td>
                  <td style="border: 1px solid #cbd5e1; padding: 5px; width: 12%; font-weight: bold;" rowspan="2">الجنسية</td>
                  <td style="border: 1px solid #cbd5e1; padding: 5px; width: 12%; font-weight: bold;" rowspan="2">المهنة</td>
                  <td style="border: 1px solid #cbd5e1; padding: 5px; width: 18%; font-weight: bold;" rowspan="2">الرقم الوطني</td>
                </tr>
                <tr style="background: #f8fafc; font-size: 10pt;">
                  <td style="border: 1px solid #cbd5e1; padding: 4px;">الاسم الأول</td>
                  <td style="border: 1px solid #cbd5e1; padding: 4px;">الاسم الثاني</td>
                  <td style="border: 1px solid #cbd5e1; padding: 4px;">الاسم الثالث</td>
                  <td style="border: 1px solid #cbd5e1; padding: 4px;">اسم الجد</td>
                </tr>
                <tr>
                  <td style="border: 1px solid #cbd5e1; padding: 6px; font-weight: bold;">الأب</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;"></td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;"></td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;"></td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;"></td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">يمني</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">مسلم</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;"></td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;"></td>
                </tr>
                <tr>
                  <td style="border: 1px solid #cbd5e1; padding: 6px; font-weight: bold;">الأم</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;"></td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;"></td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;"></td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;"></td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">يمني</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;">مسلم</td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;"></td>
                  <td style="border: 1px solid #cbd5e1; padding: 6px;"></td>
                </tr>
              </table>
            </div>

            <!-- Section 3 -->
            <div style="border: 1px solid #cbd5e1; margin-bottom: 12px; border-radius: 6px; overflow: hidden; padding: 8px;">
              <div style="font-weight: bold; font-size: 12pt; border-bottom: 1px solid #cbd5e1; padding-bottom: 4px; margin-bottom: 6px;">
                ثالثاً: التأكيد على صحة البيانات لواقعة الوفاة من قبل عاقل الحارة :
              </div>
              <p style="margin: 0 0 6px 0; font-size: 11.5pt;">
                الأخ/ مدير الأحوال المدنية والسجل المدني بمديرية ........................................ محافظة ........................................
                <br>نؤكد على صحة بيانات واقعة الوفاة للأخ/ للأخت/ ................................................................................................
                <br>وقد تم تعريفنا عليه لاستكمال معاملة لديكم في الحصول على شهادة الوفاة وعلى مسؤوليتنا صحة البيانات الواردة أعلاه.
              </p>
              <div style="display: flex; justify-content: space-between; align-items: center; margin-top: 10px; font-size: 11pt;">
                <div>
                  <p style="margin: 0;">عاقل حارة: ........................</p>
                  <p style="margin: 4px 0;">مديرية: ........................</p>
                  <p style="margin: 0;">الإسم: ........................</p>
                  <p style="margin: 4px 0;">التوقيع: ........................</p>
                </div>
                <div style="width: 55px; height: 55px; border: 2px dashed #94a3b8; border-radius: 50%; display: flex; align-items: center; justify-content: center; font-size: 8pt; color: #64748b;">ختم العاقل</div>
                <div>
                  <p style="margin: 0;">عاقل الحارة ضمن المعتمدين لدينا في القسم</p>
                  <p style="margin: 2px 0;">مدير مركز شرطة / ........................</p>
                  <p style="margin: 0;">الإسم: ........................ | الرتبة: ........................</p>
                  <p style="margin: 2px 0;">التوقيع: ........................</p>
                </div>
                <div style="width: 55px; height: 55px; border: 2px dashed #94a3b8; border-radius: 50%; display: flex; align-items: center; justify-content: center; font-size: 8pt; color: #64748b;">ختم القسم</div>
              </div>
            </div>

            <!-- Section 4 -->
            <div style="border: 1px solid #cbd5e1; border-radius: 6px; overflow: hidden; padding: 8px;">
              <div style="font-weight: bold; font-size: 12pt; border-bottom: 1px solid #cbd5e1; padding-bottom: 4px; margin-bottom: 6px;">
                رابعاً: إحالة الطلب من قبل مدير السجل المدني:
              </div>
              <p style="margin: 0 0 4px 0; font-weight: bold;">استكمل المعاملة بموجب الأتي:</p>
              <p dir="rtl" style="margin: 0 0 4px 0; font-size: 11.5pt; direction: rtl; text-align: right;">1. ........................................................................................................................................................</p>
              <p dir="rtl" style="margin: 0 0 4px 0; font-size: 11.5pt; direction: rtl; text-align: right;">2. ........................................................................................................................................................</p>
              <p dir="rtl" style="margin: 0 0 8px 0; font-size: 11.5pt; direction: rtl; text-align: right;">3. ........................................................................................................................................................</p>
              <div style="display: flex; justify-content: space-between; align-items: center; font-size: 11pt;">
                <div>مدير الإدارة / الرتبة والاسم: ........................................ &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; التوقيع: ........................</div>
                <div style="width: 50px; height: 50px; border: 2px dashed #94a3b8; border-radius: 50%; display: flex; align-items: center; justify-content: center; font-size: 8pt; color: #64748b;">ختم السجل</div>
              </div>
            </div>
          </div>
        `
      }
    }
  },
  {
    id: 't1',
    title: 'سيرة ذاتية احترافية (CV)',
    category: 'word',
    subCategory: 'cv',
    description: 'قالب عصري للسيرة الذاتية متوافق مع معايير A4 والتنسيق المهني المعتمد',
    content: {
      wordState: {
        title: 'سيرة_ذاتية_احترافية.docx',
        fontFamily: 'Cairo, sans-serif',
        fontSize: 13,
        textColor: '#1e293b',
        lineSpacing: 1.6,
        margins: 'fine_02',
        customMargins: { top: 0.2, bottom: 0.2, left: 0.2, right: 0.2 },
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
            <ul dir="rtl" style="direction: rtl; text-align: right; margin: 6px 0 0 0; padding-right: 24px; padding-left: 0; list-style-position: outside;">
              <li>إدارة بنية المشاريع السحابية وتحسين الأداء بنسبة 40%.</li>
              <li>الإشراف المباشر على فريق مكون من 8 مطورين وتطبيق منهجيات Agile/Scrum.</li>
            </ul>
          </div>

          <h3 style="color: #1e3a8a; border-right: 4px solid #2563eb; padding-right: 8px; margin: 14px 0 8px 0; font-size: 13pt;">المؤهلات العلمية والشهادات</h3>
          <p style="margin: 0;">
            <strong>بكالوريوس هندسة البرمجيات ونظم المعلومات</strong> — الجامعة الوطنية (مرتبة الشرف الأولى، 2015 — 2019)
          </p>
        `
      }
    }
  },
  {
    id: 't2',
    title: 'خطاب رسمي إداري',
    category: 'word',
    subCategory: 'letter',
    description: 'نموذج خطاب حكومي أو إداري متوافق مع الهوامش والترويسة المعتمدة',
    content: {
      wordState: {
        title: 'خطاب_طلب_رسمي.docx',
        fontFamily: "'Amiri', serif",
        fontSize: 15,
        textColor: '#0f172a',
        lineSpacing: 1.8,
        margins: 'fine_02',
        customMargins: { top: 0.2, bottom: 0.2, left: 0.2, right: 0.2 },
        contentHtml: `
          <div style="display: flex; justify-content: space-between; align-items: flex-start; margin-bottom: 24px; font-weight: bold; font-family: 'Amiri', serif;">
            <div style="text-align: right;">
              <p style="margin: 0; font-size: 13pt;">بسم الله الرحمن الرحيم</p>
              <p style="margin: 4px 0 0 0;">المملكة العربية السعودية / الجمهورية اليمنية</p>
              <p style="margin: 2px 0 0 0; color: #475569;">المرجع: ط-ل-ب / 2026 / 884</p>
            </div>
            <div style="text-align: left;">
              <p style="margin: 0;">التاريخ: ${new Date().toLocaleDateString('ar-SA')}</p>
            </div>
          </div>

          <div style="text-align: center; margin: 26px 0;">
            <h2 style="margin: 0; color: #065f46; font-size: 16pt;">سعادة الأستاذ الفاضل / مدير عام الشؤون المالية والإدارية &nbsp;&nbsp;&nbsp;&nbsp; سلمه الله</h2>
            <p style="margin: 8px 0; font-size: 14pt; font-weight: bold;">السلام عليكم ورحمة الله وبركاته، وبعد،،،</p>
          </div>

          <div style="background-color: #f0fdf4; border-right: 4px solid #16a34a; padding: 10px 14px; margin-bottom: 20px; font-weight: bold; color: #166534;">
            الموضوع: طلب الموافقة على تفعيل خطة العمل وتسهيل الإجراءات التنفيذية
          </div>

          <p style="text-align: justify; text-indent: 1.2cm; line-height: 2;">
            يطيب لنا في البداية أن نرفع لسعادتكم أسمى آيات التقدير والامتنان على جهودكم الملموسة في دعم مسيرة العمل ورفع كفاءة الأداء المؤسسي.
          </p>

          <p style="text-align: justify; text-indent: 1.2cm; line-height: 2;">
            وبالإشارة إلى الموضوع أعلاه، نرفع لسعادتكم هذا الطلب للنظر والتكرم بالتوجيه بالموافقة على اعتماد بنود المعاملة المرفقة وتسهيل الإجراءات التنفيذية اللازمة وفقاً للائحة المعتمدة.
          </p>

          <div style="margin-top: 50px; text-align: left; padding-left: 40px; font-family: 'Amiri', serif;">
            <p style="margin: 0; font-weight: bold; font-size: 14pt;">وتفضلوا بقبول فائق الاحترام والتقدير،،،</p>
            <br>
            <p style="margin: 0; font-weight: bold; font-size: 13pt;">مقدم الطلب / المهندس المسؤول</p>
          </div>
        `
      }
    }
  },
  {
    id: 't3',
    title: 'مذكرة قضائية - لائحة حصر المطالبات',
    category: 'word',
    subCategory: 'legal',
    description: 'قالب مذكرة قضائية شاملة: لائحة حصر المطالبات وإثبات خيانة الأمانة والعقوق مع طلب الحجز التحفظي',
    content: {
      wordState: {
        title: 'مذكرة_قضائية_لائحة_حصر_المطالبات.docx',
        fontFamily: "'Amiri', serif",
        fontSize: 14,
        textColor: '#0f172a',
        lineSpacing: 1.8,
        margins: 'fine_02',
        customMargins: { top: 0.2, bottom: 0.2, left: 0.2, right: 0.2 },
        contentHtml: `
          <div style="font-family: 'Amiri', serif; font-size: 14pt; line-height: 2.0; text-align: right; color: #0f172a;">
            <p style="text-align: center; font-weight: bold; font-size: 16pt; margin-bottom: 20px;">﷽</p>
            <p style="font-weight: bold; margin-bottom: 12px; font-size: 15pt;">أمام محكمة القفر الابتدائية</p>
            
            <p style="margin-bottom: 8px;"><strong>المدعون:</strong><br>
            نبات عبدالله فارع الرصاص (الأم) وبقية الورثة المذكورين سلفاً.<br>
            عنهم وعن نفسه وكيلهم المفوض: المحامي/ مناف مسعد غلاب.</p>
            
            <p style="margin-bottom: 16px;"><strong>المدعى عليه:</strong><br>
            أنس مسعد محمد راجح غلاب.</p>
            
            <p style="font-weight: bold; margin-bottom: 16px; text-align: center; font-size: 14pt;">
              فضيلة القاضي العلامة/ رئيس محكمة القفر الابتدائية ....................................الأكرم<br>
              تحية طيبة وبعد،،،
            </p>
            
            <p style="font-weight: bold; margin-bottom: 16px; background-color: #f8fafc; border-right: 4px solid #2563eb; padding: 10px 14px; font-size: 14.5pt;">
              الموضوع: لائحة حصر المطالبات وإثبات خيانة الأمانة والعقوق، مع طلب مستعجل بالحجز التحفظي والمنع من التصرف قبل القسمة.
            </p>
            
            <p style="text-align: justify; text-indent: 1.2cm; margin-bottom: 14px;">
              بإيجاز واختصار، نتقدم لعدالتكم بهذه اللائحة المقترنة بالطلب المستعجل لحماية التركة وفصل الحقوق الثابتة شرعاً وقانوناً قبل الشروع في فصول القسمة، وذلك وفقاً للآتي:
            </p>
            
            <p style="font-weight: bold; color: #1e3a8a; margin-top: 20px; margin-bottom: 8px; font-size: 14pt;">أولاً: المبررات القانونية للطلب المستعجل (معادلة الخطر الداهم):</p>
            <ol dir="rtl" style="direction: rtl; text-align: right; margin: 0 0 20px 0; padding-right: 24px; padding-left: 0; list-style-position: outside;">
              <li style="margin-bottom: 12px; text-align: justify;"><strong>نزع الحماية عن المكتسبات المقيدة غشاً:</strong> إن كافة العقارات والأراضي (وفي مقدمتها نصيب العم يحيى في المنزل القديم، وما شمله جدول الحصر) هي "مكتسبات مقيدة باسم المدعى عليه الشخصي غشاً وتدليساً". وتواجد اسمه في البصائر ليس دليلاً على الملكية، بل هو "أداة جريمة مدنية" استغل فيها ثقة والدته وإخوانه بعد أن تسلم أثمان الشراء منهم عداً ونقداً دون أن يساهم بفلس واحد، وبإقرار الأم وجميع الورثة، مما يوجب تجميدها فوراً.</li>
              <li style="margin-bottom: 12px; text-align: justify;"><strong>تفكيك ثغرة "التصرف بظاهر المستندات":</strong> يملك المدعى عليه حالياً "قدرة ظاهرية" خطيرة تمكنه من خداع الأمناء الشرعيين ومكتب السجل العقاري للبيع أو الرهن بناءً على ظاهر الأوراق المكتوبة باسمه. ولأن منعه وحده قد لا يكفي إذا قرر البيع خفية، فإن الضرورة تقتضي إصدار أوامر موازية ومباشرة للجهات الرسمية والأمناء لكبح هذا الخطر.</li>
            </ol>
            
            <p style="font-weight: bold; color: #1e3a8a; margin-top: 20px; margin-bottom: 8px; font-size: 14pt;">ثانياً: الديون العينية الممتازة بحق الوالدة والتركة:</p>
            <ul dir="rtl" style="direction: rtl; text-align: right; margin: 0 0 20px 0; padding-right: 24px; padding-left: 0; list-style-position: outside;">
              <li style="margin-bottom: 8px; text-align: justify;">إلزام المدعى عليه والتركة فوراً بتسليم الدين العيني للأم (نبات عبدالله الرصاص) ومقداره (45.5 جرام) ذهب عيار (21)، المقترض من المورث لشراء نصيب العم يحيى في المنزل القديم.</li>
              <li style="margin-bottom: 8px; text-align: justify;">إخراج مبلغ (1,500,000 ريال) مقابل تكاليف علاج المورث، ومبلغ (300,000 ريال) مقابل مخاسير الدفن.</li>
            </ul>
            
            <p style="font-weight: bold; color: #1e3a8a; margin-top: 20px; margin-bottom: 8px; font-size: 14pt;">ثالثاً: حماية حقوق القاصر والمساواة الشرعية:</p>
            <ul dir="rtl" style="direction: rtl; text-align: right; margin: 0 0 20px 0; padding-right: 24px; padding-left: 0; list-style-position: outside;">
              <li style="margin-bottom: 8px; text-align: justify;">إلزام المدعى عليه والتركة بتوفير مبلغ (3,000,000 ريال) لتكاليف زواج الأخ القاصر، أسوة بالمدعى عليه الذي استأثر بذات المبلغ لزواجه دون المساهمة فيه وتغطية الورثة لـ 40% منه و60% من بيع الجنبية.</li>
            </ul>
            
            <p style="font-weight: bold; color: #1e3a8a; margin-top: 20px; margin-bottom: 8px; font-size: 14pt;">رابعاً: تسليم البصائر والمنقولات المغتصبة بحوزة المدعى عليه:</p>
            <ul dir="rtl" style="direction: rtl; text-align: right; margin: 0 0 20px 0; padding-right: 24px; padding-left: 0; list-style-position: outside;">
              <li style="margin-bottom: 8px; text-align: justify;">إلزام المدعى عليه إلزاماً صارماً بتسليم أصول البصائر والمحررات الخاصة بالعقارات والمكتسبات لإعادتها باسم التركة.</li>
              <li style="margin-bottom: 8px; text-align: justify;">إلزام المدعى عليه بالرد والتسليم الفوري للمقتنيات التالية:
                <ul dir="rtl" style="direction: rtl; text-align: right; margin-top: 4px; padding-right: 24px; padding-left: 0; list-style-position: outside;">
                  <li>3 بنادق كلاشنكوف: (عطفة روسي رقم 11 - كرسي روسي - رجل ألماني).</li>
                  <li>5 رؤوس أبقار مخيرة (شاملة البقرة المنهوبة ليلاً).</li>
                  <li>4 اسطوانات غاز منزلي.</li>
                  <li>كافة الأصول والمنقولات والمبالغ النقدية والعينية الواردة في جدول الحصر المرفق.</li>
                </ul>
              </li>
            </ul>
            
            <p style="font-weight: bold; color: #1e3a8a; margin-top: 20px; margin-bottom: 8px; font-size: 14pt;">خامساً: الطلبات الختامية القطعية:</p>
            <ol dir="rtl" style="direction: rtl; text-align: right; margin: 0 0 20px 0; padding-right: 24px; padding-left: 0; list-style-position: outside;">
              <li style="margin-bottom: 8px; text-align: justify;">وبصفة مستعجلة وولائية: إيقاع الحجز التحفظي الفوري على كافة الأراضي والمكتسبات والعقارات المقيدة باسم المدعى عليه حيلة وتدليساً (بما فيها نصيب العم يحيى في المنزل القديم وما ورد بجدول الحصر)، وإصدار أمر قضائي موازٍ ومباشر موجه لمكتب السجل العقاري والأمناء الشرعيين بحظر توثيق أو تسجيل أي تصرف ناقل للملكية صادراً عنه.</li>
              <li style="margin-bottom: 8px; text-align: justify;">إلزام المدعى عليه برد وتسليم كافة المبالغ، الذهب، البصائر، والمنقولات الموضحة أعلاه إلى الوالدة والورثة قبل فتح إجراءات القسمة.</li>
              <li style="margin-bottom: 8px; text-align: justify;">ندب لجنة خبرة محاسبية وفنية لحصر التركة والتحري عن ذمة المدعى عليه وتقديم تقريرها خلال 30 يوماً.</li>
              <li style="margin-bottom: 8px; text-align: justify;">إلزام المدعى عليه بدفع (3,000,000 ريال) تعويضاً عن الأضرار ومخاسير التقاضي وأتعاب المحاماة منذ 2019م.</li>
              <li style="margin-bottom: 8px; text-align: justify;">الحكم بفسخ أي تصرفات قانونية قام بها المدعى عليه على أموال التركة، وتطبيق العقوبات التعزيرية عليه جزاء عقوقه وخيانته للأمانة.</li>
            </ol>
            
            <p style="margin-top: 20px; text-align: justify;">نتمسك بكافة حقوقنا المشروعة السابقة واللاحقة.</p>
            <p style="font-weight: bold; margin-top: 10px; margin-bottom: 30px;">ودمتم سنداً وعوناً للحق،،،</p>
            
            <div style="margin-top: 40px; text-align: left; padding-left: 40px; font-family: 'Amiri', serif;">
              <p style="margin: 0; font-weight: bold;">عن المدعين/ وكيلهم المفوض:</p>
              <p style="margin: 4px 0; font-weight: bold; color: #1e3a8a;">المحامي / مناف مسعد غلاب.</p>
              <p style="margin: 0;">التوقيع: .................................................</p>
              <p style="margin: 4px 0;">التاريخ: 2026/11/11م</p>
            </div>
          </div>
        `
      }
    }
  },
  {
    id: 't4',
    title: 'جداول ميزانية الشركة الشهرية',
    category: 'excel',
    subCategory: 'budget',
    description: 'جدول حسابات المصروفات والإيرادات التلقائية مع معادلات الجمع وتوزيع الميزانية',
    content: {
      excelData: {
        title: 'ميزانية_الشركة_الشهرية.xlsx',
        cells: {
          'A1': { value: 'بيان الميزانية الشهرية' }, 'B1': { value: 'المخطط ($)' }, 'C1': { value: 'الفعلي ($)' }, 'D1': { value: 'الفرق ($)' },
          'A2': { value: 'الرواتب والأجور' }, 'B2': { value: '25000' }, 'C2': { value: '24500' }, 'D2': { value: '=B2-C2' },
          'A3': { value: 'إيجار المكاتب' }, 'B3': { value: '6000' }, 'C3': { value: '6000' }, 'D3': { value: '=B3-C3' },
          'A4': { value: 'خدمات برمجية وسحابية' }, 'B4': { value: '3500' }, 'C4': { value: '3200' }, 'D4': { value: '=B4-C4' },
          'A5': { value: 'التسويق والإعلانات' }, 'B5': { value: '8000' }, 'C5': { value: '8500' }, 'D5': { value: '=B5-C5' },
          'A6': { value: 'المجموع الإجمالي' }, 'B6': { value: '=SUM(B2:B5)' }, 'C6': { value: '=SUM(C2:C5)' }, 'D6': { value: '=B6-C6' }
        }
      }
    }
  },
  {
    id: 't5',
    title: 'تتبع المشاريع (Gantt/Tasks)',
    category: 'excel',
    subCategory: 'budget',
    description: 'جدول متابعة المهام وجداول الزمنية للمشاريع وحالات الإنجاز والمسؤولين',
    content: {
      excelData: {
        title: 'تتبع_المهام_والمشاريع.xlsx',
        cells: {
          'A1': { value: 'اسم المهمة' }, 'B1': { value: 'المسؤول' }, 'C1': { value: 'تاريخ البداية' }, 'D1': { value: 'تاريخ التسليم' }, 'E1': { value: 'الحالة' },
          'A2': { value: 'تصميم واجهة المستخدم' }, 'B2': { value: 'أحمد علي' }, 'C2': { value: '2026-11-01' }, 'D2': { value: '2026-11-07' }, 'E2': { value: 'مكتمل ✓' },
          'A3': { value: 'تطوير خادم WebSockets' }, 'B3': { value: 'سارة خالد' }, 'C3': { value: '2026-11-03' }, 'D3': { value: '2026-11-10' }, 'E3': { value: 'قيد التنفيذ' },
          'A4': { value: 'اختبار الأداء والأمان' }, 'B4': { value: 'محمد حسن' }, 'C4': { value: '2026-11-08' }, 'D4': { value: '2026-11-15' }, 'E4': { value: 'قيد الانتظار' }
        }
      }
    }
  }
];

interface TemplateLibraryModalProps {
  onSelectTemplate: (template: Template) => void;
  onClose: () => void;
  isOpen?: boolean;
  currentWordState?: WordDocumentState;
  onImportCanvaFile?: () => void;
  onCreateFromPastedContent?: (title: string, contentHtml: string) => void;
}

const mapCustomToTemplate = (item: CustomSavedWordTemplate): Template => ({
  id: item.id,
  title: item.title,
  category: 'word',
  subCategory: item.subCategory === 'legal' ? 'legal' : 'custom',
  isCustom: true,
  isBuiltIn: Boolean(item.isBuiltIn),
  pageCountLabel: item.pageCountLabel || 'A4 RTL',
  sourceUrl: item.sourceUrl,
  description: item.description,
  content: {
    wordState: item.wordState,
  },
});

export const TemplateLibraryModal: React.FC<TemplateLibraryModalProps> = ({ 
  onSelectTemplate, 
  onClose,
  isOpen = true,
  currentWordState,
  onImportCanvaFile,
  onCreateFromPastedContent,
}) => {
  const [selectedFilter, setSelectedFilter] = useState<'all' | 'word' | 'excel'>('all');
  const [selectedSubCategory, setSelectedSubCategory] = useState<string>('all');
  const [customTemplates, setCustomTemplates] = useState<CustomSavedWordTemplate[]>(() =>
    typeof window !== 'undefined' ? loadCustomWordTemplates() : BUILTIN_CUSTOM_TEMPLATES
  );
  const [showCanvaPastePanel, setShowCanvaPastePanel] = useState(false);
  const [pasteDocTitle, setPasteDocTitle] = useState('مستند_مستورد_من_Canva.docx');
  const [pasteText, setPasteText] = useState('');
  const [copiedLinkId, setCopiedLinkId] = useState<string | null>(null);
  const [showSaveCustomForm, setShowSaveCustomForm] = useState(false);
  const [newCustomTitle, setNewCustomTitle] = useState('');
  const [newCustomDesc, setNewCustomDesc] = useState('');

  useEffect(() => {
    if (isOpen && typeof window !== 'undefined') {
      setCustomTemplates(loadCustomWordTemplates());
      setShowCanvaPastePanel(false);
      setShowSaveCustomForm(false);
    }
  }, [isOpen]);

  if (!isOpen) return null;

  const userSavedTemplates: Template[] = customTemplates
    .filter((item) => item.id !== LEGAL_CLOSING_TEMPLATE_ID)
    .map(mapCustomToTemplate);

  const combinedList: Template[] = [...userSavedTemplates, ...templateList];

  const filteredList = combinedList.filter(t => {
    if (selectedFilter !== 'all' && t.category !== selectedFilter) return false;
    if (selectedSubCategory === 'custom') {
      return Boolean(t.isCustom || t.subCategory === 'custom');
    }
    if (selectedSubCategory !== 'all' && t.subCategory !== selectedSubCategory) return false;
    return true;
  });

  const handleSaveCurrentDocAsCustom = () => {
    if (!currentWordState) return;
    const baseTitle = newCustomTitle.trim() || currentWordState.title.replace(/\.(docx|doc)$/i, '') || 'نموذج مخصص';
    const updated = saveCustomWordTemplate(
      baseTitle,
      newCustomDesc.trim() || 'نموذج مخصص محفوظ من المستند الحالي بصيغة A4 RTL قابل للتعديل الكامل.',
      currentWordState
    );
    setCustomTemplates(updated);
    setNewCustomTitle('');
    setNewCustomDesc('');
    setShowSaveCustomForm(false);
    setSelectedFilter('all');
    setSelectedSubCategory('custom');
  };

  const handleDeleteUserCustomTemplate = (e: React.MouseEvent, id: string) => {
    e.stopPropagation();
    const updated = deleteCustomWordTemplate(id);
    setCustomTemplates(updated);
  };

  const handleApplyPastedCanvaText = () => {
    const trimmed = pasteText.trim();
    if (!trimmed) return;
    const html = plainTextToPrintHtml(trimmed, 1.65);
    const cleanTitle = (pasteDocTitle.trim() || 'مستند_مستورد.docx').replace(/\.(docx|doc)$/i, '') + '.docx';

    if (onCreateFromPastedContent) {
      onCreateFromPastedContent(cleanTitle, html);
      onClose();
      return;
    }

    onSelectTemplate({
      id: `pasted_${Date.now()}`,
      title: cleanTitle,
      category: 'word',
      subCategory: 'custom',
      isCustom: true,
      description: 'مستند مستورد بالنص المباشر جاهز للتحرير',
      content: {
        wordState: {
          title: cleanTitle,
          paperSize: 'A4',
          orientation: 'portrait',
          direction: 'rtl',
          textAlign: 'right',
          fontFamily: "'Amiri', 'Traditional Arabic', serif",
          fontSize: 14,
          lineSpacing: 1.65,
          margins: 'narrow',
          customMargins: { top: 1.27, bottom: 1.27, left: 1.27, right: 1.27 },
          pageBgColor: '#ffffff',
          isReadingMode: false,
          viewLayoutMode: 'paginated',
          showPageBreaks: true,
          contentHtml: html,
        },
      },
    });
    onClose();
  };

  return (
    <div className="fixed inset-0 bg-black/60 backdrop-blur-xs flex items-center justify-center z-[200] p-3 sm:p-5 select-none font-sans" dir="rtl">
      <div className="bg-white dark:bg-slate-900 rounded-2xl shadow-2xl border border-slate-200 dark:border-slate-800 p-5 sm:p-6 max-w-4xl w-full max-h-[88vh] overflow-hidden flex flex-col animate-in fade-in zoom-in-95 duration-200 text-right">
        
        {/* Header */}
        <div className="flex justify-between items-center pb-3 border-b border-slate-200 dark:border-slate-800 shrink-0">
          <div className="flex items-center gap-2.5">
            <div className="w-9 h-9 rounded-xl bg-blue-600/10 border border-blue-500/20 flex items-center justify-center text-blue-600 dark:text-blue-400">
              <Sparkles className="w-5 h-5" />
            </div>
            <div>
              <h2 className="text-base sm:text-lg font-black text-slate-900 dark:text-white flex items-center gap-2">
                <span>مكتبة القوالب الاحترافية والمخصصة</span>
                <span className="text-[10px] bg-blue-100 text-blue-800 dark:bg-blue-900/50 dark:text-blue-300 font-bold px-2 py-0.5 rounded-full font-mono">
                  PRO Templates
                </span>
              </h2>
              <p className="text-xs text-slate-500 dark:text-slate-400">اختر قالباً جاهزاً أو من النماذج المخصصة لإنشاء مستند A4 قابل للتحرير بنقرة واحدة</p>
            </div>
          </div>
          
          <button 
            onClick={onClose} 
            className="w-8 h-8 rounded-lg bg-slate-100 hover:bg-slate-200 dark:bg-slate-800 dark:hover:bg-slate-700 text-slate-500 hover:text-rose-600 transition flex items-center justify-center cursor-pointer"
            title="إغلاق النافذة"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Filter Category Tabs & SubCategories */}
        <div className="flex flex-wrap items-center justify-between gap-2 pt-3 pb-2 border-b border-slate-100 dark:border-slate-800 shrink-0">
          <div className="flex items-center gap-2">
            <button
              onClick={() => { setSelectedFilter('all'); setSelectedSubCategory('all'); }}
              className={`px-3 py-1.5 rounded-xl text-xs font-bold transition cursor-pointer ${
                selectedFilter === 'all' && selectedSubCategory === 'all'
                  ? 'bg-slate-900 text-white shadow-xs'
                  : 'bg-slate-100 text-slate-700 hover:bg-slate-200 dark:bg-slate-800 dark:text-slate-300'
              }`}
            >
              الكل ({combinedList.length})
            </button>
            <button
              onClick={() => { setSelectedFilter('word'); setSelectedSubCategory('all'); }}
              className={`flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-bold transition cursor-pointer ${
                selectedFilter === 'word' && selectedSubCategory !== 'custom'
                  ? 'bg-blue-600 text-white shadow-xs'
                  : 'bg-blue-50 text-blue-800 hover:bg-blue-100 dark:bg-blue-950/40 dark:text-blue-300'
              }`}
            >
              <FileText className="w-3.5 h-3.5" />
              <span>مستندات وورد</span>
            </button>
            <button
              onClick={() => { setSelectedFilter('excel'); setSelectedSubCategory('all'); }}
              className={`flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-bold transition cursor-pointer ${
                selectedFilter === 'excel'
                  ? 'bg-emerald-600 text-white shadow-xs'
                  : 'bg-emerald-50 text-emerald-800 hover:bg-emerald-100 dark:bg-emerald-950/40 dark:text-emerald-300'
              }`}
            >
              <TableIcon className="w-3.5 h-3.5" />
              <span>جداول إكسل</span>
            </button>
          </div>

          {/* Subcategory Filter Buttons */}
          <div className="flex items-center gap-1.5 overflow-x-auto scrollbar-none py-1">
            <button
              onClick={() => setSelectedSubCategory('all')}
              className={`px-2.5 py-1 rounded-lg text-[11px] font-semibold transition cursor-pointer ${selectedSubCategory === 'all' ? 'bg-indigo-600 text-white' : 'bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-400'}`}
            >
              جميع الفئات
            </button>
            <button
              onClick={() => { setSelectedFilter('word'); setSelectedSubCategory('custom'); }}
              className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-[11px] font-bold transition cursor-pointer ${selectedSubCategory === 'custom' ? 'bg-amber-600 text-white shadow-xs' : 'bg-amber-50 dark:bg-amber-950/40 text-amber-800 dark:text-amber-300 border border-amber-200 dark:border-amber-800/60'}`}
            >
              <Star className="w-3 h-3" />
              <span>النماذج والقوالب المخصصة ({combinedList.filter((t) => t.isCustom || t.subCategory === 'custom').length})</span>
            </button>
            <button
              onClick={() => setSelectedSubCategory('legal')}
              className={`px-2.5 py-1 rounded-lg text-[11px] font-semibold transition cursor-pointer ${selectedSubCategory === 'legal' ? 'bg-indigo-600 text-white' : 'bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-400'}`}
            >
              مذكرات قضائية ⚖️
            </button>
            <button
              onClick={() => setSelectedSubCategory('letter')}
              className={`px-2.5 py-1 rounded-lg text-[11px] font-semibold transition cursor-pointer ${selectedSubCategory === 'letter' ? 'bg-indigo-600 text-white' : 'bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-400'}`}
            >
              خطابات رسمية ✉️
            </button>
            <button
              onClick={() => setSelectedSubCategory('cv')}
              className={`px-2.5 py-1 rounded-lg text-[11px] font-semibold transition cursor-pointer ${selectedSubCategory === 'cv' ? 'bg-indigo-600 text-white' : 'bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-400'}`}
            >
              سير ذاتية 👤
            </button>
            <button
              onClick={() => setSelectedSubCategory('budget')}
              className={`px-2.5 py-1 rounded-lg text-[11px] font-semibold transition cursor-pointer ${selectedSubCategory === 'budget' ? 'bg-indigo-600 text-white' : 'bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-400'}`}
            >
              جداول ميزانية 📊
            </button>
          </div>
        </div>

        {/* Custom Templates Actions & Canva Import Helper Bar */}
        <div className="mt-2.5 bg-slate-50 dark:bg-slate-800/70 border border-slate-200 dark:border-slate-700 rounded-xl p-2.5 flex flex-wrap items-center justify-between gap-2 text-xs shrink-0">
          <div className="text-[11px] text-slate-600 dark:text-slate-300 leading-relaxed">
            <strong className="text-slate-800 dark:text-white">استيراد محتوى Canva أو قوالب مخصصة:</strong>{' '}
            لفتح تصميم أو مستند من رابط Canva، صدّره من Canva كملف <strong>PDF</strong> أو <strong>نص</strong> ثم ارفعه أو الصقه مباشرة داخل المحرر.
          </div>
          <div className="flex flex-wrap items-center gap-1.5">
            {currentWordState && (
              <button
                type="button"
                onClick={() => {
                  setNewCustomTitle(currentWordState.title.replace(/\.(docx|doc)$/i, ''));
                  setShowSaveCustomForm((v) => !v);
                  setShowCanvaPastePanel(false);
                }}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-amber-600 hover:bg-amber-700 text-white font-bold text-[11px] transition cursor-pointer"
              >
                <PlusCircle className="w-3.5 h-3.5" />
                <span>حفظ الحالي كقالب مخصص</span>
              </button>
            )}
            {onImportCanvaFile && (
              <button
                type="button"
                onClick={onImportCanvaFile}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white font-bold text-[11px] transition cursor-pointer"
              >
                <Upload className="w-3.5 h-3.5" />
                <span>رفع PDF / نص مُصدّر</span>
              </button>
            )}
            <button
              type="button"
              onClick={() => {
                setShowCanvaPastePanel((v) => !v);
                setShowSaveCustomForm(false);
              }}
              className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-white dark:bg-slate-700 hover:bg-slate-100 dark:hover:bg-slate-600 border border-slate-300 dark:border-slate-600 text-slate-800 dark:text-slate-100 font-bold text-[11px] transition cursor-pointer"
            >
              <ClipboardPaste className="w-3.5 h-3.5 text-indigo-600 dark:text-indigo-400" />
              <span>لصق نص من Canva</span>
            </button>
          </div>
        </div>

        {/* Save Current Document as Custom Template Inline Panel */}
        {showSaveCustomForm && currentWordState && (
          <div className="mt-2 bg-amber-50/70 dark:bg-amber-950/30 border border-amber-200 dark:border-amber-800 rounded-xl p-3 space-y-2 shrink-0">
            <div className="text-xs font-bold text-amber-900 dark:text-amber-200">
              حفظ المستند المفتوح حالياً ضمن «النماذج والقوالب المخصصة»
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
              <input
                type="text"
                value={newCustomTitle}
                onChange={(e) => setNewCustomTitle(e.target.value)}
                placeholder="اسم القالب المخصص..."
                className="px-3 py-1.5 rounded-lg border border-amber-300 dark:border-amber-700 bg-white dark:bg-slate-800 text-xs text-slate-900 dark:text-white"
              />
              <input
                type="text"
                value={newCustomDesc}
                onChange={(e) => setNewCustomDesc(e.target.value)}
                placeholder="وصف مختصر للقالب (اختياري)..."
                className="px-3 py-1.5 rounded-lg border border-amber-300 dark:border-amber-700 bg-white dark:bg-slate-800 text-xs text-slate-900 dark:text-white"
              />
            </div>
            <div className="flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setShowSaveCustomForm(false)}
                className="px-3 py-1 rounded-lg text-xs font-semibold text-slate-600 hover:bg-slate-200/70 cursor-pointer"
              >
                إلغاء
              </button>
              <button
                type="button"
                onClick={handleSaveCurrentDocAsCustom}
                className="px-3.5 py-1 rounded-lg text-xs font-bold bg-amber-600 hover:bg-amber-700 text-white cursor-pointer"
              >
                حفظ في القوالب المخصصة ✓
              </button>
            </div>
          </div>
        )}

        {/* Paste Text Exported from Canva Inline Panel */}
        {showCanvaPastePanel && (
          <div className="mt-2 bg-indigo-50/70 dark:bg-indigo-950/30 border border-indigo-200 dark:border-indigo-800 rounded-xl p-3 space-y-2 shrink-0">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-bold text-indigo-950 dark:text-indigo-200">
                لصق محتوى نصي مُصدّر من Canva لإنشاء مستند A4 RTL قابل للتحرير فوراً
              </span>
              <input
                type="text"
                value={pasteDocTitle}
                onChange={(e) => setPasteDocTitle(e.target.value)}
                placeholder="اسم المستند.docx"
                className="px-2.5 py-1 rounded-lg border border-indigo-300 dark:border-indigo-700 bg-white dark:bg-slate-800 text-xs text-slate-900 dark:text-white w-52"
              />
            </div>
            <textarea
              rows={4}
              value={pasteText}
              onChange={(e) => setPasteText(e.target.value)}
              placeholder="الصق هنا النص المنسوخ أو المُصدّر من مستند Canva..."
              className="w-full px-3 py-2 rounded-lg border border-indigo-300 dark:border-indigo-700 bg-white dark:bg-slate-800 text-xs text-slate-900 dark:text-white leading-relaxed"
            />
            <div className="flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setShowCanvaPastePanel(false)}
                className="px-3 py-1 rounded-lg text-xs font-semibold text-slate-600 hover:bg-slate-200/70 cursor-pointer"
              >
                إلغاء
              </button>
              <button
                type="button"
                onClick={handleApplyPastedCanvaText}
                disabled={!pasteText.trim()}
                className="px-4 py-1.5 rounded-lg text-xs font-bold bg-indigo-600 hover:bg-indigo-700 disabled:opacity-50 text-white cursor-pointer"
              >
                فتح كمستند وورد قابل للتحرير ✓
              </button>
            </div>
          </div>
        )}

        {/* Templates Grid */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3.5 mt-3 overflow-y-auto pr-1 pb-2 flex-1">
          {filteredList.map((tpl) => {
            const isWord = tpl.category === 'word';
            const isLegal = tpl.subCategory === 'legal';
            const isCustomCard = Boolean(tpl.isCustom || tpl.subCategory === 'custom');

            return (
              <div 
                key={tpl.id} 
                onClick={() => { 
                  onSelectTemplate(tpl); 
                  onClose(); 
                }}
                className={`group border rounded-2xl p-4 cursor-pointer transition-all duration-200 flex flex-col justify-between hover:scale-[1.01] ${
                  isLegal
                    ? 'border-amber-300 hover:border-amber-500 hover:shadow-lg bg-gradient-to-b from-amber-50/40 to-white dark:from-slate-800 dark:to-slate-800/80'
                    : isCustomCard
                      ? 'border-indigo-300 hover:border-indigo-500 hover:shadow-lg bg-gradient-to-b from-indigo-50/30 to-white dark:from-slate-800 dark:to-slate-800/80'
                      : isWord 
                        ? 'border-blue-200 hover:border-blue-500 hover:shadow-md bg-gradient-to-b from-white to-blue-50/20 dark:from-slate-800 dark:to-slate-800/80' 
                        : 'border-emerald-200 hover:border-emerald-500 hover:shadow-md bg-gradient-to-b from-white to-emerald-50/20 dark:from-slate-800 dark:to-slate-800/80'
                }`}
              >
                <div>
                  <div className="flex items-center justify-between gap-1.5 mb-2">
                    <div className="flex items-center gap-1.5 flex-wrap">
                      <span className={`inline-flex items-center gap-1 text-[11px] font-extrabold px-2.5 py-0.5 rounded-full ${
                        isLegal
                          ? 'text-amber-800 bg-amber-100 dark:bg-amber-900/60 dark:text-amber-300'
                          : isCustomCard
                            ? 'text-indigo-800 bg-indigo-100 dark:bg-indigo-900/60 dark:text-indigo-300'
                            : isWord 
                              ? 'text-blue-700 bg-blue-100 dark:bg-blue-900/60 dark:text-blue-300' 
                              : 'text-emerald-700 bg-emerald-100 dark:bg-emerald-900/60 dark:text-emerald-300'
                      }`}>
                        {isLegal ? <Scale className="w-3 h-3" /> : isCustomCard ? <Star className="w-3 h-3" /> : isWord ? <FileText className="w-3 h-3" /> : <TableIcon className="w-3 h-3" />}
                        <span>{isLegal ? 'مذكرة قضائية' : isCustomCard ? 'قالب مخصص' : isWord ? 'مستند نصي' : 'جدول بيانات'}</span>
                      </span>
                      {tpl.isCustom && (
                        <span className="text-[10px] font-bold px-2 py-0.5 rounded-full bg-slate-900 text-white dark:bg-amber-500 dark:text-slate-950">
                          {tpl.pageCountLabel || 'مخصص'}
                        </span>
                      )}
                    </div>

                    {tpl.isCustom && !tpl.isBuiltIn ? (
                      <button
                        type="button"
                        onClick={(e) => handleDeleteUserCustomTemplate(e, tpl.id)}
                        className="p-1 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition cursor-pointer"
                        title="حذف القالب المخصص"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    ) : (
                      <span className="text-[10px] text-slate-400 font-mono shrink-0">A4 RTL</span>
                    )}
                  </div>

                  <h3 className="font-bold text-slate-900 dark:text-white text-sm group-hover:text-blue-600 transition leading-snug">
                    {tpl.title}
                  </h3>
                  <p className="text-xs text-slate-500 dark:text-slate-400 mt-1.5 leading-relaxed">
                    {tpl.description}
                  </p>

                  {tpl.sourceUrl && (
                    <div
                      onClick={(e) => e.stopPropagation()}
                      className="mt-2.5 flex items-center justify-between gap-2 bg-slate-100/80 dark:bg-slate-900/60 border border-slate-200 dark:border-slate-700 rounded-lg px-2 py-1 text-[10px] text-slate-600 dark:text-slate-300"
                    >
                      <span className="inline-flex items-center gap-1 truncate font-mono" dir="ltr">
                        <ExternalLink className="w-3 h-3 text-blue-600 shrink-0" />
                        <span className="truncate">{tpl.sourceUrl}</span>
                      </span>
                      <button
                        type="button"
                        onClick={(e) => {
                          e.stopPropagation();
                          navigator.clipboard?.writeText(tpl.sourceUrl || '');
                          setCopiedLinkId(tpl.id);
                          setTimeout(() => setCopiedLinkId(null), 1800);
                        }}
                        className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-white dark:bg-slate-800 border border-slate-300 dark:border-slate-600 text-[10px] font-bold hover:bg-blue-50 cursor-pointer shrink-0"
                        title="نسخ رابط مرجع Canva"
                      >
                        <Copy className="w-2.5 h-2.5" />
                        <span>{copiedLinkId === tpl.id ? 'نُسخ' : 'نسخ'}</span>
                      </button>
                    </div>
                  )}
                </div>

                <div className="mt-4 pt-2.5 border-t border-slate-100 dark:border-slate-700/60 flex items-center justify-between text-xs font-bold text-slate-700 dark:text-slate-300 group-hover:text-blue-600">
                  <span>فتح وإنشاء مستند قابل للتحرير</span>
                  <div className={`w-6 h-6 rounded-lg flex items-center justify-center transition ${
                    isLegal ? 'bg-amber-600 text-white' : isCustomCard ? 'bg-indigo-600 text-white' : isWord ? 'bg-blue-600 text-white' : 'bg-emerald-600 text-white'
                  }`}>
                    <Check className="w-3.5 h-3.5" />
                  </div>
                </div>
              </div>
            );
          })}
        </div>

        {/* Modal Footer */}
        <div className="pt-3 border-t border-slate-200 dark:border-slate-800 flex items-center justify-between text-xs text-slate-500 shrink-0">
          <span>💡 يفتح كل قالب في صفحة A4 باتجاه RTL مع حرية كاملة في القراءة والكتابة والتعديل والحذف والإضافة.</span>
          <button
            onClick={onClose}
            className="px-4 py-1.5 bg-slate-100 hover:bg-slate-200 dark:bg-slate-800 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-300 rounded-xl font-bold transition cursor-pointer"
          >
            إغلاق
          </button>
        </div>

      </div>
    </div>
  );
};
