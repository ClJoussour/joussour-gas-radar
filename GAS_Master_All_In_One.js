// =============================================
// الخطوة 0: التنظيف الشامل
// تمسح كل شيء (غلاف، فهرس، ملخص) لتعيد المستند نظيفاً
// =============================================
function step0_cleanup() {
  var doc = DocumentApp.getActiveDocument();
  var body = doc.getBody();
  
  var toRemove = [];
  var limit = Math.min(body.getNumChildren(), 150); // مسح أول 150 عنصر كحد أقصى
  
  for (var i = 0; i < limit; i++) {
    var child = body.getChild(i);
    
    // نتوقف فور الوصول إلى المحتوى الحقيقي
    if (child.getType() === DocumentApp.ElementType.PARAGRAPH) {
      var t = child.asParagraph().getText().trim();
      if (t.indexOf("الباب التمهيدي") !== -1 && t.indexOf("هوية النادي") !== -1) {
        break; // وصلنا للمحتوى، أوقف جمع العناصر للحذف
      }
    }
    toRemove.push(i);
  }
  
  // الحذف من الأسفل للأعلى لكي لا تتغير أرقام الفهارس أثناء الحذف
  var removed = toRemove.length;
  for (var j = toRemove.length - 1; j >= 0; j--) {
    if (body.getNumChildren() > 1) {
      body.removeChild(body.getChild(toRemove[j]));
    }
  }
  
  DocumentApp.getUi().alert("تم مسح " + removed + " عنصر بنجاح!\nالمستند الآن نظيف وجاهز.\n\nالآن شغّل: step1_coverPage");
}


// =============================================
// الخطوة 1: الغلاف
// =============================================
function step1_coverPage() {
  var doc = DocumentApp.getActiveDocument();
  var body = doc.getBody();
  
  var darkBlue = "#1a365d";
  var gold = "#b7791f";
  var medBlue = "#2b6cb0";
  var gray = "#718096";
  
  var idx = 0; // إدراج في أعلى المستند
  
  var sp1 = body.insertParagraph(idx, "\n\n"); sp1.editAsText().setFontSize(24); idx++;
  
  var frameData = [[""]];
  var frame = body.insertTable(idx, frameData);
  frame.setBorderWidth(3).setBorderColor(gold);
  var cell = frame.getRow(0).getCell(0);
  cell.setBackgroundColor("#fefce8").setPaddingTop(20).setPaddingBottom(20).setPaddingLeft(15).setPaddingRight(15);
  
  cell.clear();
  var t1 = cell.appendParagraph("الموسوعة الإدارية الشاملة");
  t1.setAlignment(DocumentApp.HorizontalAlignment.CENTER).setLeftToRight(false).editAsText().setFontSize(26).setBold(true).setForegroundColor(darkBlue).setFontFamily("Cairo");
  
  var t2 = cell.appendParagraph("لنادي جسور — الموارد البشرية");
  t2.setAlignment(DocumentApp.HorizontalAlignment.CENTER).setLeftToRight(false).editAsText().setFontSize(22).setBold(true).setForegroundColor(gold).setFontFamily("Cairo");
  
  var t3 = cell.appendParagraph("━━━━━━━━━━━━━━━━━━━━━━━━━━━");
  t3.setAlignment(DocumentApp.HorizontalAlignment.CENTER).editAsText().setFontSize(10).setForegroundColor(gold);
  
  var t4 = cell.appendParagraph("نادي جسور — كلية العلوم الإسلامية، جامعة الجزائر 1");
  t4.setAlignment(DocumentApp.HorizontalAlignment.CENTER).setLeftToRight(false).editAsText().setFontSize(14).setForegroundColor(medBlue).setFontFamily("Cairo");
  
  var t5 = cell.appendParagraph("\"نحن لا نُدير ملفات وأوراقاً.. نحن نصنع قادة، ونبني بيئة آمنة للعطاء.\"");
  t5.setAlignment(DocumentApp.HorizontalAlignment.CENTER).setLeftToRight(false).editAsText().setFontSize(11).setItalic(true).setForegroundColor(gray).setFontFamily("Cairo");
  idx++;
  
  body.insertParagraph(idx, ""); idx++;
  
  var infoData = [
    ["القيمة", "البيان"],
    ["2.0 (بعد مراجعة Red Team الشاملة)", "الإصدار"],
    ["2026-05-14", "آخر تحديث"],
    ["وثيقة داخلية سرية — للمكتب التنفيذي فقط", "السرية"],
    ["عبد الرحيم قاسي — مسؤول الموارد البشرية", "الإعداد"],
    ["أعضاء المكتب التنفيذي لنادي جسور", "المراجعة"]
  ];
  
  var infoTable = body.insertTable(idx, infoData);
  infoTable.setBorderWidth(1).setBorderColor("#cbd5e0");
  
  var pw = body.getPageWidth() - body.getMarginLeft() - body.getMarginRight();
  infoTable.setColumnWidth(0, pw * 0.6).setColumnWidth(1, pw * 0.4);
  
  for (var r = 0; r < infoTable.getNumRows(); r++) {
    for (var c = 0; c < 2; c++) {
      var cl = infoTable.getRow(r).getCell(c);
      var p = cl.getChild(0).asParagraph();
      p.setLeftToRight(false).setAlignment(DocumentApp.HorizontalAlignment.CENTER);
      if (r === 0) {
        cl.setBackgroundColor(darkBlue).editAsText().setBold(true).setForegroundColor("#ffffff").setFontSize(11).setFontFamily("Cairo");
      } else {
        cl.setBackgroundColor(r % 2 === 0 ? "#f7fafc" : "#ffffff").editAsText().setFontSize(10).setFontFamily("Cairo").setForegroundColor("#2d3748");
        if (c === 1) cl.editAsText().setBold(true);
      }
    }
  }
  idx++;
  
  // فاصل صفحة إجباري بعد الغلاف لينقل ما بعده للصفحة التالية
  body.insertParagraph(idx, "").appendPageBreak(); idx++;
  
  DocumentApp.getUi().alert("تم إنشاء الغلاف بنجاح!\n\nالآن شغّل: step2_tableOfContents");
}


// =============================================
// الخطوة 2: الفهرس
// =============================================
function step2_tableOfContents() {
  var doc = DocumentApp.getActiveDocument();
  var body = doc.getBody();
  
  var darkBlue = "#1a365d";
  var grayBg = "#edf2f7";
  var white = "#ffffff";
  var darkText = "#2d3748";
  
  // 1: إنشاء Bookmarks بالبحث المباشر
  var searchKeys = [
    "", 
    "الباب التمهيدي", "الباب الأول", "الباب الثاني", "الباب الثالث",
    "الباب الرابع", "الباب الخامس", "التقييم والقرار", "الإدماج وصناعة",
    "الاحتفاظ بالأعضاء", "إدارة النزاعات",
    "ملحق 1", "ملحق 2", "ملحق 3", "ملحق 4", "ملحق 5",
    "ملحق 6", "ملحق 7", "ملحق 8", "ملحق 9", "ملحق 10"
  ];
  
  var bookmarkIds = {};
  for (var si = 1; si < searchKeys.length; si++) {
    var found = body.findText(searchKeys[si]);
    if (found) {
      var foundElement = found.getElement();
      var parentPara = foundElement.getParent();
      if (parentPara.getType() === DocumentApp.ElementType.PARAGRAPH) {
        var pos = doc.newPosition(parentPara, 0);
        var bm = doc.addBookmark(pos);
        bookmarkIds[si] = bm.getId();
      }
    }
  }
  
  // 2: إيجاد نقطة الإدراج (دائماً قبل الباب التمهيدي مباشرة)
  var insertIndex = 0;
  for (var i = 0; i < body.getNumChildren(); i++) {
    var child = body.getChild(i);
    if (child.getType() === DocumentApp.ElementType.PARAGRAPH) {
      var t = child.asParagraph().getText();
      if (t.indexOf("الباب التمهيدي") !== -1 && t.indexOf("هوية النادي") !== -1) {
        insertIndex = i;
        break;
      }
    }
  }
  if (insertIndex === 0) insertIndex = body.getNumChildren() > 0 ? body.getNumChildren() - 1 : 0;
  
  // 3: بناء الفهرس
  var tocTitle = body.insertParagraph(insertIndex, "فهرس المحتويات");
  tocTitle.setHeading(DocumentApp.ParagraphHeading.HEADING1).setAlignment(DocumentApp.HorizontalAlignment.CENTER).setLeftToRight(false).editAsText().setForegroundColor(darkBlue).setBold(true).setFontSize(20).setFontFamily("Cairo");
  insertIndex++;
  body.insertParagraph(insertIndex, ""); insertIndex++;
  
  var tocData = [
    ["الموضوع الرئيسي", "العنوان", "الباب / الفصل"],
    ["الرؤية، القيم، الهيكل التنظيمي، الفروق بين التطوع والتوظيف", "هوية النادي وفلسفته وميثاق الشرف", "الباب التمهيدي"],
    ["التقويم الزمني، الإعلان، قنوات النشر، البوت، التزكية", "هندسة الاستقطاب والتسويق", "الباب الأول"],
    ["التدرج النفسي، الأقسام الأربعة، قاعدة الـ 15 يوماً", "هندسة الاستمارة الإلكترونية", "الباب الثاني"],
    ["Google Sheets، النقطة الترتيبية، جلسة الحسم", "الفرز الإلكتروني والتقييم السري", "الباب الثالث"],
    ["التحضير، لجنة الاستقطاب، بطاقة المرشح", "هندسة المقابلة الحضورية", "الباب الرابع"],
    ["مسار المقابلة، تقنية STAR، الأنماط الصعبة", "ديناميكية المقابلة وسيكولوجية المرشحين", "الباب الخامس"],
    ["مصفوفة التنقيط، جلسة الحسم، بروتوكول الطوارئ", "التقييم والقرار النهائي", "الباب السادس"],
    ["اللقاء الترحيبي، المتابع (المرشد)، خريطة التكوين", "الإدماج وصناعة الناشط", "الباب السابع"],
    ["أسباب الانسحاب، التحفيز، نظام التكريم", "الاحتفاظ بالأعضاء (الجهاز المناعي)", "الباب الثامن"],
    ["بروتوكول الحل، التصعيد، الجزاء التدريجي", "إدارة النزاعات والجزاءات", "الباب التاسع والعاشر"],
    ["نموذج الاستمارة الذكية وأقسامها الأربعة", "نموذج الاستمارة الإلكترونية", "الملحق 1"],
    ["جدول الأعمدة الذكية وصيغ التقييم", "مصفوفة الفرز الإلكتروني (Blueprint)", "الملحق 2"],
    ["نموذج بطاقة المرشح قبل المقابلة", "بطاقة ملخص المرشح للمقابلة", "الملحق 3"],
    ["نموذج محضر المقابلة الرسمي", "محضر المقابلة الحضورية (التقييم)", "الملحق 4"],
    ["نموذج تقرير المتابع عن المتعلم", "تقرير المتابع لقرار الترقية", "الملحق 5"],
    ["نموذج مقابلة المغادرة لفهم أسباب الانسحاب", "تقرير المغادرة (Exit Interview)", "الملحق 6"],
    ["نموذج إعلان الاستقطاب المستهدف", "إعلان الاستقطاب الطارئ للخلايا", "الملحق 7"],
    ["نموذج خطة تدريب فردية مرنة", "خطة التكوين الفردية (Training Plan)", "الملحق 8"],
    ["نموذج محضر جلسة الحسم النهائية", "محضر جلسة الحسم الجماعية", "الملحق 9"],
    ["الميثاق الأخلاقي لأعضاء المكتب التنفيذي", "ميثاق الشرف (الدليل الأخلاقي)", "الملحق 10"]
  ];
  
  var table = body.insertTable(insertIndex, tocData);
  insertIndex++;
  
  table.setBorderWidth(1).setBorderColor("#cbd5e0");
  
  var pageWidth = body.getPageWidth() - body.getMarginLeft() - body.getMarginRight();
  table.setColumnWidth(0, pageWidth * 0.43).setColumnWidth(1, pageWidth * 0.35).setColumnWidth(2, pageWidth * 0.22);
  
  for (var r = 0; r < table.getNumRows(); r++) {
    var row = table.getRow(r);
    for (var c = 0; c < row.getNumCells(); c++) {
      var cell = row.getCell(c);
      var para = cell.getChild(0).asParagraph();
      para.setLeftToRight(false);
      
      if (r === 0) {
        cell.setBackgroundColor(darkBlue);
        cell.editAsText().setBold(true).setForegroundColor(white).setFontSize(11).setFontFamily("Cairo");
        para.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
      } else {
        var isMainBab = tocData[r][2].indexOf("الباب") !== -1;
        cell.setBackgroundColor(isMainBab ? grayBg : white);
        cell.editAsText().setBold(isMainBab).setFontSize(isMainBab ? 10 : 9).setFontFamily("Cairo");
        cell.editAsText().setForegroundColor(isMainBab ? darkBlue : darkText);
        para.setAlignment(DocumentApp.HorizontalAlignment.RIGHT);
        
        if (c === 1 && bookmarkIds[r]) {
          para.editAsText().setLinkUrl("#bookmark=" + bookmarkIds[r]).setForegroundColor("#2b6cb0").setUnderline(true);
        }
      }
    }
  }
  
  body.insertParagraph(insertIndex, ""); insertIndex++;
  // فاصل صفحة إجباري بعد الفهرس لينقل المحتوى للصفحة التالية
  body.insertParagraph(insertIndex, "").appendPageBreak(); insertIndex++;
  
  DocumentApp.getUi().alert("تم إدراج الفهرس بنجاح!\n\nالآن شغّل: step3_deepSummary");
}


// =============================================
// الخطوة 3: الملخص التنفيذي
// =============================================
function step3_deepSummary() {
  var doc = DocumentApp.getActiveDocument();
  var body = doc.getBody();
  
  var darkBlue = "#1a365d";
  var mediumBlue = "#2b6cb0";
  var gold = "#b7791f";
  var darkText = "#2d3748";
  
  // إيجاد نقطة الإدراج (دائماً قبل الباب التمهيدي مباشرة)
  var idx = 0;
  for (var i = 0; i < body.getNumChildren(); i++) {
    var child = body.getChild(i);
    if (child.getType() === DocumentApp.ElementType.PARAGRAPH) {
      var t = child.asParagraph().getText();
      if (t.indexOf("الباب التمهيدي") !== -1 && t.indexOf("هوية النادي") !== -1) {
        idx = i;
        break;
      }
    }
  }
  if (idx === 0) idx = body.getNumChildren() > 0 ? body.getNumChildren() - 1 : 0;
  
  var title = body.insertParagraph(idx, "الملخص التنفيذي الشامل");
  title.setHeading(DocumentApp.ParagraphHeading.HEADING1).setAlignment(DocumentApp.HorizontalAlignment.CENTER).setLeftToRight(false).editAsText().setForegroundColor(darkBlue).setBold(true).setFontSize(22).setFontFamily("Cairo");
  idx++;
  
  var subtitle = body.insertParagraph(idx, "دليلك المختصر لفهم الموسوعة قبل الغوص في تفاصيلها");
  subtitle.setAlignment(DocumentApp.HorizontalAlignment.CENTER).setLeftToRight(false).editAsText().setForegroundColor(mediumBlue).setItalic(true).setFontSize(13).setFontFamily("Cairo");
  idx++;
  
  body.insertParagraph(idx, ""); idx++;
  
  var intro = body.insertParagraph(idx, "هذه الموسوعة ليست مجرد دليل إجرائي جامد، بل هي خلاصة تجارب حقيقية عاشها نادي جسور في كلية العلوم الإسلامية بجامعة الجزائر 1. كُتبت لتكون \"الذاكرة المؤسسية\" التي تحمي النادي من تكرار أخطاء الماضي، ولتضمن أن أي عضو مكتب جديد — حتى لو لم يعاصر المؤسسين — يستطيع إدارة ملف الموارد البشرية بكفاءة تامة من اليوم الأول.");
  intro.setLeftToRight(false).setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY).editAsText().setFontSize(12).setFontFamily("Cairo").setForegroundColor(darkText);
  idx++;
  body.insertParagraph(idx, ""); idx++;

  var h1 = body.insertParagraph(idx, "الباب التمهيدي: الروح قبل القانون");
  h1.setHeading(DocumentApp.ParagraphHeading.HEADING2).setLeftToRight(false).editAsText().setForegroundColor(gold).setBold(true).setFontSize(15).setFontFamily("Cairo");
  idx++;
  var p1 = body.insertParagraph(idx, "يبدأ الدليل بسؤال جوهري: ما الذي يجعل نادي جسور مختلفاً عن عشرات الأندية الطلابية التي تُولد وتموت كل عام؟ الجواب في ثلاثة فصول تأسيسية تشرح أن جسور ليس \"شركة\" تبحث عن موظفين، بل \"عائلة\" تبحث عن أرواح تحمل همّ العطاء. ستكتشف لماذا الخطأ في جسور محمود وليس مذموماً، ولماذا القيادة تكليف لا تشريف، وكيف أن الهيكل التنظيمي المكون من 5 خلايا ومنصبين مستقلين صُمم ليجعل كل عضو مكتب في حكم الرئيس.");
  p1.setLeftToRight(false).setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY).editAsText().setFontSize(11).setFontFamily("Cairo").setForegroundColor(darkText);
  idx++;
  body.insertParagraph(idx, ""); idx++;
  
  var h2 = body.insertParagraph(idx, "الباب الأول: الاستقطاب — كيف تصطاد الكفاءات قبل أن تصطادها الأندية الأخرى؟");
  h2.setHeading(DocumentApp.ParagraphHeading.HEADING2).setLeftToRight(false).editAsText().setForegroundColor(gold).setBold(true).setFontSize(15).setFontFamily("Cairo");
  idx++;
  var p2 = body.insertParagraph(idx, "سبعة فصول تحوّل الاستقطاب من \"نشر رابط عشوائي\" إلى حملة تسويقية محسوبة بالساعة والدقيقة. ستجد تقويماً زمنياً صارماً يحدد متى تبدأ التحضير ومتى تُطلق الإعلان ومتى تُغلق الاستمارة. ستتعلم كيف تكتب إعلاناً يجعل الطالب يشعر بأنه سيخسر فرصة العمر إن لم يسجل، وكيف تستخدم بوت التيليغرام كسلاح تسويقي مباشر، ولماذا نظام التزكية (Referral) هو أقوى مصدر للكفاءات — لكنه أخطرها إن أُسيء استخدامه.");
  p2.setLeftToRight(false).setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY).editAsText().setFontSize(11).setFontFamily("Cairo").setForegroundColor(darkText);
  idx++;
  body.insertParagraph(idx, ""); idx++;
  
  var h3 = body.insertParagraph(idx, "البابان الثاني والثالث: الاستمارة الذكية والفرز السري — المصفاة الأولى");
  h3.setHeading(DocumentApp.ParagraphHeading.HEADING2).setLeftToRight(false).editAsText().setForegroundColor(gold).setBold(true).setFontSize(15).setFontFamily("Cairo");
  idx++;
  var p3 = body.insertParagraph(idx, "الاستمارة ليست \"صندوق بريد\" بل أول اختبار نفسي للمرشح. صُممت بمنطق التدرج من السهل إلى العميق لتكشف الجدي من المتسرع. أما الفرز فيحدث في الخفاء عبر جداول Google Sheets ذكية تُعطي كل مرشح نقطة ترتيبية سرية من 10. ستفهم كيف تُقيّم الإجابات المفتوحة دون تحيز، وكيف تعمل \"قاعدة الـ 15 يوماً\" التي تضمن ألا ينتظر أي مرشح أكثر من أسبوعين دون رد.");
  p3.setLeftToRight(false).setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY).editAsText().setFontSize(11).setFontFamily("Cairo").setForegroundColor(darkText);
  idx++;
  body.insertParagraph(idx, ""); idx++;

  var h4 = body.insertParagraph(idx, "البابان الرابع والخامس: المقابلة — مختبر اكتشاف المعادن");
  h4.setHeading(DocumentApp.ParagraphHeading.HEADING2).setLeftToRight(false).editAsText().setForegroundColor(gold).setBold(true).setFontSize(15).setFontFamily("Cairo");
  idx++;
  var p4 = body.insertParagraph(idx, "هنا تتحول الموسوعة إلى دليل ميداني حقيقي. ستجد تفاصيل دقيقة: كيف تُرتب الكراسي لتقليل رهبة المرشح، ولماذا تقول له \"أهلاً بك يا معاذ، قرأنا اهتمامك بالمونتاج\" بدلاً من \"تفضل اجلس\". ستتعلم تقنية STAR للأسئلة السلوكية التي تكشف الكذب، وكيف تتعامل مع أربعة أنماط صعبة: المتكبر الذي يحتقر النادي، والخجول الذي لا ينطق، والمتحمس المبالغ الذي يعدك بالقمر، والفارغ الذي جاء لأن صديقه أخبره. كل نمط له \"مفتاح سري\" لفتحه.");
  p4.setLeftToRight(false).setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY).editAsText().setFontSize(11).setFontFamily("Cairo").setForegroundColor(darkText);
  idx++;
  body.insertParagraph(idx, ""); idx++;

  var h5 = body.insertParagraph(idx, "الباب السادس: التقييم والقرار — لحظة الحسم");
  h5.setHeading(DocumentApp.ParagraphHeading.HEADING2).setLeftToRight(false).editAsText().setForegroundColor(gold).setBold(true).setFontSize(15).setFontFamily("Cairo");
  idx++;
  var p5 = body.insertParagraph(idx, "كيف تحوّل انطباعاتك الذاتية عن المرشح إلى أرقام قابلة للمقارنة؟ ستجد مصفوفة تقييم من 4 أبعاد (الحماس، المهارة، التوافق القيمي، الالتزام) بدرجات من 10. لكن الأرقام هنا أدوات مساعدة وليست حاكمة — القرار النهائي يُتخذ في \"جلسة حسم\" جماعية يتناقش فيها المكتب بصراحة. وإذا فشلت حملة الاستقطاب في ملء خلية حساسة؟ ستجد \"بروتوكول طوارئ\" يمنعك من الوقوع في فخ قبول الضعفاء لسد الفراغ.");
  p5.setLeftToRight(false).setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY).editAsText().setFontSize(11).setFontFamily("Cairo").setForegroundColor(darkText);
  idx++;
  body.insertParagraph(idx, ""); idx++;

  var h6 = body.insertParagraph(idx, "الباب السابع: صناعة الناشط — من متعلم خائف إلى قائد واثق");
  h6.setHeading(DocumentApp.ParagraphHeading.HEADING2).setLeftToRight(false).editAsText().setForegroundColor(gold).setBold(true).setFontSize(15).setFontFamily("Cairo");
  idx++;
  var p6 = body.insertParagraph(idx, "القبول ليس النهاية بل بداية أخطر فترة. ستتعلم كيف تُصمم لقاءً ترحيبياً يجعل العضو الجديد يشعر بأنه انضم لعائلة وليس لشركة. ستفهم دور \"المُتابع\" (المرشد) الذي يرافق المتعلم خطوة بخطوة عبر أربع مراحل: من المهام الآمنة التي تبني ثقته، إلى المهمة الاختبارية الموجّهة، ثم التوجيه بأسلوب الساندويتش (مدح ← نقد ← تشجيع)، وصولاً إلى الاستقلالية التامة.");
  p6.setLeftToRight(false).setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY).editAsText().setFontSize(11).setFontFamily("Cairo").setForegroundColor(darkText);
  idx++;
  body.insertParagraph(idx, ""); idx++;

  var h7 = body.insertParagraph(idx, "البابان الثامن والتاسع والعاشر: الجهاز المناعي — حماية النادي من الداخل");
  h7.setHeading(DocumentApp.ParagraphHeading.HEADING2).setLeftToRight(false).editAsText().setForegroundColor(gold).setBold(true).setFontSize(15).setFontFamily("Cairo");
  idx++;
  var p7 = body.insertParagraph(idx, "لماذا ينسحب أفضل أعضائك بعد أشهر؟ خمسة أسباب خفية ستصدمك: فقدان الشعور بالأثر، بيئة التنفيذ الآلي، الشللية، غياب مسار النمو، وانعدام التكريم. لكل سبب ستجد وصفة علاج ميدانية مجربة. ثم تنتقل الموسوعة لأصعب ملف: النزاعات الداخلية. كيف تتعامل مع خلاف بين أمينين؟ ومتى تصعّد للرئيس؟ ومتى تلجأ للجزاء التدريجي (تنبيه ← إنذار ← تجميد ← إعفاء)؟ كل هذا مشروح بسيناريوهات واقعية.");
  p7.setLeftToRight(false).setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY).editAsText().setFontSize(11).setFontFamily("Cairo").setForegroundColor(darkText);
  idx++;
  body.insertParagraph(idx, ""); idx++;

  var h8 = body.insertParagraph(idx, "الملاحق: صندوق الأدوات الجاهزة");
  h8.setHeading(DocumentApp.ParagraphHeading.HEADING2).setLeftToRight(false).editAsText().setForegroundColor(gold).setBold(true).setFontSize(15).setFontFamily("Cairo");
  idx++;
  var p8 = body.insertParagraph(idx, "عشرة ملاحق عملية جاهزة للاستخدام الفوري: من نموذج الاستمارة الإلكترونية، إلى محضر المقابلة، إلى خطة التكوين الفردية، إلى تقرير المغادرة (Exit Interview)، وصولاً إلى ميثاق الشرف الذي يوقعه كل عضو مكتب. هذه الملاحق ليست نظرية — هي أوراق عمل حقيقية تُطبع وتُملأ في الميدان.");
  p8.setLeftToRight(false).setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY).editAsText().setFontSize(11).setFontFamily("Cairo").setForegroundColor(darkText);
  idx++;
  body.insertParagraph(idx, ""); idx++;
  
  var closing = body.insertParagraph(idx, "كيف تقرأ هذه الموسوعة؟");
  closing.setHeading(DocumentApp.ParagraphHeading.HEADING2).setLeftToRight(false).editAsText().setForegroundColor(darkBlue).setBold(true).setFontSize(15).setFontFamily("Cairo");
  idx++;
  var p9 = body.insertParagraph(idx, "لا تحاول قراءتها دفعة واحدة. ابدأ بالباب التمهيدي لفهم الروح، ثم اقرأ الباب الذي يخص مرحلتك الحالية (هل أنتم في مرحلة استقطاب؟ اقرأ الأبواب 1-3. هل تواجهون مشكلة انسحاب؟ اقرأ الباب 8). الملاحق ارجع إليها عند الحاجة فقط. وتذكر: هذه وثيقة حية تنمو مع النادي — بعض تفاصيلها تحتاج مراجعتكم الجماعية لضبطها ميدانياً.");
  p9.setLeftToRight(false).setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY).editAsText().setFontSize(11).setFontFamily("Cairo").setForegroundColor(darkText);
  idx++;
  
  body.insertParagraph(idx, ""); idx++;
  // فاصل صفحة إجباري بعد الملخص لينقل المحتوى للصفحة التالية
  body.insertParagraph(idx, "").appendPageBreak(); idx++;
  
  DocumentApp.getUi().alert("تم إدراج الملخص التنفيذي بنجاح!");
}
